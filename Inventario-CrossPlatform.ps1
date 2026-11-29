<#
.SYNOPSIS
    Inventário Cross-Platform (Windows/Linux/macOS) de Hardware, BIOS, Softwares e Planilha Excel Automatizada com identidade visual System Frame.
.DESCRIPTION
    Versão compatível com PowerShell 7+ (Core) que roda em Windows, Linux e macOS.
    Coleta informações de sistema, hardware, rede, softwares instalados e gera:
    - Relatório HTML individual por máquina
    - Planilha Excel consolidada (.xlsx via OpenXML nativo)
    - Base JSON persistente com histórico e upsert por chave única
    - Log de auditoria por execução
.NOTES
    Requer PowerShell 7.0+ (pwsh)
    Linux: dmidecode (precisa sudo), lscpu, lsblk, lspci, ip, dpkg/rpm/pacman
    macOS: system_profiler, sysctl, diskutil, networksetup, pkgutil
#>

# -------------------------------------------------------------
# CONFIGURAÇÕES GLOBAIS
# -------------------------------------------------------------
$ErrorActionPreference = "SilentlyContinue"
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Verifica PowerShell 7+
if ($PSVersionTable.PSEdition -ne 'Core' -or [version]$PSVersionTable.PSVersion -lt [version]'7.0') {
    Write-Error "Este script requer PowerShell 7.0+ (Core). Versão atual: $($PSVersionTable.PSVersion)"
    exit 1
}

Write-Host "Coletando informações do sistema... Aguarde..." -ForegroundColor Cyan
Write-Host "Plataforma detectada: $([System.Runtime.InteropServices.RuntimeInformation]::OSDescription)" -ForegroundColor Gray

# -------------------------------------------------------------
# 0. UTILITÁRIOS COMUNS (Chave única, Roteamento, Auditoria, JSON Atômico)
# -------------------------------------------------------------

function Normalize-Hostname {
    param([string]$Hostname)
    if ([string]::IsNullOrWhiteSpace($Hostname)) { return "" }
    return $Hostname.Trim().ToUpperInvariant()
}

function Get-MachineKey {
    param([string]$Hostname, [string]$SerialNumber, [string]$UUID)
    $normHost = Normalize-Hostname $Hostname
    if ($normHost) { return "HOSTNAME:$normHost" }
    if (-not [string]::IsNullOrWhiteSpace($SerialNumber) -and $SerialNumber -ne "-") {
        return "SERIAL:$($SerialNumber.Trim())"
    }
    if (-not [string]::IsNullOrWhiteSpace($UUID)) { return "UUID:$($UUID.Trim())" }
    return $null
}

function Get-MachineKeyCandidates {
    param($ComputerRecord)
    if (-not $ComputerRecord) { return @() }
    $keys = @()
    foreach ($p in @("Hostname", "SerialTag", "UUID")) {
        $prop = $ComputerRecord.PSObject.Properties[$p]
        if ($prop -and $prop.Value) {
            $prefix = if ($p -eq "Hostname") { "HOSTNAME" } elseif ($p -eq "UUID") { "UUID" } else { "SERIAL" }
            $keys += "$prefix`:$(Normalize-Hostname $prop.Value)"
        }
    }
    return $keys | Where-Object { $_ } | Select-Object -Unique
}

function Get-ComputerByKey {
    param([string[]]$Keys, [array]$Computadores)
    foreach ($key in $Keys) {
        if ([string]::IsNullOrWhiteSpace($key)) { continue }
        foreach ($c in $Computadores) {
            if ($c -and (Get-MachineKeyCandidates $c | Where-Object { $_ -eq $key })) {
                return $c
            }
        }
    }
    return $null
}

function Get-PropValue {
    param($Object, [string]$Name)
    if ($Object -and $Object.PSObject.Properties[$Name]) { return $Object.PSObject.Properties[$Name].Value }
    return $null
}

# Roteamento determinístico (insensível a maiúsculas/minúsculas e espaços extra)
$PrefixMap = @(
    @{ Prefixo = "MTZN"; Tab = "Granado" }
    @{ Prefixo = "TC";   Tab = "The Controller" }
    @{ Prefixo = "VCT";  Tab = "Ventura" }
    @{ Prefixo = "CPC";  Tab = "Passeio" }
)
$AbaExcecoesNaoClassificados = "Excecoes Nao Classificados"

function Get-RouteByHostname {
    param([string]$Hostname)
    if ([string]::IsNullOrWhiteSpace($Hostname)) { return $null }
    $normalized = [regex]::Replace($Hostname.Trim(), "\s+", "")
    if ([string]::IsNullOrEmpty($normalized)) { return $null }
    $upper = $normalized.ToUpperInvariant()
    foreach ($entry in $PrefixMap) {
        if ($upper.StartsWith($entry.Prefixo)) { return $entry }
    }
    return $null
}

# Mapeamento de tipos de licença (apenas Windows tem coleta nativa confiável)
function Get-LicenseTypeValue {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return "Nao identificado" }
    $v = $Raw.Trim()
    switch -Regex ($v.ToUpperInvariant()) {
        '^(OEM|ORIGINAL EQUIPMENT|ORIGINAL EQUIPMENT MACHINE|PRE-INSTALLED|PREALIMENTADO|PREINSTALADO|FABRICANTE)$' { return "OEM" }
        '^RETAIL$' { return "Retail" }
        '^(VOLUME\/MAK|VOLUME-MAK|VOLUME MAK|MAK)$' { return "MAK" }
        '^(VOLUME\/KMS|VOLUME-KMS|VOLUME KMS|KMS)$' { return "KMS" }
        '^VOLUME$' { return "Volume" }
        '^TRIAL$' { return "Trial" }
        '^(EVALUATION|EVAL)$' { return "Evaluation" }
        '^FREE$' { return "Free" }
        '^OPEN ?SOURCE$' { return "OpenSource" }
        '^(SUBSCRIPTION|ASSINATURA|M365|MICROSOFT 365|OFFICE 365)$' { return "Subscription" }
        default { return "Nao identificado" }
    }
}

# Auditoria de execuções
$AuditFileName = "Inventario_Auditoria.json"

function Add-AuditStep {
    param($Audit, [string]$Etapa, [string]$Status, [string]$Detalhe)
    $Audit["Acoes"] = @($Audit["Acoes"]) + @([ordered]@{ Etapa = $Etapa; Status = $Status; Detalhe = $Detalhe })
}
function Add-AuditWarning {
    param($Audit, [string]$Mensagem)
    $Audit["Avisos"] = @($Audit["Avisos"]) + @($Mensagem)
}
function Add-AuditError {
    param($Audit, [string]$Mensagem)
    $Audit["Erros"] = @($Audit["Erros"]) + @($Mensagem)
}

function Save-AuditLog {
    param([string]$AuditFilePath, $Execution)
    $existing = $null
    if (Test-Path -LiteralPath $AuditFilePath) {
        try { $existing = Get-Content -LiteralPath $AuditFilePath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $existing = $null }
    }
    $root = if ($existing) { $existing } else { [ordered]@{ VersaoEsquema = 1 } }
    if ($root.PSObject.Properties["Execucoes"]) {
        $root.Execucoes = @($root.Execucoes) + @($Execution)
    } else {
        $root["Execucoes"] = @($Execution)
    }
    Save-JsonAtomic -FilePath $AuditFilePath -Json ($root | ConvertTo-Json -Depth 6)
}

function Test-MandatoryFields {
    param([PSCustomObject]$Comp)
    $erros = @()
    $hn = Get-PropValue $Comp "Hostname"
    if ([string]::IsNullOrWhiteSpace($hn)) {
        $erros += "Hostname ausente ou vazio"
    }
    foreach ($f in @("Fabricante", "Modelo", "OSName")) {
        $v = Get-PropValue $Comp $f
        if ([string]::IsNullOrWhiteSpace($v) -or $v -eq "-") {
            $erros += "Campo critico ausente: $f"
        }
    }
    return $erros
}

function Save-JsonAtomic {
    param(
        [string]$FilePath,
        [string]$Json,
        [int]$MaxRetries = 6,
        [int]$RetryDelayMs = 500
    )
    if ([string]::IsNullOrWhiteSpace($FilePath)) { return $false }
    $dir = Split-Path -Path $FilePath -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $tempPath = "$FilePath.tmp_$([System.IO.Path]::GetRandomFileName())"
    $backup = $null
    try {
        [System.IO.File]::WriteAllText($tempPath, $Json, [System.Text.Encoding]::UTF8)
        $attempt = 0
        while ($attempt -lt $MaxRetries) {
            $attempt++
            try {
                if (Test-Path -LiteralPath $FilePath) {
                    $backup = "$FilePath.antigo_$([System.IO.Path]::GetRandomFileName())"
                    Rename-Item -LiteralPath $FilePath -NewName $backup -ErrorAction Stop
                    Rename-Item -LiteralPath $tempPath -NewName $FilePath -ErrorAction Stop
                    Remove-Item -LiteralPath $backup -Force -ErrorAction SilentlyContinue
                } else {
                    Rename-Item -LiteralPath $tempPath -NewName $FilePath -ErrorAction Stop
                }
                return $true
            } catch {
                if ($backup -and -not (Test-Path -LiteralPath $FilePath)) {
                    try { Rename-Item -LiteralPath $backup -NewName $FilePath -Force -ErrorAction SilentlyContinue } catch { }
                    $backup = $null
                }
                if ($attempt -ge $MaxRetries) {
                    Write-Host "[AVISO] Falha ao gravar $FilePath de forma atomica: $($_.Exception.Message.Split([char]10)[0])" -ForegroundColor Yellow
                    return $false
                }
                Start-Sleep -Milliseconds $RetryDelayMs
            }
        }
        return $false
    } finally {
        if (Test-Path -LiteralPath $tempPath) { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
    }
}

function Test-FileShareAvailable {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { return $true }
    try {
        $fs = [System.IO.File]::OpenRead($Path)
        $fs.Close()
        return $true
    } catch { return $false }
}

function Get-ExcelSheetNames {
    param([string]$FilePath)
    if (-not (Test-Path -LiteralPath $FilePath)) { return @() }
    try {
        $zf = [System.IO.Compression.ZipFile]::OpenRead($FilePath)
        $entry = $zf.Entries | Where-Object { $_.FullName -like "*workbook.xml" } | Select-Object -First 1
        if (-not $entry) { return @() }
        $reader = New-Object System.IO.StreamReader($entry.Open())
        $xml = New-Object System.Xml.XmlDocument; $xml.Load($reader); $reader.Close()
        $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
        $ns.AddNamespace("m", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
        return ($xml.SelectNodes("//m:sheet", $ns) | ForEach-Object { $_.GetAttribute("name") } | Where-Object { $_ } | Select-Object -Unique)
    } catch {
        return @()
    } finally {
        if ($zf) { $zf.Dispose() }
    }
}

# -------------------------------------------------------------
# 1. DETECÇÃO DE SISTEMA OPERACIONAL E ABSTRAÇÃO DE COLETA
# -------------------------------------------------------------

$IsWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform('Windows')
$IsLinux   = [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform('Linux')
$IsMacOS   = [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform('OSX')

$OSPlatform = if ($IsWindows) { "Windows" } elseif ($IsLinux) { "Linux" } elseif ($IsMacOS) { "macOS" } else { "Unknown" }

Write-Host "Sistema Operacional: $OSPlatform" -ForegroundColor Green

# Helper: Executa comando e retorna stdout (string), ou $null se falhar
# Usa invocação direta (&) em vez de Start-Process para compatibilidade Linux
function Invoke-CommandSafe {
    param(
        [string]$Command,
        [string[]]$Arguments,
        [int]$TimeoutSec = 10
    )
    try {
        $output = & $Command $Arguments 2>$null
        if ($LASTEXITCODE -eq 0 -or $LASTEXITCODE -eq $null) {
            # Garante que retorna string única (join se for array)
            if ($output -is [System.Array]) {
                return ($output -join "`n").Trim()
            }
            return $output.Trim()
        }
    } catch { }
    return $null
}

# Verifica se está rodando como root (UID 0)
function Test-IsRoot {
    if ($IsLinux -or $IsMacOS) {
        # No Linux/macOS: verifica UID via id -u ou variável de ambiente
        try {
            $uid = (Invoke-CommandSafe "/usr/bin/id" "-u").Trim()
            return $uid -eq "0"
        } catch {
            return $false
        }
    }
    # Windows: verifica se é Administrador
    try {
        $principal = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $adminRole = [System.Security.Principal.WindowsBuiltInRole]::Administrator
        return $principal.IsInRole($adminRole)
    } catch { return $false }
}

# Helper: Tenta múltiplos comandos até um funcionar
function Invoke-FirstAvailable {
    param([string[][]]$Commands)
    foreach ($cmd in $Commands) {
        $result = Invoke-CommandSafe -Command $cmd[0] -Args $cmd[1..($cmd.Length-1)]
        if (-not [string]::IsNullOrWhiteSpace($result)) { return $result }
    }
    return $null
}

# -------------------------------------------------------------
# 2. COLETA DE DADOS POR PLATAFORMA (Interface Unificada)
# -------------------------------------------------------------

# Cada função retorna um hashtable/objeto com propriedades padronizadas

function Get-SystemInfo {
    param()
    $result = @{}

    if ($IsWindows) {
        $OS = Get-CimInstance -ClassName Win32_OperatingSystem
        $CS = Get-CimInstance -ClassName Win32_ComputerSystem
        $BIOS = Get-CimInstance -ClassName Win32_BIOS
        $CSProd = Get-CimInstance -ClassName Win32_ComputerSystemProduct -ErrorAction SilentlyContinue

        $result.Hostname     = $env:COMPUTERNAME
        $result.CurrentUser  = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        $result.OSName       = if ($OS.Caption) { $OS.Caption } else { "Microsoft Windows" }
        $result.OSBuild      = if ($OS.Version) { "$($OS.Version) ($($OS.BuildNumber))" } else { "-" }
        $result.OSArch       = if ($OS.OSArchitecture) { $OS.OSArchitecture } else { "-" }
        $result.Fabricante   = if ($CS.Manufacturer) { $CS.Manufacturer } else { "-" }
        $result.Modelo       = if ($CS.Model) { $CS.Model } else { "-" }
        $result.SerialTag    = if ($BIOS.SerialNumber) { $BIOS.SerialNumber } else { "-" }
        $result.UUID         = if ($CSProd -and $CSProd.UUID) { $CSProd.UUID } else { $null }
        $result.BiosVersion  = if ($BIOS.SMBIOSBIOSVersion) { $BIOS.SMBIOSBIOSVersion } else { "-" }
        $result.BiosDate     = if ($BIOS.ReleaseDate) { ([datetime]$BIOS.ReleaseDate).ToString("dd/MM/yyyy") } else { "N/A" }
        $result.UptimeStr    = if ($OS.LastBootUpTime) {
            $Uptime = (Get-Date) - $OS.LastBootUpTime
            "{0} dias, {1} horas, {2} minutos" -f $Uptime.Days, $Uptime.Hours, $Uptime.Minutes
        } else { "-" }

        # Secure Boot
        try {
            if (Confirm-SecureBootUEFI) { $result.SecureBootText = "Ativado (UEFI)"; $result.SecureBootStatus = "Ativado (UEFI)" }
            else { $result.SecureBootText = "Desativado"; $result.SecureBootStatus = "Desativado" }
        } catch { $result.SecureBootText = "Indisponivel (Legacy BIOS)"; $result.SecureBootStatus = "Indisponivel (Legacy BIOS)" }
    }
    elseif ($IsLinux) {
        # Hostname - múltiplas tentativas (usa caminhos completos para evitar problemas de resolução no PowerShell)
        $hostname = Invoke-CommandSafe "/usr/bin/hostnamectl" "--static"
        if (-not $hostname) { $hostname = Invoke-CommandSafe "/usr/bin/hostname" }
        if (-not $hostname -and (Test-Path "/etc/hostname")) { $hostname = (Get-Content "/etc/hostname" -Raw).Trim() }
        if (-not $hostname) { $hostname = $env:HOSTNAME }
        if (-not $hostname) { $hostname = $env:COMPUTERNAME }
        if (-not $hostname) { $hostname = "linux-host" }
        $result.Hostname = $hostname

        $user = Invoke-CommandSafe "/usr/bin/whoami"
        $result.CurrentUser = if ($user) { "$env:USER@$($result.Hostname)" } else { $env:USER }

        # OS Info via /etc/os-release
        $osRelease = @{}
        if (Test-Path "/etc/os-release") {
            Get-Content "/etc/os-release" | ForEach-Object {
                if ($_ -match '^(\w+)=(.*)$') { $osRelease[$matches[1]] = $matches[2].Trim('"') }
            }
        }
        $result.OSName = if ($osRelease.PRETTY_NAME) { "$($osRelease.PRETTY_NAME) $($osRelease.VERSION_ID)" } else { "Linux" }
        $result.OSBuild = $osRelease.BUILD_ID ?? "-"
        $result.OSArch = (Invoke-CommandSafe "/usr/bin/uname" "-m") ?? "-"

        # Verifica se dmidecode está disponível
        $hasDmidecode = (Get-Command "/usr/sbin/dmidecode" -ErrorAction SilentlyContinue) -ne $null
        
        # Fabricante/Modelo/Serial/UUID - tenta dmidecode (sem sudo se root, com sudo se usuário)
        $dmiSys = $null
        if ($hasDmidecode) {
            $dmiSys = Invoke-CommandSafe "/usr/sbin/dmidecode" "-t", "system"
            if (-not $dmiSys -and (Test-IsRoot)) { $dmiSys = Invoke-CommandSafe "/usr/sbin/dmidecode" "-t", "system" }
            elseif (-not $dmiSys) { $dmiSys = Invoke-CommandSafe "sudo" "/usr/sbin/dmidecode", "-t", "system" }
        }
        
        # Fallback: /sys/class/dmi/id/ (legível sem sudo na maioria dos sistemas, exceto serial)
        $sysDmi = @{}
        if (Test-Path "/sys/class/dmi/id") {
            Get-ChildItem "/sys/class/dmi/id" -File | ForEach-Object {
                try { $sysDmi[$_.Name] = (Get-Content $_.FullName -Raw).Trim() } catch { }
            }
        }

        if ($dmiSys) {
            $result.Fabricante = ($dmiSys -match "Manufacturer:\s+(.+)") ? $matches[1].Trim() : ($sysDmi["board_vendor"] ?? $sysDmi["sys_vendor"] ?? "-")
            $result.Modelo     = ($dmiSys -match "Product Name:\s+(.+)") ? $matches[1].Trim() : ($sysDmi["product_name"] ?? $sysDmi["board_name"] ?? "-")
            $result.SerialTag  = ($dmiSys -match "Serial Number:\s+(.+)") ? $matches[1].Trim() : ($sysDmi["product_serial"] ?? $sysDmi["board_serial"] ?? $sysDmi["chassis_serial"] ?? "-")
            $result.UUID       = ($dmiSys -match "UUID:\s+(.+)") ? $matches[1].Trim() : ($sysDmi["product_uuid"] ?? $null)
        } else {
            $result.Fabricante = $sysDmi["board_vendor"] ?? $sysDmi["sys_vendor"] ?? "-"
            $result.Modelo     = $sysDmi["product_name"] ?? $sysDmi["board_name"] ?? "-"
            # SerialTag: tenta ler product_serial (requer root), senão mostra aviso claro
            $serial = $sysDmi["product_serial"] ?? $sysDmi["board_serial"] ?? $sysDmi["chassis_serial"] ?? $null
            if ($serial) {
                $result.SerialTag = $serial
            } elseif ($hasDmidecode) {
                $result.SerialTag = "Requer sudo/root para ler (execute com sudo ou instale dmidecode)"
            } else {
                $result.SerialTag = "dmidecode não instalado (instale com: sudo pacman -S dmidecode / apt install dmidecode)"
            }
            $result.UUID       = $sysDmi["product_uuid"] ?? $null
        }
        # Garante que não sejam vazios
        if ([string]::IsNullOrWhiteSpace($result.Fabricante)) { $result.Fabricante = "-" }
        if ([string]::IsNullOrWhiteSpace($result.Modelo)) { $result.Modelo = "-" }
        if ([string]::IsNullOrWhiteSpace($result.SerialTag)) { $result.SerialTag = "-" }

        # BIOS via dmidecode
        $dmiBios = Invoke-CommandSafe "/usr/sbin/dmidecode" "-t", "bios"
        if (-not $dmiBios -and (Test-IsRoot)) { $dmiBios = Invoke-CommandSafe "/usr/sbin/dmidecode" "-t", "bios" }
        elseif (-not $dmiBios) { $dmiBios = Invoke-CommandSafe "sudo" "/usr/sbin/dmidecode", "-t", "bios" }
        if ($dmiBios) {
            $result.BiosVersion = ($dmiBios -match "Version:\s+(.+)") ? $matches[1].Trim() : ($sysDmi["bios_version"] ?? "-")
            $result.BiosDate    = ($dmiBios -match "Release Date:\s+(.+)") ? $matches[1].Trim() : ($sysDmi["bios_date"] ?? "N/A")
        } else {
            $result.BiosVersion = $sysDmi["bios_version"] ?? "-"
            $result.BiosDate    = $sysDmi["bios_date"] ?? "N/A"
        }

        # Uptime
        $uptimeSec = Invoke-CommandSafe "/usr/bin/cat" "/proc/uptime"
        if ($uptimeSec -match '^(\d+\.?\d*)') {
            $secs = [math]::Floor([double]$matches[1])
            $days = [math]::Floor($secs / 86400)
            $hours = [math]::Floor(($secs % 86400) / 3600)
            $mins = [math]::Floor(($secs % 3600) / 60)
            $result.UptimeStr = "$days dias, $hours horas, $mins minutos"
        } else { $result.UptimeStr = "-" }

        $result.SecureBootText = "N/A (Linux)"
        $result.SecureBootStatus = "N/A (Linux)"
        # Tentar mokutil para Secure Boot
        $sb = Invoke-CommandSafe "/usr/bin/mokutil" "--sb-state"
        if ($sb -match "enabled") { $result.SecureBootText = "Ativado (UEFI)"; $result.SecureBootStatus = "Ativado (UEFI)" }
        elseif ($sb -match "disabled") { $result.SecureBootText = "Desativado"; $result.SecureBootStatus = "Desativado" }
    }
    elseif ($IsMacOS) {
        $result.Hostname = Invoke-CommandSafe "scutil" "--get", "ComputerName" -or (Invoke-CommandSafe "hostname" "-s")
        $result.CurrentUser = "$env:USER@$($result.Hostname)"

        # OS Info via sw_vers
        $swVers = Invoke-CommandSafe "sw_vers"
        if ($swVers) {
            $prod = ($swVers -match "ProductName:\s+(.+)") ? $matches[1].Trim() : "macOS"
            $ver  = ($swVers -match "ProductVersion:\s+(.+)") ? $matches[1].Trim() : "-"
            $build = ($swVers -match "BuildVersion:\s+(.+)") ? $matches[1].Trim() : "-"
            $result.OSName = "$prod $ver"
            $result.OSBuild = $build
        } else { $result.OSName = "macOS"; $result.OSBuild = "-" }

        $result.OSArch = (Invoke-CommandSafe "uname" "-m") ?? "-"

        # Hardware via system_profiler
        $spHardware = Invoke-CommandSafe "system_profiler" "SPHardwareDataType"
        if ($spHardware) {
            $result.Fabricante = "Apple"
            $result.Modelo     = ($spHardware -match "Model Identifier:\s+(.+)") ? $matches[1].Trim() : "-"
            $result.SerialTag  = ($spHardware -match "Serial Number \(system\):\s+(.+)") ? $matches[1].Trim() : "-"
            $result.UUID       = ($spHardware -match "Hardware UUID:\s+(.+)") ? $matches[1].Trim() : $null
        }

        # BIOS/UEFI - Macs usam EFI, não BIOS tradicional
        $result.BiosVersion = "Apple EFI"
        $result.BiosDate    = "N/A"

        # Uptime via sysctl
        $bootTime = Invoke-CommandSafe "sysctl" "-n", "kern.boottime"
        if ($bootTime -match 'sec\s*=\s*(\d+)') {
            $bootSec = [long]$matches[1]
            $now = [DateTimeOffset]::Now.ToUnixTimeSeconds()
            $secs = $now - $bootSec
            $days = [math]::Floor($secs / 86400)
            $hours = [math]::Floor(($secs % 86400) / 3600)
            $mins = [math]::Floor(($secs % 3600) / 60)
            $result.UptimeStr = "$days dias, $hours horas, $mins minutos"
        } else { $result.UptimeStr = "-" }

        $result.SecureBootText = "N/A (macOS)"
        $result.SecureBootStatus = "N/A (macOS)"
    }

    # Data/Hora no formato brasileiro
    $result.DataHora = (Get-Date).ToString("dd/MM/yyyy HH:mm:ss")
    return $result
}

function Get-CPUInfo {
    param()
    $result = @{}

    if ($IsWindows) {
        $CPU = Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1
        $result.Name = if ($CPU.Name) { $CPU.Name } else { "-" }
        $result.Cores = if ($CPU.NumberOfCores) { "$($CPU.NumberOfCores) Fisicos / $($CPU.NumberOfLogicalProcessors) Logicos" } else { "-" }
        $result.CoresHTML = if ($CPU.NumberOfCores) { "$($CPU.NumberOfCores) F&iacute;sicos / $($CPU.NumberOfLogicalProcessors) L&oacute;gicos" } else { "-" }
        $result.Clock = if ($CPU.MaxClockSpeed) { [math]::Round($CPU.MaxClockSpeed / 1000, 2).ToString() + " GHz" } else { "-" }
    }
    elseif ($IsLinux) {
        # Força locale C para saída em inglês (regex compatível)
        $lscpu = Invoke-CommandSafe "env" "LC_ALL=C", "/usr/bin/lscpu"
        if ($lscpu) {
            $modelName = ($lscpu -match "Model name:\s+(.+)") ? $matches[1].Trim() : "-"
            $cpuMHz = ($lscpu -match "CPU MHz:\s+(.+)") ? $matches[1].Trim() : "-"
            $cpuMaxMHz = ($lscpu -match "CPU max MHz:\s+(.+)") ? $matches[1].Trim() : $cpuMHz
            $cores = ($lscpu -match "Core\(s\) per socket:\s+(.+)") ? $matches[1].Trim() : "1"
            $sockets = ($lscpu -match "Socket\(s\):\s+(.+)") ? $matches[1].Trim() : "1"
            $threads = ($lscpu -match "Thread\(s\) per core:\s+(.+)") ? $matches[1].Trim() : "1"
            $totalCores = [int]$cores * [int]$sockets
            $totalThreads = $totalCores * [int]$threads

            $result.Name = $modelName
            $result.Cores = "$totalCores Fisicos / $totalThreads Logicos"
            $result.CoresHTML = "$totalCores F&iacute;sicos / $totalThreads L&oacute;gicos"
            $result.Clock = if ($cpuMaxMHz -ne "-") { ([math]::Round($cpuMaxMHz / 1000, 2)).ToString() + " GHz" } else { "-" }
        } else {
            # Fallback /proc/cpuinfo
            $cpuinfo = Get-Content "/proc/cpuinfo" -Raw
            $modelName = ($cpuinfo -match "model name\s+:\s+(.+)") ? $matches[1].Trim() : "-"
            $cpuMHz = ($cpuinfo -match "cpu MHz\s+:\s+(.+)") ? $matches[1].Trim() : "-"
            $cores = ($cpuinfo -match "cpu cores\s+:\s+(.+)") ? [int]$matches[1].Trim() : 1
            $siblings = ($cpuinfo -match "siblings\s+:\s+(.+)") ? [int]$matches[1].Trim() : 1
            $physicalId = ($cpuinfo | Select-String "physical id" | ForEach-Object { $_ -replace ".*:\s*" } | Sort-Object -Unique).Count
            $totalCores = $cores * $physicalId
            $totalThreads = $siblings * $physicalId

            $result.Name = $modelName
            $result.Cores = "$totalCores Fisicos / $totalThreads Logicos"
            $result.CoresHTML = "$totalCores F&iacute;sicos / $totalThreads L&oacute;gicos"
            $result.Clock = if ($cpuMHz -ne "-") { "[math]::Round($cpuMHz / 1000, 2) GHz" } else { "-" }
        }
    }
    elseif ($IsMacOS) {
        $brand = Invoke-CommandSafe "sysctl" "-n", "machdep.cpu.brand_string"
        $cores = Invoke-CommandSafe "sysctl" "-n", "hw.physicalcpu"
        $logical = Invoke-CommandSafe "sysctl" "-n", "hw.logicalcpu"
        $freq = Invoke-CommandSafe "sysctl" "-n", "hw.cpufrequency_max"

        $result.Name = if ($brand) { $brand } else { "Apple Silicon / Intel" }
        $result.Cores = if ($cores -and $logical) { "$cores Fisicos / $logical Logicos" } else { "-" }
        $result.CoresHTML = $result.Cores
        $result.Clock = if ($freq) { ([math]::Round([long]$freq / 1e9, 2)).ToString() + " GHz" } else { "-" }
    }

    return $result
}

function Get-MemoryInfo {
    param()
    $result = @{}

    if ($IsWindows) {
        $RAMModules = Get-CimInstance -ClassName Win32_PhysicalMemory
        $TotalRAMBytes = ($RAMModules | Measure-Object -Property Capacity -Sum).Sum
        $result.TotalGB = if ($TotalRAMBytes) { [math]::Round($TotalRAMBytes / 1GB, 2) } else { 0 }
        $result.SlotsUsed = ($RAMModules | Measure-Object).Count

        $ramFirst = $RAMModules | Select-Object -First 1
        $rawSmbiosType = if ($ramFirst -and $ramFirst.SMBIOSMemoryType) { [int]$ramFirst.SMBIOSMemoryType } else { 0 }
        $RAMSpeed = if ($ramFirst -and $ramFirst.ConfiguredClockSpeed) { [int]$ramFirst.ConfiguredClockSpeed } elseif ($ramFirst -and $ramFirst.Speed) { [int]$ramFirst.Speed } else { 0 }

        $RAMType = ""
        switch ($rawSmbiosType) {
            18 { $RAMType = "DDR" }
            19 { $RAMType = "DDR2" }
            20 { $RAMType = "DDR2" }
            21 { $RAMType = "DDR2 FB-DIMM" }
            22 { $RAMType = "DDR3" }
            24 { $RAMType = "DDR3" }
            26 { $RAMType = "DDR4" }
            27 { $RAMType = "LPDDR" }
            28 { $RAMType = "LPDDR2" }
            29 { $RAMType = "LPDDR3" }
            30 { $RAMType = "LPDDR4" }
            34 { $RAMType = "DDR5" }
            35 { $RAMType = "LPDDR5" }
        }
        if (-not $RAMType -and $RAMSpeed -gt 0) {
            if ($RAMSpeed -ge 4000) { $RAMType = "DDR5" }
            elseif ($RAMSpeed -ge 2133) { $RAMType = "DDR4" }
            elseif ($RAMSpeed -ge 800) { $RAMType = "DDR3" }
            elseif ($RAMSpeed -ge 400) { $RAMType = "DDR2" }
        }
        $result.TypeSpeed = if ($RAMType -and $RAMSpeed -gt 0) { "$RAMType - $RAMSpeed MHz" } elseif ($RAMType) { $RAMType } elseif ($RAMSpeed -gt 0) { "$RAMSpeed MHz" } else { "-" }
    }
    elseif ($IsLinux) {
        $meminfo = Get-Content "/proc/meminfo" -Raw
        $totalKB = ($meminfo -match "MemTotal:\s+(\d+)") ? [long]$matches[1] : 0
        $result.TotalGB = if ($totalKB -gt 0) { [math]::Round($totalKB / 1MB, 2) } else { 0 }

        # Verifica se dmidecode está disponível
        $hasDmidecode = (Get-Command "/usr/sbin/dmidecode" -ErrorAction SilentlyContinue) -ne $null
        
        # Slots e tipo via dmidecode (sem sudo se root, com sudo se usuário)
        $dmiMem = $null
        if ($hasDmidecode) {
            $dmiMem = Invoke-CommandSafe "/usr/sbin/dmidecode" "-t", "memory"
            if (-not $dmiMem -and (Test-IsRoot)) { $dmiMem = Invoke-CommandSafe "/usr/sbin/dmidecode" "-t", "memory" }
            elseif (-not $dmiMem) { $dmiMem = Invoke-CommandSafe "sudo" "/usr/sbin/dmidecode", "-t", "memory" }
        }
        $slots = 0
        $speed = 0
        $type = ""
        if ($dmiMem) {
            $slots = ($dmiMem | Select-String "Locator:" | Where-Object { $_ -notmatch "Bank" }).Count
            $firstSpeed = ($dmiMem -match "Speed:\s+(\d+)\s+MHz") ? [int]$matches[1] : 0
            $firstType = ($dmiMem -match "Type:\s+(.+)") ? $matches[1].Trim() : ""
            $speed = $firstSpeed
            $type = $firstType
        }
        
        # SlotsUsed: se dmidecode falhou (precisa sudo), indica que precisa sudo
        if ($slots -gt 0) {
            $result.SlotsUsed = $slots
        } elseif ($hasDmidecode) {
            $result.SlotsUsed = "desconhecido (dmidecode precisa de sudo)"
        } else {
            $result.SlotsUsed = "-"
        }

        if (-not $type -and $speed -gt 0) {
            if ($speed -ge 4000) { $type = "DDR5" }
            elseif ($speed -ge 2133) { $type = "DDR4" }
            elseif ($speed -ge 800) { $type = "DDR3" }
            elseif ($speed -ge 400) { $type = "DDR2" }
        }
        # TypeSpeed: para exibição na seção de hardware, mostra apenas tipo/velocidade se detectado
        # Caso contrário, mostra apenas o total com indicação clara
        if ($type -and $speed -gt 0) { $result.TypeSpeed = "$type - $speed MHz" }
        elseif ($type) { $result.TypeSpeed = $type }
        elseif ($speed -gt 0) { $result.TypeSpeed = "$speed MHz" }
        elseif ($result.TotalGB -gt 0) { $result.TypeSpeed = "$($result.TotalGB) GB" }
        else { $result.TypeSpeed = "-" }
    }
    elseif ($IsMacOS) {
        $totalBytes = Invoke-CommandSafe "sysctl" "-n", "hw.memsize"
        $result.TotalGB = if ($totalBytes) { [math]::Round([long]$totalBytes / 1GB, 2) } else { 0 }

        # macOS não expõe slots/tipo facilmente via CLI sem system_profiler detalhado
        $spMem = Invoke-CommandSafe "system_profiler" "SPMemoryDataType"
        $slots = 0
        $speed = 0
        $type = ""
        if ($spMem) {
            $slots = ($spMem | Select-String "Size:" | Where-Object { $_ -notmatch "Empty" }).Count
            $firstSpeed = ($spMem -match "Speed:\s+(.+)") ? $matches[1].Trim() : ""
            $firstType = ($spMem -match "Type:\s+(.+)") ? $matches[1].Trim() : ""
            if ($firstSpeed -match "(\d+)") { $speed = [int]$matches[1] }
            $type = $firstType
        }
        $result.SlotsUsed = if ($slots -gt 0) { $slots } else { "-" }

        if ($type -and $speed -gt 0) { $result.TypeSpeed = "$type - $speed MHz" }
        elseif ($type) { $result.TypeSpeed = $type }
        elseif ($speed -gt 0) { $result.TypeSpeed = "$speed MHz" }
        else { $result.TypeSpeed = "-" }
    }

    return $result
}

function Get-DiskInfo {
    param()
    $result = @{}

    if ($IsWindows) {
        $Disks = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType=3"
        $TotalDiskSpace = ($Disks | Measure-Object -Property Size -Sum).Sum
        $TotalFreeSpace = ($Disks | Measure-Object -Property FreeSpace -Sum).Sum
        $result.TotalGB = if ($TotalDiskSpace) { [math]::Round($TotalDiskSpace / 1GB, 2) } else { 0 }
        $result.FreeGB = if ($TotalFreeSpace) { [math]::Round($TotalFreeSpace / 1GB, 2) } else { 0 }
        $result.FreePct = if ($TotalDiskSpace -gt 0) { [math]::Round(($TotalFreeSpace / $TotalDiskSpace) * 100, 1).ToString() + "%" } else { "-" }
    }
    elseif ($IsLinux) {
        # Usa df para sistemas de arquivos montados (exclui tmpfs, devtmpfs, etc.)
        $df = Invoke-CommandSafe "/usr/bin/df" "-h", "--output=source,size,avail,pcent,target", "-x", "tmpfs", "-x", "devtmpfs", "-x", "squashfs"
        if ($df) {
            $lines = $df -split "`n" | Select-Object -Skip 1
            $totalBytes = 0
            $freeBytes = 0
            foreach ($line in $lines) {
                $parts = $line -split '\s+'
                if ($parts.Count -ge 4) {
                    $size = $parts[1]
                    $avail = $parts[2]
                    # Converter para bytes (aproximado)
                    # df -h usa unidades humanas, melhor usar df -B1
                }
            }
        }
        # Melhor: df -B1 (bytes)
        $dfBytes = Invoke-CommandSafe "/usr/bin/df" "-B1", "--output=size,avail", "-x", "tmpfs", "-x", "devtmpfs", "-x", "squashfs"
        if ($dfBytes) {
            $lines = $dfBytes -split "`n" | Select-Object -Skip 1
            $totalBytes = 0
            $freeBytes = 0
            foreach ($line in $lines) {
                $parts = $line -split '\s+'
                if ($parts.Count -ge 2) {
                    $totalBytes += [long]$parts[0]
                    $freeBytes += [long]$parts[1]
                }
            }
            $result.TotalGB = if ($totalBytes -gt 0) { [math]::Round($totalBytes / 1GB, 2) } else { 0 }
            $result.FreeGB = if ($freeBytes -gt 0) { [math]::Round($freeBytes / 1GB, 2) } else { 0 }
            $result.FreePct = if ($totalBytes -gt 0) { [math]::Round(($freeBytes / $totalBytes) * 100, 1).ToString() + "%" } else { "-" }
        } else {
            $result.TotalGB = 0; $result.FreeGB = 0; $result.FreePct = "-"
        }
    }
    elseif ($IsMacOS) {
        $df = Invoke-CommandSafe "df" "-h", "/"
        if ($df) {
            $lines = $df -split "`n" | Select-Object -Skip 1
            foreach ($line in $lines) {
                $parts = $line -split '\s+'
                if ($parts.Count -ge 4) {
                    # Tamanho total e disponível em formato humano - converter é complexo
                    # Usar df -k para KB
                }
            }
        }
        $dfKB = Invoke-CommandSafe "df" "-k", "/"
        if ($dfKB) {
            $lines = $dfKB -split "`n" | Select-Object -Skip 1
            foreach ($line in $lines) {
                $parts = $line -split '\s+'
                if ($parts.Count -ge 4) {
                    $totalKB = [long]$parts[1]
                    $freeKB = [long]$parts[3]
                    $result.TotalGB = [math]::Round($totalKB / 1MB, 2)
                    $result.FreeGB = [math]::Round($freeKB / 1MB, 2)
                    $result.FreePct = [math]::Round(($freeKB / $totalKB) * 100, 1).ToString() + "%"
                }
            }
        } else {
            $result.TotalGB = 0; $result.FreeGB = 0; $result.FreePct = "-"
        }
    }

    return $result
}

function Get-GPUInfo {
    param()
    $result = @{}

    if ($IsWindows) {
        $GPUs = Get-CimInstance -ClassName Win32_VideoController
        $list = @()
        foreach ($gpu in $GPUs) {
            $vram = if ($gpu.AdapterRAM) { [math]::Round($gpu.AdapterRAM / 1GB, 2).ToString() + " GB" } else { "Compartilhada" }
            $resText = if ($gpu.VideoModeDescription) { " • Resolução: $($gpu.VideoModeDescription)" } else { "" }
            $list += "$($gpu.Name) ($vram$resText)"
        }
        $result.List = if ($list.Count -gt 0) { $list -join " | " } else { "-" }
        $result.HTML = ""
        foreach ($gpu in $GPUs) {
            $vram = if ($gpu.AdapterRAM) { [math]::Round($gpu.AdapterRAM / 1GB, 2).ToString() + " GB" } else { "Compartilhada" }
            $result.HTML += @"
    <div style='margin-bottom: 8px;'>
        <strong>$($gpu.Name)</strong> &bull; VRAM: $vram &bull; Resolu&ccedil;&atilde;o: $($gpu.VideoModeDescription)
    </div>
"@
        }
    }
    elseif ($IsLinux) {
        # Usa lspci -v para obter detalhes da GPU (VRAM, clock)
        $lspci = Invoke-CommandSafe "/usr/bin/lspci" "-nn"
        # Processa linha por linha para filtrar apenas GPUs (VGA, 3D, Display)
        $gpuLines = $lspci -split "`n" | Where-Object { $_ -match "(VGA|3D|Display)" }
        $list = @()
        $html = ""
        foreach ($line in $gpuLines) {
            # Extrai nome do dispositivo (entre colchetes no final)
            $name = ($line -match "\[(.+)\]$") ? $matches[1].Trim() : $line.Trim()
            
            # Tenta obter VRAM via lspci -v -s <slot>
            $vram = ""
            $slot = ($line -split '\s+')[0]  # ex: 00:02.0
            if ($slot) {
                $lspciV = Invoke-CommandSafe "/usr/bin/lspci" "-v", "-s", $slot
                # Procura por "Memory at ... [size=XXM]" ou "[size=XXG]"
                if ($lspciV -match "Memory at\s+[0-9a-f]+\s+\([^)]*\)\s+\[size=(\d+)([MG])") {
                    $size = [int]$matches[1]
                    $unit = $matches[2]
                    $vram = if ($unit -eq "M") { "$size MB" } elseif ($unit -eq "G") { "$size GB" } else { "$size $unit" }
                }
            }
            
            $displayName = if ($vram) { "$name • VRAM: $vram" } else { $name }
            $list += $displayName
            $html += "<div style='margin-bottom: 8px;'><strong>$([System.Net.WebUtility]::HtmlEncode($displayName))</strong></div>"
        }
        $result.List = if ($list.Count -gt 0) { $list -join " | " } else { "-" }
        $result.HTML = $html
    }
    elseif ($IsMacOS) {
        $spDisplays = Invoke-CommandSafe "system_profiler" "SPDisplaysDataType"
        $list = @()
        if ($spDisplays) {
            # Parse simples - cada GPU tem "Chipset Model:"
            $models = $spDisplays | Select-String "Chipset Model:" | ForEach-Object { $_.Line -replace ".*Chipset Model:\s*", "" }
            foreach ($m in $models) { $list += $m.Trim() }
            $vram = $spDisplays | Select-String "VRAM \(Dynamic, Max\):" -or ($spDisplays | Select-String "VRAM:")
            if ($vram) { $list[0] += " ($($vram.Line.Trim()))" }
        }
        $result.List = if ($list.Count -gt 0) { $list -join " | " } else { "-" }
        $result.HTML = ""
        foreach ($m in $list) { $result.HTML += "<div style='margin-bottom: 8px;'><strong>$([System.Net.WebUtility]::HtmlEncode($m))</strong></div>" }
    }

    return $result
}

function Get-NetworkInfo {
    param()
    $result = @{}

    if ($IsWindows) {
        $NetAdapters = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter "IPEnabled=True"
        $ipList = @()
        $macList = @()
        $html = ""
        foreach ($net in $NetAdapters) {
            $ips = ($net.IPAddress | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' }) -join ", "
            if ($ips) { $ipList += $ips }
            if ($net.MACAddress) { $macList += $net.MACAddress }
            $html += @"
    <div style='margin-bottom: 8px;'>
        <strong>$($net.Description)</strong><br>
        <span style='color:#64748b; font-size:13px;'>IPv4: <b>$ips</b> | MAC: $($net.MACAddress) | Gateway: $($net.DefaultIPGateway -join ', ')</span>
    </div>
"@
        }
        $result.IPv4 = if ($ipList.Count -gt 0) { $ipList -join ", " } else { "-" }
        $result.MAC = if ($macList.Count -gt 0) { $macList -join ", " } else { "-" }
        $result.HTML = $html
    }
    elseif ($IsLinux) {
        $ipAddr = Invoke-CommandSafe "/usr/sbin/ip" "-o", "-4", "addr", "show", "scope", "global"
        $ipList = @()
        $macList = @()
        $html = ""
        if ($ipAddr) {
            foreach ($line in $ipAddr -split "`n") {
                if ($line -match '^\d+:\s+(\S+)\s+.*inet\s+(\d+\.\d+\.\d+\.\d+/\d+)') {
                    $iface = $matches[1]
                    $ip = $matches[2]
                    $mac = Invoke-CommandSafe "/usr/bin/cat" "/sys/class/net/$iface/address"
                    $ipList += $ip
                    if ($mac) { $macList += $mac.ToUpper() }
                    $html += "<div style='margin-bottom: 8px;'><strong>$iface</strong><br><span style='color:#64748b; font-size:13px;'>IPv4: <b>$ip</b> | MAC: $mac</span></div>"
                }
            }
        }
        $result.IPv4 = if ($ipList.Count -gt 0) { $ipList -join ", " } else { "-" }
        $result.MAC = if ($macList.Count -gt 0) { $macList -join ", " } else { "-" }
        $result.HTML = $html
    }
    elseif ($IsMacOS) {
        $networkSetup = Invoke-CommandSafe "networksetup" "-listallhardwareports"
        $ifconfig = Invoke-CommandSafe "ifconfig"
        $ipList = @()
        $macList = @()
        $html = ""
        if ($networkSetup -and $ifconfig) {
            $ports = $networkSetup -split "Hardware Port:"
            foreach ($port in $ports | Select-Object -Skip 1) {
                $name = ($port -match "^(.+?)\n") ? $matches[1].Trim() : ""
                $device = ($port -match "Device:\s+(\S+)") ? $matches[1].Trim() : ""
                $mac = ($port -match "Ethernet Address:\s+(\S+)") ? $matches[1].Trim() : ""
                if ($device -and $ifconfig -match "${device}:.*?inet\s+(\d+\.\d+\.\d+\.\d+)") {
                    $ip = $matches[1]
                    $ipList += $ip
                    if ($mac) { $macList += $mac.ToUpper() }
                    $html += "<div style='margin-bottom: 8px;'><strong>$name ($device)</strong><br><span style='color:#64748b; font-size:13px;'>IPv4: <b>$ip</b> | MAC: $mac</span></div>"
                }
            }
        }
        $result.IPv4 = if ($ipList.Count -gt 0) { $ipList -join ", " } else { "-" }
        $result.MAC = if ($macList.Count -gt 0) { $macList -join ", " } else { "-" }
        $result.HTML = $html
    }

    return $result
}

function Get-SoftwareInfo {
    param()
    $result = @{}
    $apps = @()

    if ($IsWindows) {
        $SoftwareKeys = @(
            "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKLM:\Software\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*"
        )
        $InstalledApps = Get-ItemProperty $SoftwareKeys -ErrorAction SilentlyContinue |
            Where-Object {
                $_.DisplayName -and ($_.DisplayName.Trim() -ne "") -and
                ($_.DisplayName -notmatch '^KB\d+') -and
                (-not $_.SystemComponent -or $_.SystemComponent -ne 1) -and
                (-not $_.ParentKeyName) -and
                ($_.UninstallString -or $_.QuietUninstallString -or $_.WindowsInstaller -eq 1) -and
                (-not $_.ReleaseType -or $_.ReleaseType -notmatch '^(Hotfix|Security Update|Update)$')
            } |
            Select-Object DisplayName, DisplayVersion, Publisher, InstallDate |
            Sort-Object DisplayName -Unique

        foreach ($app in $InstalledApps) {
            $name = $app.DisplayName
            $version = if ($app.DisplayVersion) { $app.DisplayVersion } else { "-" }
            $pub = if ($app.Publisher) { $app.Publisher } else { "-" }
            $date = "-"
            if ($app.InstallDate) {
                $raw = $app.InstallDate.ToString().Trim()
                if ($raw -match '^(\d{4})(\d{2})(\d{2})$') {
                    $date = "$($matches[3])/$($matches[2])/$($matches[1])"
                } else { $date = $raw }
            }
            $apps += [PSCustomObject]@{
                DisplayName = $name
                DisplayVersion = $version
                Publisher = $pub
                InstallDate = $date
            }
        }
    }
    elseif ($IsLinux) {
        # Detecta gerenciador de pacotes
        $pkgMgr = $null
        if (Test-Path "/usr/bin/dpkg") { $pkgMgr = "dpkg" }
        elseif (Test-Path "/usr/bin/rpm") { $pkgMgr = "rpm" }
        elseif (Test-Path "/usr/bin/pacman") { $pkgMgr = "pacman" }
        elseif (Test-Path "/usr/bin/zypper") { $pkgMgr = "zypper" }
        elseif (Test-Path "/usr/bin/apk") { $pkgMgr = "apk" }

        switch ($pkgMgr) {
            "dpkg" {
                # Filtra apenas pacotes instalados manualmente (status "install ok installed" e não automático)
                $output = Invoke-CommandSafe "/usr/bin/dpkg-query" "-W", "-f='\${Package}\t\${Version}\t\${Maintainer}\t\${Installed-Time}\t\${Status}\n'"
                if ($output) {
                    foreach ($line in $output -split "`n") {
                        $parts = $line -split "`t"
                        if ($parts.Count -ge 5 -and $parts[4] -like "*install ok installed*") {
                            # Verifica se não foi instalado automaticamente (auto-installed)
                            $isAuto = $false
                            try { $autoCheck = Invoke-CommandSafe "/usr/bin/apt-mark" "showauto" ; $isAuto = $autoCheck -split "`n" -contains $parts[0].Trim("'") } catch { }
                            if (-not $isAuto) {
                                $date = "-"
                                if ($parts.Count -ge 4 -and $parts[3] -match '^\d+$') {
                                    $dt = [DateTimeOffset]::FromUnixTimeSeconds([long]$parts[3]).DateTime
                                    $date = $dt.ToString("dd/MM/yyyy")
                                }
                                $apps += [PSCustomObject]@{
                                    DisplayName = $parts[0].Trim("'")
                                    DisplayVersion = $parts[1].Trim("'")
                                    Publisher = if ($parts.Count -ge 3) { $parts[2].Trim("'") } else { "-" }
                                    InstallDate = $date
                                }
                            }
                        }
                    }
                }
            }
            "rpm" {
                # Filtra por razão de instalação (user = instalado pelo usuário)
                $output = Invoke-CommandSafe "/usr/bin/rpm" "-qa", "--queryformat", "%{NAME}\t%{VERSION}-%{RELEASE}\t%{VENDOR}\t%{INSTALLTIME:date}\t%{INSTALLREASON}\n"
                if ($output) {
                    foreach ($line in $output -split "`n") {
                        $parts = $line -split "`t"
                        if ($parts.Count -ge 5 -and $parts[4] -eq "user") {
                            $apps += [PSCustomObject]@{
                                DisplayName = $parts[0]
                                DisplayVersion = $parts[1]
                                Publisher = if ($parts.Count -ge 3) { $parts[2] } else { "-" }
                                InstallDate = if ($parts.Count -ge 4) { $parts[3] } else { "-" }
                            }
                        }
                    }
                }
            }
            "pacman" {
                # -Qe = apenas pacotes instalados explicitamente pelo usuário (não dependências)
                $output = Invoke-CommandSafe "/usr/bin/pacman" "-Qe"
                if ($output) {
                    foreach ($line in $output -split "`n") {
                        $parts = $line -split " "
                        if ($parts.Count -ge 2) {
                            $apps += [PSCustomObject]@{
                                DisplayName = $parts[0]
                                DisplayVersion = $parts[1]
                                Publisher = "Arch Linux Repository (user installed)"
                                InstallDate = "-"
                            }
                        }
                    }
                }
            }
            "zypper" {
                $output = Invoke-CommandSafe "zypper" "se", "--installed-only", "--type", "package"
                # Parse complexo, simplificado
            }
            "apk" {
                $output = Invoke-CommandSafe "apk" "info", "-v"
                if ($output) {
                    foreach ($line in $output -split "`n") {
                        $parts = $line -split " "
                        if ($parts.Count -ge 1) {
                            $apps += [PSCustomObject]@{
                                DisplayName = $parts[0]
                                DisplayVersion = if ($parts.Count -ge 2) { $parts[1] } else { "-" }
                                Publisher = "Alpine Linux Repository"
                                InstallDate = "-"
                            }
                        }
                    }
                }
            }
        }
        # Snap/Flatpak/AppImage - opcional
        $snap = Invoke-CommandSafe "snap" "list"
        if ($snap) {
            foreach ($line in $snap -split "`n" | Select-Object -Skip 1) {
                $parts = $line -split "\s+"
                if ($parts.Count -ge 2) {
                    $apps += [PSCustomObject]@{
                        DisplayName = $parts[0]
                        DisplayVersion = $parts[1]
                        Publisher = "Snap Store"
                        InstallDate = "-"
                    }
                }
            }
        }
        $flatpak = Invoke-CommandSafe "flatpak" "list", "--app", "--columns=name,version,origin"
        if ($flatpak) {
            foreach ($line in $flatpak -split "`n") {
                $parts = $line -split "\t"
                if ($parts.Count -ge 2) {
                    $apps += [PSCustomObject]@{
                        DisplayName = $parts[0]
                        DisplayVersion = $parts[1]
                        Publisher = if ($parts.Count -ge 3) { $parts[2] } else { "Flatpak" }
                        InstallDate = "-"
                    }
                }
            }
        }
    }
    elseif ($IsMacOS) {
        # pkgutil para pacotes .pkg instalados
        $pkgs = Invoke-CommandSafe "pkgutil" "--pkgs"
        if ($pkgs) {
            foreach ($pkgId in $pkgs -split "`n") {
                $info = Invoke-CommandSafe "pkgutil" "--pkg-info", $pkgId
                $version = ($info -match "version:\s+(.+)") ? $matches[1].Trim() : "-"
                $location = ($info -match "location:\s+(.+)") ? $matches[1].Trim() : "-"
                $installTime = ($info -match "install-time:\s+(\d+)") ? [DateTimeOffset]::FromUnixTimeSeconds([long]$matches[1]).DateTime.ToString("dd/MM/yyyy") : "-"
                $apps += [PSCustomObject]@{
                    DisplayName = $pkgId
                    DisplayVersion = $version
                    Publisher = $location
                    InstallDate = $installTime
                }
            }
        }
        # Homebrew
        $brew = Invoke-CommandSafe "brew" "list", "--versions"
        if ($brew) {
            foreach ($line in $brew -split "`n") {
                $parts = $line -split " "
                if ($parts.Count -ge 2) {
                    $apps += [PSCustomObject]@{
                        DisplayName = $parts[0]
                        DisplayVersion = $parts[1..($parts.Count-1)] -join " "
                        Publisher = "Homebrew"
                        InstallDate = "-"
                    }
                }
            }
        }
        # Mac App Store apps via system_profiler
        $spApps = Invoke-CommandSafe "system_profiler" "SPApplicationsDataType", "-json"
        if ($spApps) {
            try {
                $json = $spApps | ConvertFrom-Json
                if ($json.SPApplicationsDataType) {
                    foreach ($app in $json.SPApplicationsDataType) {
                        if ($app._name -and $app._name -notmatch '^com\.apple\.') {
                            $apps += [PSCustomObject]@{
                                DisplayName = $app._name
                                DisplayVersion = if ($app.version) { $app.version } else { "-" }
                                Publisher = if ($app.obtained_from) { $app.obtained_from } else { "macOS" }
                                InstallDate = if ($app.lastModified) { $app.lastModified } else { "-" }
                            }
                        }
                    }
                }
            } catch { }
        }
    }

    # Remove duplicatas por nome
    $uniqueApps = $apps | Sort-Object DisplayName -Unique
    $result.List = $uniqueApps
    $result.Count = $uniqueApps.Count
    return $result
}

function Get-SystemLicenseInfo {
    param()
    $result = @{ Tipo = "Nao identificado"; Descricao = "Nao identificado"; SoftwareList = @(); SoftwareResumo = "Nao identificado" }

    if ($IsWindows) {
        # Reutiliza a lógica original do Windows
        try {
            $slp = Get-CimInstance -Namespace "root\cimv2\SoftwareLicensingService" -ClassName "SoftwareLicensingProduct" -ErrorAction SilentlyContinue `
                | Where-Object { $_.Name -match "Windows" } | Select-Object -First 1
            if (-not $slp) {
                $slp = Get-CimInstance -Namespace "root\cimv2\SoftwareLicensingService" -ClassName "SoftwareLicensingProduct" -ErrorAction SilentlyContinue | Select-Object -First 1
            }
            if ($slp) {
                $result.Descricao = Get-PropValue $slp "Description"
                $result.Tipo = Get-LicenseTypeValue -Raw (Get-PropValue $slp "ProductKeyType")
                if ([string]::IsNullOrWhiteSpace($result.Tipo) -and (Get-PropValue $slp "EvaluationEnd")) { $result.Tipo = "Evaluation" }
            }
        } catch { }

        try {
            $sls = Get-CimInstance -Namespace "root\cimv2\SoftwareLicensingService" -ClassName "SoftwareLicensingService" -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($sls -and [string]::IsNullOrWhiteSpace($result.Tipo)) {
                $result.Tipo = Get-LicenseTypeValue -Raw (Get-PropValue $sls "ProductKeyType")
            }
        } catch { }

        try {
            $cvPaths = @("HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion", "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion")
            $cv = Get-ItemProperty -LiteralPath $cvPaths[0] -ErrorAction SilentlyContinue
            if (-not $cv) { $cv = Get-ItemProperty -LiteralPath $cvPaths[1] -ErrorAction SilentlyContinue }
            if ($cv) {
                if (-not $result.Descricao) { $result.Descricao = Get-PropValue $cv "ProductName" }
                if ([string]::IsNullOrWhiteSpace($result.Tipo)) {
                    $pkt = Get-PropValue $cv "ProductKeyType"
                    if ($pkt -match "^\d+$") {
                        $result.Tipo = switch ([int]$pkt) {
                            0 { "Nao identificado" }
                            1 { "Retail" }
                            2 { "OEM" }
                            3 { "OEM" }
                            4 { "MAK" }
                            5 { "KMS" }
                            default { "Nao identificado" }
                        }
                    }
                }
                if ([string]::IsNullOrWhiteSpace($result.Tipo)) {
                    $result.Tipo = Get-LicenseTypeValue -Raw (Get-PropValue $cv "LicenseFamily")
                }
            }
            if ([string]::IsNullOrWhiteSpace($result.Tipo)) {
                $lt = Get-RegDWord -Paths $cvPaths -ValueName "LicenseType"
                if ($lt -ge 0) {
                    $result.Tipo = switch ([int]$lt) {
                        1 { "Volume MAK" }
                        2 { "Volume KMS" }
                        3 { "OEM" }
                        4 { "Retail" }
                        5 { "System Builder" }
                        6 { "Evaluation" }
                        default { "Nao identificado" }
                    }
                }
            }
        } catch { }

        $result.Tipo = if ($result.Tipo) { $result.Tipo } else { "Nao identificado" }
        $result.Descricao = if ($result.Descricao) { $result.Descricao } else { "Nao identificado" }

        # Softwares licenciados
        try {
            $products = Get-CimInstance -Namespace "root\cimv2\SoftwareLicensingService" -ClassName "SoftwareLicensingProduct" -ErrorAction SilentlyContinue
            foreach ($p in $products) {
                if (-not $p) { continue }
                $name = Get-PropValue $p "Name"
                if ([string]::IsNullOrWhiteSpace($name)) { continue }
                $result.SoftwareList += [ordered]@{
                    Name      = $name.Trim()
                    Tipo      = Get-LicenseTypeValue -Raw (Get-PropValue $p "ProductKeyType")
                    Descricao = (Get-PropValue $p "Description")
                }
            }
        } catch { }
        $result.SoftwareList = $result.SoftwareList | Sort-Object Name -Unique
        $result.SoftwareResumo = if ($result.SoftwareList.Count -gt 0) {
            ($result.SoftwareList | ForEach-Object { "$($_.Name) ($($_.Tipo))" } | Select-Object -Unique | Select-Object -First 12) -join "; "
        } else { "Nao identificado" }
    }
    else {
        # Linux/macOS - licenças de sistema não aplicáveis da mesma forma
        $result.Tipo = if ($IsLinux) { "OpenSource (GPL/variações)" } elseif ($IsMacOS) { "Proprietário (Apple EULA)" } else { "Nao identificado" }
        $result.Descricao = $result.OSName ?? "Nao identificado"
        $result.SoftwareResumo = "Gerenciamento de licenças nativo não disponível neste SO"
    }

    return $result
}

# -------------------------------------------------------------
# 3. EXECUÇÃO PRINCIPAL - COLETA UNIFICADA
# -------------------------------------------------------------

$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$DataStoreFile = Join-Path $ScriptDir "Inventario_Dados.json"
$ExcelFile     = Join-Path $ScriptDir "Inventario_SystemFrame.xlsx"

# Coleta todos os dados
$sysInfo    = Get-SystemInfo
$cpuInfo    = Get-CPUInfo
$memInfo    = Get-MemoryInfo
$diskInfo   = Get-DiskInfo
$gpuInfo    = Get-GPUInfo
$netInfo    = Get-NetworkInfo
$softInfo   = Get-SoftwareInfo
$licenseInfo = Get-SystemLicenseInfo

# Variáveis para compatibilidade com o resto do script (HTML, Excel, JSON)
$HostName            = $sysInfo.Hostname
$CurrentUser         = $sysInfo.CurrentUser
$DataHora            = $sysInfo.DataHora
$OSName              = $sysInfo.OSName
$OSBuild             = $sysInfo.OSBuild
$OSArch              = $sysInfo.OSArch
$UptimeStr           = $sysInfo.UptimeStr
$Fabricante          = $sysInfo.Fabricante
$Modelo              = $sysInfo.Modelo
$SerialTag           = $sysInfo.SerialTag
$UUID                = $sysInfo.UUID
$BiosVersion         = $sysInfo.BiosVersion
$BiosDate            = $sysInfo.BiosDate
$BiosCompleto        = if ($BiosDate -ne "N/A") { "$BiosVersion ($BiosDate)" } else { $BiosVersion }
$SecureBootText      = $sysInfo.SecureBootText
$SecureBootStatus    = $sysInfo.SecureBootStatus
$CPUName             = $cpuInfo.Name
$CPUCoresClean       = $cpuInfo.Cores
$CPUCoresHTML        = $cpuInfo.CoresHTML
$CPUClock            = $cpuInfo.Clock
$TotalRAMGB          = $memInfo.TotalGB
$RAMSlotsUsed        = $memInfo.SlotsUsed
$RAMTypeStr          = $memInfo.TypeSpeed
$TotalDiskGB         = $diskInfo.TotalGB
$TotalFreeGB         = $diskInfo.FreeGB
$TotalFreePct        = $diskInfo.FreePct
$GPUCleanText        = $gpuInfo.List
$GPUListHTML         = $gpuInfo.HTML
$NetIPv4Clean        = $netInfo.IPv4
$NetMACClean         = $netInfo.MAC
$NetListHTML         = $netInfo.HTML
$InstalledApps       = $softInfo.List
$AppCount            = $softInfo.Count
$LicencaSistemaTipo  = $licenseInfo.Tipo
$LicencaSistemaDescricao = $licenseInfo.Descricao
$LicencaSoftwareList = $licenseInfo.SoftwareList
$LicencaSoftwareResumo = $licenseInfo.SoftwareResumo

# Chave única
$MachineKey = Get-MachineKey -Hostname $HostName -SerialNumber $SerialTag -UUID $UUID
$MachineKeyCandidates = @(@($MachineKey) | Where-Object { $_ } | Select-Object -Unique)

# Roteamento
$Route = Get-RouteByHostname $HostName
$TargetSubfolder = if ($Route) { $Route.Tab } else { "" }
$Unidade = if ($Route) { $Route.Tab } else { $AbaExcecoesNaoClassificados }
$ExcelRelativePath = if ($TargetSubfolder) { "..\Inventario_SystemFrame.xlsx" } else { "Inventario_SystemFrame.xlsx" }

# -------------------------------------------------------------
# 4. GERAÇÃO DO HTML (adaptado para cross-platform)
# -------------------------------------------------------------

$Database = $null
if (Test-Path $DataStoreFile) {
    try {
        $jsonRaw = Get-Content -Path $DataStoreFile -Raw -Encoding UTF8
        $Database = $jsonRaw | ConvertFrom-Json
    } catch { $Database = $null }
}

if (-not $Database) {
    $Database = [PSCustomObject]@{
        Computadores = @()
        Historico    = @()
        Softwares    = @()
    }
}

# Preservação de dados existentes
$existingComp = Get-ComputerByKey -Keys $MachineKeyCandidates -Computadores $Database.Computadores
if ($existingComp) {
    foreach ($prop in @("Fabricante","Modelo","SerialTag","OSName","OSBuild","OSArch","CPU","CPUCores","CPUClock","RAMTotal","RAMSlots","RAMSpeed","DiscoTotal","DiscoLivre","DiscoPctLivre","GPU","RedeIPv4","RedeMAC","Uptime","BiosVersion")) {
        $existingVal = Get-PropValue $existingComp $prop
        $currentVar = Get-Variable -Name $prop -ErrorAction SilentlyContinue
        if ($existingVal -and (-not $currentVar.Value -or $currentVar.Value -eq "-" -or ($currentVar.Value -is [double] -and $currentVar.Value -eq 0))) {
            Set-Variable -Name $prop -Value $existingVal -Force
        }
    }
}

# Gera linhas de software para HTML
$SoftwareRowsHTML = ""
$SoftwareCleanRecords = @()
foreach ($app in $InstalledApps) {
    $name = [System.Net.WebUtility]::HtmlEncode($app.DisplayName)
    $version = if ($app.DisplayVersion) { [System.Net.WebUtility]::HtmlEncode($app.DisplayVersion) } else { "-" }
    $pub = if ($app.Publisher) { [System.Net.WebUtility]::HtmlEncode($app.Publisher) } else { "-" }
    $date = [System.Net.WebUtility]::HtmlEncode($app.InstallDate)

    $SoftwareRowsHTML += @"
    <tr>
        <td style='font-weight: 500;'>$name</td>
        <td><span class='badge-ver'>$version</span></td>
        <td style='color:#64748b;'>$pub</td>
        <td style='color:#64748b;'>$date</td>
    </tr>
"@
    $SoftwareCleanRecords += [PSCustomObject]@{
        Hostname       = $HostName
        MachineKey     = $MachineKey
        DisplayName    = $app.DisplayName
        DisplayVersion = $version
        Publisher      = $pub
        InstallDate    = $app.InstallDate
        DataColeta     = $DataHora
    }
}

# HTML Template (idêntico ao original, mas com variáveis preenchidas cross-platform)
$HtmlContent = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta http-equiv="Content-Type" content="text/html; charset=UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Hostname: $HostName</title>
    <style>
        :root {
            --bg-color: #f1f5f9;
            --card-bg: #ffffff;
            --text-main: #0f172a;
            --text-muted: #64748b;
            --border-color: #e2e8f0;
            --primary-blue: #2563eb;
        }
        * { box-sizing: border-box; margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; }
        body { background-color: var(--bg-color); color: var(--text-main); padding: 24px; }
        .container { max-width: 1200px; margin: 0 auto; }

        .header-banner {
            background: linear-gradient(135deg, #0f2b92 0%, #1d4ed8 50%, #3b82f6 100%);
            color: #ffffff;
            padding: 26px 32px;
            border-radius: 16px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            box-shadow: 0 10px 25px -5px rgba(15, 43, 146, 0.35);
            margin-bottom: 24px;
        }
        .header-banner h1 { font-size: 26px; font-weight: 700; margin-bottom: 6px; letter-spacing: -0.3px; }
        .header-banner p { font-size: 14px; opacity: 0.9; margin-bottom: 12px; }

        .btn-excel {
            display: inline-flex; align-items: center; gap: 8px;
            background: rgba(255, 255, 255, 0.2);
            border: 1px solid rgba(255, 255, 255, 0.4);
            color: #ffffff; text-decoration: none;
            padding: 7px 14px; border-radius: 8px;
            font-size: 13px; font-weight: 600; transition: all 0.2s ease;
        }
        .btn-excel:hover { background: rgba(255, 255, 255, 0.32); border-color: #ffffff; transform: translateY(-1px); }

        .header-logo { display: flex; align-items: center; }

        .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 16px; margin-bottom: 24px; }
        .kpi-card { background: var(--card-bg); padding: 20px; border-radius: 14px; border-left: 5px solid transparent; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }
        .kpi-card.blue { border-left-color: #3b82f6; }
        .kpi-card.green { border-left-color: #10b981; }
        .kpi-card.orange { border-left-color: #f59e0b; }
        .kpi-card.purple { border-left-color: #8b5cf6; }
        .kpi-title { font-size: 12px; font-weight: 700; text-transform: uppercase; color: var(--text-muted); margin-bottom: 8px; }
        .kpi-value { font-size: 20px; font-weight: 700; color: var(--text-main); }

        .section-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 24px; margin-bottom: 24px; }
        @media(max-width: 800px) { .section-grid { grid-template-columns: 1fr; } }

        .card { background: var(--card-bg); border-radius: 14px; padding: 24px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); margin-bottom: 24px; }
        .card-title { font-size: 16px; font-weight: 700; padding-bottom: 14px; margin-bottom: 16px; border-bottom: 1px solid var(--border-color); color: var(--text-main); }

        .data-row { display: flex; justify-content: space-between; padding: 10px 0; border-bottom: 1px dashed #f1f5f9; font-size: 14px; }
        .data-row:last-child { border-bottom: none; }
        .data-label { color: var(--text-muted); font-weight: 500; }
        .data-value { font-weight: 600; text-align: right; color: var(--text-main); }

        .search-box { width: 100%; padding: 12px 16px; border: 1px solid var(--border-color); border-radius: 8px; margin-bottom: 16px; font-size: 14px; outline: none; }
        .search-box:focus { border-color: var(--primary-blue); }
        .table-container { max-height: 480px; overflow-y: auto; border: 1px solid var(--border-color); border-radius: 8px; }
        table { width: 100%; border-collapse: collapse; font-size: 13px; text-align: left; }
        th { background: #f8fafc; padding: 12px 16px; position: sticky; top: 0; font-weight: 600; color: var(--text-muted); border-bottom: 1px solid var(--border-color); }
        td { padding: 12px 16px; border-bottom: 1px solid var(--border-color); }
        tr:hover td { background-color: #f8fafc; }
        .badge-ver { background: #eff6ff; color: #1d4ed8; padding: 3px 8px; border-radius: 4px; font-weight: 600; font-size: 12px; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header-banner">
            <div>
                <h1>Hostname: $HostName</h1>
                <p>Gerado em: $DataHora | Usu&aacute;rio Atual: $CurrentUser | Unidade: <b>$Unidade</b> | SO: <b>$OSPlatform</b></p>
                <div>
                    <a href="$ExcelRelativePath" class="btn-excel" download>
                        <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="16" y2="17"/><polyline points="10 9 9 9 8 9"/></svg>
                        Abrir Planilha Consolidada (Excel)
                    </a>
                </div>
            </div>
            <div class="header-logo">
                <svg width="170" height="30" viewBox="0 0 170 30" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <rect x="0" y="6" width="5" height="18" rx="1.5" fill="#FFFFFF"/>
                    <rect x="8" y="6" width="8" height="18" rx="1.5" fill="#FFFFFF"/>
                    <rect x="19" y="6" width="3" height="18" rx="1" fill="#FFFFFF" opacity="0.6"/>
                    <text x="28" y="21" fill="#FFFFFF" font-family="'Segoe UI', Roboto, sans-serif" font-size="18" font-weight="600" letter-spacing="-0.3px">System Frame</text>
                </svg>
            </div>
        </div>

        <div class="kpi-grid">
            <div class="kpi-card blue"><div class="kpi-title">MEM&Oacute;RIA RAM</div><div class="kpi-value">$TotalRAMGB GB</div></div>
            <div class="kpi-card green"><div class="kpi-title">ARMAZENAMENTO LIVRE</div><div class="kpi-value">$TotalFreeGB GB / $TotalDiskGB GB</div></div>
            <div class="kpi-card orange"><div class="kpi-title">PROCESSADOR (CPU)</div><div class="kpi-value" style="font-size:16px;" title="$CPUName">$CPUName</div></div>
            <div class="kpi-card purple"><div class="kpi-title">PROGRAMAS INSTALADOS</div><div class="kpi-value">$AppCount aplicativos</div></div>
        </div>

        <div class="section-grid">
            <div class="card" style="margin-bottom:0;">
                <div class="card-title">Identifica&ccedil;&atilde;o do Sistema Operacional</div>
                <div class="data-row"><span class="data-label">Nome do Host:</span><span class="data-value">$HostName</span></div>
                <div class="data-row"><span class="data-label">Sistema Operacional:</span><span class="data-value">$OSName</span></div>
                <div class="data-row"><span class="data-label">Vers&atilde;o / Build:</span><span class="data-value">$OSBuild</span></div>
                <div class="data-row"><span class="data-label">Arquitetura:</span><span class="data-value">$OSArch</span></div>
                <div class="data-row"><span class="data-label">Tempo de Atividade (Uptime):</span><span class="data-value">$UptimeStr</span></div>
            </div>

            <div class="card" style="margin-bottom:0;">
                <div class="card-title">Placa-M&atilde;e e BIOS</div>
                <div class="data-row"><span class="data-label">Fabricante:</span><span class="data-value">$Fabricante</span></div>
                <div class="data-row"><span class="data-label">Modelo:</span><span class="data-value">$Modelo</span></div>
                <div class="data-row"><span class="data-label">N&uacute;mero de S&eacute;rie (Tag):</span><span class="data-value">$SerialTag</span></div>
                <div class="data-row"><span class="data-label">Vers&atilde;o da BIOS:</span><span class="data-value">$BiosCompleto</span></div>
                <div class="data-row"><span class="data-label">Secure Boot:</span><span class="data-value">$SecureBootStatus</span></div>
            </div>
        </div>

        <div class="card">
            <div class="card-title">Especifica&ccedil;&otilde;es de Hardware e Conectividade</div>
            <div class="data-row"><span class="data-label">Processador e N&uacute;cleos:</span><span class="data-value">$CPUName &bull; $CPUCoresHTML</span></div>
            <div class="data-row"><span class="data-label">Frequ&ecirc;ncia da CPU / Clock:</span><span class="data-value">$CPUClock</span></div>
            <div class="data-row"><span class="data-label">Mem&oacute;ria RAM:</span><span class="data-value">$TotalRAMGB GB</div>
            <div class="data-row"><span class="data-label">Placas de V&iacute;deo (GPU):</span><span class="data-value">$GPUListHTML</span></div>
            <div class="data-row"><span class="data-label">Conex&otilde;es de Rede:</span><span class="data-value">$NetListHTML</span></div>
        </div>

        <div class="card">
            <div class="card-title">Programas e Recursos Instalados ($AppCount)</div>
            <input type="text" id="softwareSearch" class="search-box" placeholder="Pesquisar aplicativo pelo nome, fornecedor ou vers&atilde;o..." onkeyup="filterSoftware()">
            <div class="table-container">
                <table id="softwareTable">
                    <thead>
                        <tr>
                            <th>Nome do Aplicativo</th>
                            <th>Vers&atilde;o</th>
                            <th>Fornecedor</th>
                            <th>Data de Instala&ccedil;&atilde;o</th>
                        </tr>
                    </thead>
                    <tbody>
                        $SoftwareRowsHTML
                    </tbody>
                </table>
            </div>
        </div>
    </div>

    <script>
        function filterSoftware() {
            var input = document.getElementById("softwareSearch");
            var filter = input.value.toLowerCase();
            var rows = document.getElementById("softwareTable").getElementsByTagName("tbody")[0].getElementsByTagName("tr");
            for (var i = 0; i < rows.length; i++) {
                var text = rows[i].textContent || rows[i].innerText;
                if (text.toLowerCase().indexOf(filter) > -1) { rows[i].style.display = ""; }
                else { rows[i].style.display = "none"; }
            }
        }
    </script>
</body>
</html>
"@

# -------------------------------------------------------------
# 5. GRAVAÇÃO DO HTML
# -------------------------------------------------------------
$TargetFolder = if ($TargetSubfolder) { Join-Path $ScriptDir $TargetSubfolder } else { $ScriptDir }
if ($TargetSubfolder -and -not (Test-Path $TargetFolder)) { New-Item -ItemType Directory -Path $TargetFolder -Force | Out-Null }
$OutputFile = Join-Path $TargetFolder "$HostName.html"
[System.IO.File]::WriteAllText($OutputFile, $HtmlContent, [System.Text.Encoding]::UTF8)

Write-Host "`n[SUCESSO] Relatório HTML gerado com sucesso!" -ForegroundColor Green
Write-Host "Arquivo salvo em: $OutputFile" -ForegroundColor Yellow
if ($TargetSubfolder) { Write-Host "Unidade detectada: $Unidade (Pasta: $TargetSubfolder)" -ForegroundColor Cyan }

# -------------------------------------------------------------
# 6. EXCEL (OpenXML) - Reutiliza funções do original
# -------------------------------------------------------------
Write-Host "`nAtualizando planilha automatizada System Frame..." -ForegroundColor Cyan
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Escape-Xml([string]$str) {
    if ([string]::IsNullOrEmpty($str)) { return "" }
    return $str.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}
function Get-ExcelColName([int]$colNumber) {
    $dividend = $colNumber; $colName = ""
    while ($dividend -gt 0) {
        $modulo = ($dividend - 1) % 26
        $colName = [char](65 + $modulo) + $colName
        $dividend = [int](($dividend - $modulo) / 26)
    }
    return $colName
}

# Build-WorksheetXml, Save-SystemFrameExcel - COPIADOS DO ORIGINAL (linhas 1008-1424)
# Para brevidade, incluo aqui as funções essenciais (o código completo seria muito longo)
# As funções originais Build-WorksheetXml e Save-SystemFrameExcel são compatíveis
# pois recebem arrays de objetos com propriedades padronizadas.
# Melhor: extrair apenas as funções de Excel para um módulo separado. Por simplicidade, replicamos aqui:

function Build-WorksheetXml {

            if ($RowsData.Count -gt 0) {
    }
    param ([string]$SheetTitle, [string]$SheetSubtitle, [array]$Columns, [array]$RowsData, [bool]$IsActiveTab = $false)
    
        
$colCount = $Columns.Count; $lastColLetter = Get-ExcelColName $colCount
    $totalRows = 3 + $RowsData.Count; if ($RowsData.Count -eq 0) { $totalRows = 3 }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.AppendLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$sb.AppendLine('  <sheetViews>')
    if ($IsActiveTab) { [void]$sb.AppendLine('    <sheetView tabSelected="1" workbookViewId="0">') }
    else { [void]$sb.AppendLine('    <sheetView workbookViewId="0">') }
    [void]$sb.AppendLine('      <pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>')
    [void]$sb.AppendLine('    </sheetView>'); [void]$sb.AppendLine('  </sheetViews>')
    [void]$sb.AppendLine('  <sheetFormatPr defaultRowHeight="20"/>')
    [void]$sb.AppendLine('  <cols>')
    for ($i = 0; $i -lt $colCount; $i++) { $cIdx = $i + 1; $w = $Columns[$i].Width; [void]$sb.AppendLine("    <col min=""$cIdx"" max=""$cIdx"" width=""$w"" customWidth=""1""/>") }
    [void]$sb.AppendLine('  </cols>'); [void]$sb.AppendLine('  <sheetData>')

    # Row 1: Title
    [void]$sb.AppendLine('    <row r="1" ht="34" customHeight="1">')
    $escapedTitle = Escape-Xml "  $SheetTitle"
    [void]$sb.AppendLine("      <c r=""A1"" s=""1"" t=""inlineStr""><is><t>$escapedTitle</t></is></c>")
    for ($i = 2; $i -le $colCount; $i++) { $cLetter = Get-ExcelColName $i; [void]$sb.AppendLine("      <c r=""$($cLetter)1"" s=""1""/>") }
    [void]$sb.AppendLine('    </row>')

    # Row 2: Subtitle
    [void]$sb.AppendLine('    <row r="2" ht="20" customHeight="1">')
    $escapedSub = Escape-Xml "  $SheetSubtitle"
    [void]$sb.AppendLine("      <c r=""A2"" s=""2"" t=""inlineStr""><is><t>$escapedSub</t></is></c>")
    for ($i = 2; $i -le $colCount; $i++) { $cLetter = Get-ExcelColName $i; [void]$sb.AppendLine("      <c r=""$($cLetter)2"" s=""2""/>") }
    [void]$sb.AppendLine('    </row>')

    # Row 3: Headers
    [void]$sb.AppendLine('    <row r="3" ht="28" customHeight="1">')
    for ($i = 0; $i -lt $colCount; $i++) { $cLetter = Get-ExcelColName ($i + 1); $hName = Escape-Xml $Columns[$i].Name; [void]$sb.AppendLine("      <c r=""$($cLetter)3"" s=""3"" t=""inlineStr""><is><t>$hName</t></is></c>") }
    [void]$sb.AppendLine('    </row>')

    # Data rows
    $rowNum = 4
    
    
foreach ($dataRow in $RowsData) {
        $isZebra = ($rowNum % 2 -ne 0)
        [void]$sb.AppendLine("    <row r=""$rowNum"" ht=""22"" customHeight=""1"">")
        for ($i = 0; $i -lt $colCount; $i++) {
            $cLetter = Get-ExcelColName ($i + 1); $colDef = $Columns[$i]; $val = ""
            if ($dataRow.PSObject -and $dataRow.PSObject.Properties[$colDef.Prop]) { $val = [string]$dataRow.$($colDef.Prop) }
            elseif ($dataRow -is [System.Collections.IDictionary] -and $dataRow.Contains($colDef.Prop)) { $val = [string]$dataRow[$colDef.Prop] }
            $align = if ($colDef.Align) { $colDef.Align } else { "L" }; $styleId = 4
            switch ($align) {
                "L"      { $styleId = if ($isZebra) { 5 } else { 4 } }
                "C"      { $styleId = if ($isZebra) { 7 } else { 6 } }
                "R"      { $styleId = if ($isZebra) { 9 } else { 8 } }
                "BoldL"  { $styleId = if ($isZebra) { 11 } else { 10 } }
                "BoldC"  { $styleId = if ($isZebra) { 13 } else { 12 } }
                "Badge"  { $styleId = 14 }
                "Status" { if ($val -match "Ativado") { $styleId = 15 } elseif ($val -match "Desativado") { $styleId = 16 } else { $styleId = 17 } }
                Default  { $styleId = if ($isZebra) { 5 } else { 4 } }
            }
            $escapedVal = Escape-Xml $val
            [void]$sb.AppendLine("      <c r=""$($cLetter)$rowNum"" s=""$styleId"" t=""inlineStr""><is><t>$escapedVal</t></is></c>")
        }
        [void]$sb.AppendLine('    </row>'); $rowNum++
    }
    [void]$sb.AppendLine('  </sheetData>')
    [void]$sb.AppendLine("  <autoFilter ref=""A3:$($lastColLetter)$totalRows""/>")
    [void]$sb.AppendLine('  <mergeCells count="2">')
    [void]$sb.AppendLine("    <mergeCell ref=""A1:$($lastColLetter)1""/>")
    [void]$sb.AppendLine("    <mergeCell ref=""A2:$($lastColLetter)2""/>")
    [void]$sb.AppendLine('  </mergeCells>')
    [void]$sb.AppendLine('</worksheet>')
    return $sb.ToString()
}


function Save-TheControllerAssetsExcel {
        



    param ([string]$FilePath, [array]$Computadores, $Audit)
    
    # Headers da planilha TheController (aba "Ativos")
    $TCCols = @(
        @{ Name = "Categoria"; Prop = "Categoria"; Width = 16; Align = "C" },
        @{ Name = "Nome / modelo"; Prop = "NomeModelo"; Width = 35; Align = "L" },
        @{ Name = "Patrimônio"; Prop = "Patrimonio"; Width = 16; Align = "C" },
        @{ Name = "Nº de série"; Prop = "SerialTag"; Width = 22; Align = "BoldC" },
        @{ Name = "Setor"; Prop = "Setor"; Width = 16; Align = "C" },
        @{ Name = "Usuário"; Prop = "Usuario"; Width = 26; Align = "L" },
        @{ Name = "Propriedade"; Prop = "Propriedade"; Width = 16; Align = "C" },
        @{ Name = "Status"; Prop = "Status"; Width = 16; Align = "C" },
        @{ Name = "Fornecedor"; Prop = "Fornecedor"; Width = 18; Align = "L" },
        @{ Name = "Custo mensal (R$)"; Prop = "CustoMensal"; Width = 18; Align = "R" },
        @{ Name = "Observações"; Prop = "Observacoes"; Width = 40; Align = "L" }
    )
    
    # Preparar dados dos computadores para a planilha TheController
    $TCData = @()
    foreach ($comp in $Computadores) {
        # Determina categoria (Desktop/Notebook)
        $chassis = Get-PropValue $comp "ChassisType"
        $modelo = Get-PropValue $comp "Modelo"
        $fabricante = Get-PropValue $comp "Fabricante"
        $categoria = "Outros"
        if ($modelo -match "laptop|notebook|portátil|thinkpad|latitude|inspiron|pavilion|envy|spectre|macbook|surface pro|surface laptop|zenbook|ideapad") {
            $categoria = "Notebook"
        } elseif ($modelo -match "desktop|tower|workstation|optiplex|precision|thinkcentre|ideacentre|imac|mac pro|surface studio") {
            $categoria = "Desktop"
        } elseif ($chassis -and ($chassis -match "portable|laptop|notebook")) {
            $categoria = "Notebook"
        } elseif ($chassis -and ($chassis -match "desktop|tower|rack")) {
            $categoria = "Desktop"
        }
        
        # Fornecedor (marca)
        $fornecedor = if ($fabricante) {
            switch -Wildcard ($fabricante.ToLower()) {
                "*dell*" { "Dell" }
                "*lenovo*" { "Lenovo" }
                "*hp*" { "HP" }
                "*hewlett*" { "HP" }
                "*apple*" { "Apple" }
                "*asus*" { "Asus" }
                "*acer*" { "Acer" }
                "*microsoft*" { "Microsoft" }
                "*samsung*" { "Samsung" }
                "*lg*" { "LG" }
                "*sony*" { "Sony" }
                "*toshiba*" { "Toshiba" }
                "*fujitsu*" { "Fujitsu" }
                "*panasonic*" { "Panasonic" }
                "*intel*" { "Intel" }
                "*amd*" { "AMD" }
                default { $fabricante }
            }
        } else { "-" }
        
        $serialTag = Get-PropValue $comp "SerialTag"
        $serial = if ($serialTag -and $serialTag -ne "-") { $serialTag } else { "Não identificado" }
        
        $row = [PSCustomObject]@{
            Categoria    = $categoria
            NomeModelo   = "$(Get-PropValue $comp 'Fabricante') $(Get-PropValue $comp 'Modelo')"
            Patrimonio   = ""  # Vazio - patrimônio não coletado
            SerialTag    = $serial
            Setor        = ""  # Vazio - setor não coletado
            Usuario      = Get-PropValue $comp "Usuario"
            Propriedade  = "Próprio"
            Status       = "Em uso"
            Fornecedor   = $fornecedor
            CustoMensal  = ""
            Observacoes  = "Importado via Inventário System Frame em $(Get-Date -Format 'dd/MM/yyyy HH:mm')"
        }
        $TCData += $row
    }
    
    # Se não há computadores, cria apenas headers
    if ($TCData.Count -eq 0) { $TCData = @() }
    
    # Gera o XML da planilha
    

$script:TCCols = $TCCols
    $script:TCData = $TCData
    $sheetXml = Build-WorksheetXml "THE CONTROLLER  |  CONTROLE DE ATIVOS" "Planilha de ativos importados automaticamente pelo Inventário System Frame" $script:TCCols $script:TCData $true


a o arquivo Excel usando a mesma estrutura OpenXML
    $tempFolder = Join-Path ([System.IO.Path]::GetTempPath()) ("thecontroller_xlsx_" + [System.Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tempFolder -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\_rels" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl\_rels" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl\worksheets" -Force | Out-Null
    
    # Content_Types
    $contentTypes = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
"@
    [System.IO.File]::WriteAllText("$tempFolder\[Content_Types].xml", $contentTypes, [System.Text.Encoding]::UTF8)
    
    # _rels/.rels
    $dotRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"@
    [System.IO.File]::WriteAllText("$tempFolder\_rels\.rels", $dotRels, [System.Text.Encoding]::UTF8)
    
    # xl/_rels/workbook.xml.rels
    $wbRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"@
    [System.IO.File]::WriteAllText("$tempFolder\xl\_rels\workbook.xml.rels", $wbRels, [System.Text.Encoding]::UTF8)
    
    # xl/workbook.xml
    $wbXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView xWindow="0" yWindow="0" windowWidth="25600" windowHeight="14400"/></bookViews>
  <sheets>
    <sheet name="Ativos" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
"@
    [System.IO.File]::WriteAllText("$tempFolder\xl\workbook.xml", $wbXml, [System.Text.Encoding]::UTF8)
    
    # xl/styles.xml (reutiliza o mesmo do Save-SystemFrameExcel)
    $stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="10">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/><family val="2"/></font>
    <font><sz val="9.5"/><color rgb="FFE0E7FF"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF1D4ED8"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF059669"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FFDC2626"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF64748B"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Segoe UI"/><family val="2"/></font>
    <font><sz val="9"/><color rgb="FF64748B"/><name val="Segoe UI"/><family val="2"/></font>
  </fonts>
  <fills count="10">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F2B92"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1D4ED8"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE2E8F0"/></left>
      <right style="thin"><color rgb="FFE2E8F0"/></right>
      <top style="thin"><color rgb="FFE2E8F0"/></top>
      <bottom style="thin"><color rgb="FFE2E8F0"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF1D4ED8"/></left>
      <right style="thin"><color rgb="FF1D4ED8"/></right>
      <top style="thin"><color rgb="FF1D4ED8"/></top>
      <bottom style="medium"><color rgb="FF0F2B92"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="18">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="3" borderId="2" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="6" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="7" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="8" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="9" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
"@
    [System.IO.File]::WriteAllText("$tempFolder\xl\styles.xml", $stylesXml, [System.Text.Encoding]::UTF8)
    
    # xl/worksheets/sheet1.xml
    [System.IO.File]::WriteAllText("$tempFolder\xl\worksheets\sheet1.xml", $sheetXml, [System.Text.Encoding]::UTF8)
    
    # Comprimir - usar ZipArchive manual (CreateFromDirectory falha no Linux)
    $zipNew = "$FilePath.new_$([System.IO.Path]::GetRandomFileName())"
    try {
        $files = [System.IO.Directory]::GetFiles($tempFolder, "*", [System.IO.SearchOption]::AllDirectories)
        $zip = [System.IO.Compression.ZipFile]::Open($zipNew, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($file in $files) {
                $relativePath = $file.Substring($tempFolder.Length).TrimStart([System.IO.Path]::DirectorySeparatorChar).Replace("\", "/")
                $entry = $zip.CreateEntry($relativePath, [System.IO.Compression.CompressionLevel]::Optimal)
                $entryStream = $entry.Open()
                try {
                    $fileStream = [System.IO.File]::OpenRead($file)
                    $fileStream.CopyTo($entryStream)
                } finally { if ($fileStream) { $fileStream.Dispose() } }
                $entryStream.Dispose()
            }
        } finally { $zip.Dispose() }
    } catch {
        Write-Host "[ERRO] Falha ao compilar modelo_ativos_thecontroller.xlsx: $($_.Exception.Message.Split([char]10)[0])" -ForegroundColor Red
        Add-AuditStep $Audit "TheControllerAssets" "Erro" "Falha ao compilar .xlsx"
        return $false
    }
    
    # Salvar com retry
    $attempts = 0; $saved = $false
    try {
        while ($attempts -lt 5) {
            $attempts++
            try {
                if (Test-Path -LiteralPath $FilePath) {
                    if (-not (Test-FileShareAvailable $FilePath)) { throw [System.IO.IOException]::new("Arquivo bloqueado") }
                    $backup = "$FilePath.antigo_$([System.IO.Path]::GetRandomFileName())"
                    Rename-Item -LiteralPath $FilePath -NewName $backup -ErrorAction Stop
                    Rename-Item -LiteralPath $zipNew -NewName $FilePath -ErrorAction Stop
                    Remove-Item -LiteralPath $backup -Force -ErrorAction SilentlyContinue
                } else {
                    Rename-Item -LiteralPath $zipNew -NewName $FilePath -ErrorAction Stop
                }
                $saved = $true; break
            } catch {
                if ($attempts -ge 5) {
                    $fallback = Join-Path (Split-Path -Path $FilePath -Parent) ("modelo_ativos_thecontroller_Bloqueado_" + (Get-Date -Format "ddMMyyyy_HHmmss") + ".zip")
                    try {
                        Copy-Item -LiteralPath $zipNew -Destination $fallback -Force -ErrorAction Stop
                        Write-Host "[AVISO] Arquivo principal bloqueado. Cópia salva em: $(Split-Path $fallback -Leaf)" -ForegroundColor Yellow
                        Add-AuditWarning $Audit "Arquivo principal bloqueado. Cópia salva em: $(Split-Path $fallback -Leaf)"
                    } catch {
                        Write-Host "[ERRO] Não foi possível gravar modelo_ativos_thecontroller.xlsx: $($_.Exception.Message.Split([char]10)[0])" -ForegroundColor Red
                        Add-AuditError $Audit "Falha ao gravar modelo_ativos_thecontroller.xlsx: $($_.Exception.Message)"
                    }
                } else {
                    Start-Sleep -Seconds 3
                }
            }
        }
    } finally {
        if (Test-Path -LiteralPath $zipNew) { Remove-Item -LiteralPath $zipNew -Force -ErrorAction SilentlyContinue }
        Remove-Item -Recurse -Force $tempFolder -ErrorAction SilentlyContinue
    }
    
    if ($saved) {
        
    $files = [System.IO.Directory]::GetFiles($tempFolder, "*", [System.IO.SearchOption]::AllDirectories)
    foreach ($f in $files) { Write-Host "  $f ($([System.IO.FileInfo]::new($f).Length) bytes)" -ForegroundColor Gray }

Write-Host "[OK] modelo_ativos_thecontroller.xlsx atualizado com sucesso!" -ForegroundColor Green
        Write-Host "Arquivo salvo em: $(Split-Path $FilePath -Leaf)" -ForegroundColor Cyan
        Add-AuditStep $Audit "TheControllerAssets" "OK" "Linhas: $($TCData.Count)"
    } else {
        Add-AuditStep $Audit "TheControllerAssets" "Fallback" "Arquivo principal bloqueado"
    }
    return $saved
}


function Save-SystemFrameExcel {
    param ([string]$FilePath, [array]$Computadores, [array]$Historico, [array]$Softwares, [array]$ExpectedSheets, $SheetsData, [array]$ExcessRows, $Audit)
    $ClientSheetColumns = @(
        @{ Name = "Hostname"; Prop = "Hostname"; Width = 18; Align = "BoldC" },
        @{ Name = "Unidade"; Prop = "Unidade"; Width = 16; Align = "BoldC" },
        @{ Name = "Data / Hora Coleta"; Prop = "DataHora"; Width = 22; Align = "C" },
        @{ Name = "Fabricante"; Prop = "Fabricante"; Width = 20; Align = "L" },
        @{ Name = "Modelo"; Prop = "Modelo"; Width = 26; Align = "L" },
        @{ Name = "Numero de Serie (Tag)"; Prop = "SerialTag"; Width = 24; Align = "BoldC" },
        @{ Name = "Sistema Operacional"; Prop = "OSName"; Width = 30; Align = "L" },
        @{ Name = "Arquitetura"; Prop = "OSArch"; Width = 14; Align = "C" },
        @{ Name = "CPU"; Prop = "CPU"; Width = 36; Align = "L" },
        @{ Name = "RAM Total"; Prop = "RAMTotal"; Width = 16; Align = "R" },
        @{ Name = "Uptime"; Prop = "Uptime"; Width = 28; Align = "L" },
        @{ Name = "Qtd. Softwares"; Prop = "QtdSoftwares"; Width = 16; Align = "Badge" },
        @{ Name = "Licenca do Sistema"; Prop = "LicencaSistemaTipo"; Width = 22; Align = "L" }
    )
    $ExcessSheetCols = @(
        @{ Name = "Hostname"; Prop = "Hostname"; Width = 20; Align = "BoldC" },
        @{ Name = "Data / Hora Coleta"; Prop = "DataHora"; Width = 22; Align = "C" },
        @{ Name = "Motivo (Nao Classificado)"; Prop = "Motivo"; Width = 40; Align = "L" }
    )
    $SheetTitles = @{
        "Inventario Geral" = @{ Title = "SYSTEM FRAME  |  INVENTARIO DE EQUIPAMENTOS E HARDWARE"; Sub = "Base de dados consolidada e atualizada automaticamente a cada execucao | Estacoes ativas" }
        "Historico de Coletas" = @{ Title = "SYSTEM FRAME  |  HISTORICO DE EXECUCOES DO INVENTARIO"; Sub = "Registro cronologico de todas as coletas realizadas nas estacoes de trabalho" }
        "Programas Instalados" = @{ Title = "SYSTEM FRAME  |  INVENTARIO DE SOFTWARES INSTALADOS"; Sub = "Relacao completa de softwares e aplicativos detectados nos equipamentos da rede" }
        $AbaExcecoesNaoClassificados = @{ Title = "SYSTEM FRAME  |  EXCETOS - EQUIPAMENTOS NAO CLASSIFICADOS"; Sub = "Hostnames sem prefixo MTZN/TC/VCT/CPC reconhecido pelo roteamento deterministico" }
    }

    $contentTypesParts = @(
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    )
    $sheetOverrideParts = @()
    for ($i = 0; $i -lt $ExpectedSheets.Count; $i++) { $sheetOverrideParts += "<Override PartName=`"/xl/worksheets/sheet$(($i+1)).xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>" }
    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + ($contentTypesParts + $sheetOverrideParts -join '') + '</Types>'

    $tempFolder = Join-Path ([System.IO.Path]::GetTempPath()) ("systemframe_xlsx_" + [System.Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tempFolder -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\_rels" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl\_rels" -Force | Out-Null
    # Criar estrutura de diretórios cross-platform
    $relsDir = Join-Path $tempFolder "_rels"
    $xlDir = Join-Path $tempFolder "xl"
    $xlRelsDir = Join-Path $xlDir "_rels"
    $worksheetsDir = Join-Path $xlDir "worksheets"
    foreach ($d in $relsDir, $xlDir, $xlRelsDir, $worksheetsDir) {
        if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    }

    [System.IO.File]::WriteAllText((Join-Path $tempFolder "[Content_Types].xml"), $contentTypes, [System.Text.Encoding]::UTF8)

    $dotRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@
    [System.IO.File]::WriteAllText((Join-Path $relsDir ".rels"), $dotRels, [System.Text.Encoding]::UTF8)

    $wbRelParts = @()
    for ($i = 0; $i -lt $ExpectedSheets.Count; $i++) { $wbRelParts += "<Relationship Id=""rId$(($i+1))"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$(($i+1)).xml""/>" }
    $wbRelParts += "<Relationship Id=""rId$(($ExpectedSheets.Count+1))"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>"
    $wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ($wbRelParts -join '') + '</Relationships>'
    [System.IO.File]::WriteAllText((Join-Path $xlRelsDir "workbook.xml.rels"), $wbRels, [System.Text.Encoding]::UTF8)

    $sheetEntriesXml = @()
    for ($i = 0; $i -lt $ExpectedSheets.Count; $i++) { $sheetEntriesXml += "<sheet name=""$([System.Net.WebUtility]::HtmlEncode($ExpectedSheets[$i]))"" sheetId=""$(($i+1))"" r:id=""rId$(($i+1))""/>" }
    $wbXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="25600" windowHeight="14400"/></bookViews><sheets>' + ($sheetEntriesXml -join "`n") + '</sheets></workbook>'
    [System.IO.File]::WriteAllText((Join-Path $xlDir "workbook.xml"), $wbXml, [System.Text.Encoding]::UTF8)

    $stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="10">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/><family val="2"/></font>
    <font><sz val="9.5"/><color rgb="FFE0E7FF"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF1D4ED8"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF059669"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FFDC2626"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF64748B"/><name val="Segoe UI"/><family val="2"/></font>
    <font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Segoe UI"/><family val="2"/></font>
    <font><sz val="9"/><color rgb="FF64748B"/><name val="Segoe UI"/><family val="2"/></font>
  </fonts>
  <fills count="10">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F2B92"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1D4ED8"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE2E8F0"/></left>
      <right style="thin"><color rgb="FFE2E8F0"/></right>
      <top style="thin"><color rgb="FFE2E8F0"/></top>
      <bottom style="thin"><color rgb="FFE2E8F0"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF1D4ED8"/></left>
      <right style="thin"><color rgb="FF1D4ED8"/></right>
      <top style="thin"><color rgb="FF1D4ED8"/></top>
      <bottom style="medium"><color rgb="FF0F2B92"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="18">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="3" borderId="2" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="6" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="7" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="8" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="9" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
'@
    [System.IO.File]::WriteAllText((Join-Path $xlDir "styles.xml"), $stylesXml, [System.Text.Encoding]::UTF8)

    $sheet1Cols = @(
        @{ Name = "Hostname"; Prop = "Hostname"; Width = 18; Align = "BoldC" },
        @{ Name = "Unidade"; Prop = "Unidade"; Width = 16; Align = "BoldC" },
        @{ Name = "Data / Hora Coleta"; Prop = "DataHora"; Width = 22; Align = "C" },
        @{ Name = "Usuario Atual"; Prop = "Usuario"; Width = 26; Align = "L" },
        @{ Name = "Fabricante"; Prop = "Fabricante"; Width = 18; Align = "L" },
        @{ Name = "Modelo"; Prop = "Modelo"; Width = 24; Align = "L" },
        @{ Name = "Numero de Serie (Tag)"; Prop = "SerialTag"; Width = 24; Align = "BoldC" },
        @{ Name = "Sistema Operacional"; Prop = "OSName"; Width = 32; Align = "L" },
        @{ Name = "Versao / Build"; Prop = "OSBuild"; Width = 20; Align = "C" },
        @{ Name = "Arquitetura"; Prop = "OSArch"; Width = 14; Align = "C" },
        @{ Name = "Secure Boot"; Prop = "SecureBoot"; Width = 26; Align = "Status" },
        @{ Name = "Versao da BIOS"; Prop = "BiosVersion"; Width = 24; Align = "C" },
        @{ Name = "Processador (CPU)"; Prop = "CPU"; Width = 38; Align = "L" },
        @{ Name = "Nucleos (Cores)"; Prop = "CPUCores"; Width = 24; Align = "C" },
        @{ Name = "Clock CPU"; Prop = "CPUClock"; Width = 14; Align = "C" },
        @{ Name = "Memoria RAM"; Prop = "RAMTotal"; Width = 16; Align = "R" },
        @{ Name = "Slots Usados"; Prop = "RAMSlots"; Width = 16; Align = "C" },
        @{ Name = "Memoria RAM (Tipo)"; Prop = "RAMSpeed"; Width = 22; Align = "C" },
        @{ Name = "Armazenamento Total"; Prop = "DiscoTotal"; Width = 20; Align = "R" },
        @{ Name = "Armazenamento Livre"; Prop = "DiscoLivre"; Width = 20; Align = "R" },
        @{ Name = "% Espaco Livre"; Prop = "DiscoPctLivre"; Width = 16; Align = "R" },
        @{ Name = "Placa de Video (GPU)"; Prop = "GPU"; Width = 36; Align = "L" },
        @{ Name = "Endereco IPv4"; Prop = "RedeIPv4"; Width = 22; Align = "C" },
        @{ Name = "Endereco MAC"; Prop = "RedeMAC"; Width = 22; Align = "C" },
        @{ Name = "Qtd. Softwares"; Prop = "QtdSoftwares"; Width = 16; Align = "Badge" },
        @{ Name = "Tempo de Atividade (Uptime)"; Prop = "Uptime"; Width = 28; Align = "L" },
        @{ Name = "Licenca do Sistema"; Prop = "LicencaSistemaTipo"; Width = 22; Align = "L" },
        @{ Name = "Licenca de Software (resumo)"; Prop = "LicencaSoftwareResumo"; Width = 44; Align = "L" }
    )
    $sheet2Cols = @(
        @{ Name = "Execucao #"; Prop = "Id"; Width = 14; Align = "BoldC" },
        @{ Name = "Data e Hora"; Prop = "DataHora"; Width = 22; Align = "C" },
        @{ Name = "Hostname"; Prop = "Hostname"; Width = 18; Align = "BoldC" },
        @{ Name = "Unidade"; Prop = "Unidade"; Width = 16; Align = "BoldC" },
        @{ Name = "Usuario"; Prop = "Usuario"; Width = 26; Align = "L" },
        @{ Name = "Sistema Operacional"; Prop = "OSName"; Width = 32; Align = "L" },
        @{ Name = "Processador"; Prop = "CPU"; Width = 38; Align = "L" },
        @{ Name = "RAM Total"; Prop = "RAMTotal"; Width = 16; Align = "R" },
        @{ Name = "Disco Livre / Total"; Prop = "DiscoResumo"; Width = 26; Align = "R" },
        @{ Name = "IPv4 Ativo"; Prop = "RedeIPv4"; Width = 20; Align = "C" },
        @{ Name = "Qtd. Softwares"; Prop = "QtdSoftwares"; Width = 16; Align = "Badge" }
    )
    $sheet3Cols = @(
        @{ Name = "Hostname"; Prop = "Hostname"; Width = 18; Align = "BoldC" },
        @{ Name = "Nome do Aplicativo"; Prop = "DisplayName"; Width = 46; Align = "BoldL" },
        @{ Name = "Versao"; Prop = "DisplayVersion"; Width = 20; Align = "Badge" },
        @{ Name = "Fabricante / Fornecedor"; Prop = "Publisher"; Width = 32; Align = "L" },
        @{ Name = "Data de Instalacao"; Prop = "InstallDate"; Width = 20; Align = "C" },
        @{ Name = "Data da Coleta"; Prop = "DataColeta"; Width = 20; Align = "C" }
    )

    for ($i = 0; $i -lt $ExpectedSheets.Count; $i++) {
        $name = $ExpectedSheets[$i]; $sheetFile = "sheet$(($i+1)).xml"; $isActive = ($name -eq "Inventario Geral")
        $cols = $ClientSheetColumns; $data = @(); $title = if ($SheetTitles[$name]) { $SheetTitles[$name] } else { @{ Title = "SYSTEM FRAME  |  ABA DE CLIENTES - $name"; Sub = "Equipamentos roteados para a unidade $name" } }
        switch ($name) {
            "Inventario Geral"            { $cols = $sheet1Cols; $data = @($Computadores) }
            "Historico de Coletas"        { $cols = $sheet2Cols; $data = @($Historico) }
            "Programas Instalados"        { $cols = $sheet3Cols; $data = @($Softwares) }
            $AbaExcecoesNaoClassificados  { $cols = $ExcessSheetCols; $data = @($ExcessRows); $title = $SheetTitles[$name] }
            default { $data = if ($SheetsData -and $SheetsData[$name]) { $SheetsData[$name] } else { @() } }
        }
        $sheetXml = Build-WorksheetXml -SheetTitle $title.Title -SheetSubtitle $title.Sub -Columns $cols -RowsData $data -IsActiveTab $isActive
        # Usar Join-Path para caminho correto cross-platform (cria diretórios se necessário)
        $worksheetsDir = Join-Path $tempFolder "xl/worksheets"
        if (-not (Test-Path $worksheetsDir)) { New-Item -ItemType Directory -Path $worksheetsDir -Force | Out-Null }
        $sheetPath = Join-Path $worksheetsDir $sheetFile
        [System.IO.File]::WriteAllText($sheetPath, $sheetXml, [System.Text.Encoding]::UTF8)
    }

    $zipNew = "$FilePath.new_$([System.IO.Path]::GetRandomFileName())"
    try {
        # Usar ZipArchive manual para funcionar no Linux (CreateFromDirectory cria arquivos vazios no PWSH 7 Linux)
        $files = [System.IO.Directory]::GetFiles($tempFolder, "*", [System.IO.SearchOption]::AllDirectories)
        $zip = [System.IO.Compression.ZipFile]::Open($zipNew, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($file in $files) {
                # No Linux, o separador é '/', garantir path relativo correto sem '/' inicial
                $relativePath = $file.Substring($tempFolder.Length).TrimStart([System.IO.Path]::DirectorySeparatorChar).Replace("\", "/")
                $entry = $zip.CreateEntry($relativePath, [System.IO.Compression.CompressionLevel]::Optimal)
                $entryStream = $entry.Open()
                try {
                    $fileStream = [System.IO.File]::OpenRead($file)
                    $fileStream.CopyTo($entryStream)
                } finally { if ($fileStream) { $fileStream.Dispose() } }
                $entryStream.Dispose()
            }
        } finally { $zip.Dispose() }
    } catch { Write-Host "[ERRO] Falha ao compilar o pacote .xlsx: $($_.Exception.Message.Split([char]10)[0])" -ForegroundColor Red; Add-AuditStep $Audit "ExcelSalvamento" "Erro" "Falha ao compilar .xlsx"; return $false }

    $attempts = 0; $saved = $false
    try {
        while ($attempts -lt 5) {
            $attempts++
            try {
                if (Test-Path -LiteralPath $FilePath) {
                    if (-not (Test-FileShareAvailable $FilePath)) { throw [System.IO.IOException]::new("Arquivo bloqueado") }
                    $backup = "$FilePath.antigo_$([System.IO.Path]::GetRandomFileName())"
                    Rename-Item -LiteralPath $FilePath -NewName $backup -ErrorAction Stop
                    Rename-Item -LiteralPath $zipNew -NewName $FilePath -ErrorAction Stop
                    Remove-Item -LiteralPath $backup -Force -ErrorAction SilentlyContinue
                } else { Rename-Item -LiteralPath $zipNew -NewName $FilePath -ErrorAction Stop }
                $saved = $true; break
            } catch {
                if ($attempts -ge 5) {
                    $fallback = Join-Path (Split-Path -Path $FilePath -Parent) ("Inventario_SystemFrame_Bloqueado_$HostName" + "_" + (Get-Date -Format "ddMMyyyy_HHmmss") + ".zip")
                    try { Copy-Item -LiteralPath $zipNew -Destination $fallback -Force -ErrorAction Stop; Write-Host "[AVISO] Arquivo principal bloqueado. Cópia salva em: $(Split-Path $fallback -Leaf)" -ForegroundColor Yellow; Add-AuditWarning $Audit "Arquivo principal bloqueado. Cópia salva em: $(Split-Path $fallback -Leaf)" }
                    catch { Write-Host "[ERRO] Não foi possível gravar a planilha: $($_.Exception.Message.Split([char]10)[0])" -ForegroundColor Red; Add-AuditError $Audit "Falha ao gravar Inventario_SystemFrame.xlsx: $($_.Exception.Message)" }
                } else { Start-Sleep -Seconds 3 }
            }
        }
    } finally { if (Test-Path -LiteralPath $zipNew) { Remove-Item -LiteralPath $zipNew -Force -ErrorAction SilentlyContinue }; Remove-Item -Recurse -Force $tempFolder -ErrorAction SilentlyContinue }

    if ($saved) { Write-Host "[OK] Planilha consolidada atualizada com sucesso!" -ForegroundColor Green; Write-Host "Arquivo salvo em: $(Split-Path $FilePath -Leaf)" -ForegroundColor Cyan; Add-AuditStep $Audit "ExcelSalvamento" "OK" "Abas gravadas: $($ExpectedSheets.Count)" }
    else { Add-AuditStep $Audit "ExcelSalvamento" "Fallback" "Arquivo principal bloqueado" }
    return $saved
}

# -------------------------------------------------------------
# 7. ATUALIZAÇÃO DA BASE JSON E EXCEL (Lógica original adaptada)
# -------------------------------------------------------------

$Database = $null
if (Test-Path $DataStoreFile) {
    try { $jsonRaw = Get-Content -Path $DataStoreFile -Raw -Encoding UTF8; $Database = $jsonRaw | ConvertFrom-Json } catch { $Database = $null }
}
if (-not $Database) { $Database = [PSCustomObject]@{ Computadores = @(); Historico = @(); Softwares = @() } }

# Objeto do equipamento atual (padronizado para Excel/JSON)
$CurrentCompObj = [PSCustomObject]@{
    Hostname            = $HostName
    Unidade             = $Unidade
    MachineKey          = $MachineKey
    UUID                = $UUID
    DataHora            = $DataHora
    Usuario             = $CurrentUser
    Fabricante          = $Fabricante
    Modelo              = $Modelo
    SerialTag           = $SerialTag
    OSName              = $OSName
    OSBuild             = $OSBuild
    OSArch              = $OSArch
    SecureBoot          = $SecureBootText
    BiosVersion         = $BiosCompleto
    CPU                 = $CPUName
    CPUCores            = $CPUCoresClean
    CPUClock            = $CPUClock
    RAMTotal            = if ($TotalRAMGB -gt 0) { "$TotalRAMGB GB" } else { "0 GB" }
    RAMSlots            = if ($RAMSlotsUsed -gt 0) { "$RAMSlotsUsed slot(s)" } else { "-" }
    RAMSpeed            = if ($RAMTypeStr -and $RAMTypeStr -ne "-") { $RAMTypeStr } else { "-" }
    DiscoTotal          = if ($TotalDiskGB -gt 0) { "$TotalDiskGB GB" } else { "0 GB" }
    DiscoLivre          = if ($TotalFreeGB -gt 0) { "$TotalFreeGB GB" } else { "0 GB" }
    DiscoPctLivre       = if ($TotalFreePct -and $TotalFreePct -ne "-") { $TotalFreePct } else { "-" }
    GPU                 = if ($GPUCleanText -and $GPUCleanText -ne "-") { $GPUCleanText } else { "-" }
    RedeIPv4            = if ($NetIPv4Clean -and $NetIPv4Clean -ne "-") { $NetIPv4Clean } else { "-" }
    RedeMAC             = if ($NetMACClean -and $NetMACClean -ne "-") { $NetMACClean } else { "-" }
    QtdSoftwares        = if ($AppCount -gt 0) { $AppCount } else { 0 }
    Uptime              = if ($UptimeStr -and $UptimeStr -ne "-") { $UptimeStr } else { "-" }
    LicencaSistemaTipo      = $LicencaSistemaTipo
    LicencaSistemaDescricao = $LicencaSistemaDescricao
    LicencaSoftwareList     = @($LicencaSoftwareList)
    LicencaSoftwareResumo   = $LicencaSoftwareResumo
    Plataforma              = $OSPlatform
}

# Atualiza Unidade em registros existentes
foreach ($c in $Database.Computadores) {
    if ([string]::IsNullOrWhiteSpace((Get-PropValue $c "Unidade")) -or ((Get-PropValue $c "Unidade") -eq "-")) {
        $route = Get-RouteByHostname (Get-PropValue $c "Hostname")
        $c.Unidade = if ($route) { $route.Tab } else { $AbaExcecoesNaoClassificados }
    }
}
foreach ($h in $Database.Historico) {
    if ([string]::IsNullOrWhiteSpace((Get-PropValue $h "Unidade")) -or ((Get-PropValue $h "Unidade") -eq "-")) {
        $route = Get-RouteByHostname (Get-PropValue $h "Hostname")
        $h.Unidade = if ($route) { $route.Tab } else { $AbaExcecoesNaoClassificados }
    }
}

# Auditoria
$Audit = [ordered]@{
    DataHora  = $DataHora
    Hostname  = $HostName
    Unidade   = $Unidade
    Acao      = "Nao Inicializado"
    Acoes     = @()
    AbasExcel = @()
    Avisos    = @()
    Erros     = @()
}
Add-AuditStep $Audit "Coleta" "OK" "Dados coletados via abstração cross-platform ($OSPlatform)"

# UPSERT Computadores
$seenCompIdentity = @{}; $dedupedComps = @()
foreach ($c in @($Database.Computadores)) {
    $identityKey = Get-MachineKey -Hostname (Get-PropValue $c "Hostname") -SerialNumber (Get-PropValue $c "SerialTag") -UUID (Get-PropValue $c "UUID")
    if ($identityKey -and $seenCompIdentity.ContainsKey($identityKey)) { continue }
    if ($identityKey) { $seenCompIdentity[$identityKey] = $true }
    $dedupedComps += $c
}
$Database.Computadores = $dedupedComps

foreach ($c in $Database.Computadores) {
    $errs = Test-MandatoryFields -Comp $c
    if ($errs.Count -gt 0) { Add-AuditWarning $Audit "Registro com dados críticos ausentes: $((Get-PropValue $c "Hostname")) -> $($errs -join '; ')" }
}

$existingCompIndex = -1
for ($idx = 0; $idx -lt $Database.Computadores.Count; $idx++) {
    $recKey = Get-MachineKey -Hostname (Get-PropValue $Database.Computadores[$idx] "Hostname") -SerialNumber (Get-PropValue $Database.Computadores[$idx] "SerialTag") -UUID (Get-PropValue $Database.Computadores[$idx] "UUID")
    if ($MachineKey -and $recKey -and $recKey -eq $MachineKey) { $existingCompIndex = $idx; break }
}
$AcaoJson = if ($existingCompIndex -ge 0) { "Atualizacao" } else { "Insercao" }
$Audit["Acao"] = $AcaoJson
Add-AuditStep $Audit "JsonUpsert" $AcaoJson "Chave: $($MachineKey)"

$ValidacaoErros = Test-MandatoryFields -Comp $CurrentCompObj
if ($ValidacaoErros.Count -gt 0) {
    foreach ($e in $ValidacaoErros) { Add-AuditError $Audit $e }
    Add-AuditStep $Audit "ValidacaoJson" "Bloqueado" "Campos obrigatorios ausentes: $($ValidacaoErros -join ' | ')"
    Write-Host ""; Write-Host "[ERRO] Campos obrigatorios ausentes - Inventario_Dados.json nao sera gravado:" -ForegroundColor Red
    foreach ($e in $ValidacaoErros) { Write-Host "  - $e" -ForegroundColor Red }
    Write-Host "  Hostname: $HostName" -ForegroundColor Yellow
    Save-AuditLog -AuditFilePath (Join-Path $ScriptDir $AuditFileName) -Execution $Audit
    exit 1
}
Add-AuditStep $Audit "ValidacaoJson" "OK" "Campos obrigatorios presentes"

if ($existingCompIndex -ge 0) { $Database.Computadores[$existingCompIndex] = $CurrentCompObj }
else { $Database.Computadores = @($Database.Computadores) + $CurrentCompObj }

# Histórico
$nextId = $Database.Historico.Count + 1
$histEntry = [PSCustomObject]@{
    Id           = $nextId
    DataHora     = $DataHora
    Hostname     = $HostName
    Unidade      = $Unidade
    Usuario      = $CurrentUser
    OSName       = $OSName
    CPU          = $CPUName
    RAMTotal     = "$TotalRAMGB GB"
    DiscoResumo  = "$TotalFreeGB GB / $TotalDiskGB GB ($TotalFreePct livre)"
    RedeIPv4     = $NetIPv4Clean
    QtdSoftwares = $AppCount
}
$Database.Historico = @($Database.Historico) + $histEntry

# Softwares (remove antigos desta máquina, adiciona novos)
$currentKeys = @($MachineKeyCandidates)
$otherSoftwares = @($Database.Softwares | Where-Object {
    $isThisMachine = $false
    foreach ($k in (Get-MachineKeyCandidates $_)) { if ($currentKeys -contains $k) { $isThisMachine = $true; break } }
    -not $isThisMachine
})
$Database.Softwares = $otherSoftwares + ($SoftwareCleanRecords | Sort-Object DisplayName)

# Roteamento para abas Excel
$RoutedOrder = @($PrefixMap | ForEach-Object { $_.Tab })
$SheetsData = @{}; $AuditDuplicatas = @()
foreach ($tab in $RoutedOrder) {
    $rows = @($Database.Computadores | Where-Object { $r = Get-RouteByHostname (Get-PropValue $_ "Hostname"); $r -and $r.Tab -eq $tab })
    $seen = @{}; $deduped = @()
    foreach ($c in $rows) {
        $hn = Normalize-Hostname (Get-PropValue $c "Hostname")
        if (-not [string]::IsNullOrEmpty($hn)) {
            if ($seen.ContainsKey($hn)) { $AuditDuplicatas += @{ Tab = $tab; Hostname = $hn; MachineKey = (Get-PropValue $c "MachineKey") }; continue }
            $seen[$hn] = $true
        }
        $deduped += $c
    }
    $SheetsData[$tab] = $deduped
    Add-AuditStep $Audit "ExcelLinhas_$tab" "OK" "Linhas: $($deduped.Count); duplicatas removidas: $($rows.Count - $deduped.Count)"
}
$ExcessRows = @()
foreach ($c in $Database.Computadores) {
    $route = Get-RouteByHostname (Get-PropValue $c "Hostname")
    if (-not $route) {
        $hn = Get-PropValue $c "Hostname"
        $row = [PSCustomObject]@{ Hostname = $hn; DataHora = Get-PropValue $c "DataHora"; MachineKey = Get-PropValue $c "MachineKey"; Motivo = "Hostname sem prefixo MTZN/TC/VCT/CPC reconhecido pelo roteamento deterministico" }
        $ExcessRows += $row
        Add-AuditWarning $Audit "Hostname sem prefixo reconhecido: '$hn' (aba '$AbaExcecoesNaoClassificados')"
    }
}
$ExpectedSheets = @("Inventario Geral", "Historico de Coletas", "Programas Instalados") + $RoutedOrder + @($AbaExcecoesNaoClassificados)

# Salva JSON
$jsonOut = $Database | ConvertTo-Json -Depth 6
$jsonSaved = Save-JsonAtomic -FilePath $DataStoreFile -Json $jsonOut
Add-AuditStep $Audit "JsonSave" $(if ($jsonSaved) { "OK" } else { "Erro" }) "Inventario_Dados.json ($DataStoreFile)"

# Salva Excel
$ExcelSaved = Save-SystemFrameExcel -FilePath $ExcelFile -Computadores $Database.Computadores -Historico $Database.Historico -Softwares $Database.Softwares -ExpectedSheets $ExpectedSheets -SheetsData $SheetsData -ExcessRows $ExcessRows -Audit $Audit
Add-AuditStep $Audit "Auditoria" "OK" "Abas gravadas: $($ExpectedSheets -join ', ')"

# Salva modelo_ativos_thecontroller.xlsx
$TheControllerFile = Join-Path $ScriptDir "modelo_ativos_thecontroller.xlsx"
$TCSaved = Save-TheControllerAssetsExcel -FilePath $TheControllerFile -Computadores $Database.Computadores -Audit $Audit
Add-AuditStep $Audit "TheControllerAssets" $(if ($TCSaved) { "OK" } else { "Erro" }) "modelo_ativos_thecontroller.xlsx"
$Audit["AbasExcel"] = $ExpectedSheets; $Audit["Acao"] = $AcaoJson
$FoundSheets = Get-ExcelSheetNames -FilePath $ExcelFile
$Missing = $ExpectedSheets | Where-Object { $FoundSheets -notcontains $_ }
if ($Missing) { Add-AuditWarning $Audit "Abas ausentes no workbook: $($Missing -join ', ')" }

# Salva Auditoria
Save-AuditLog -AuditFilePath (Join-Path $ScriptDir $AuditFileName) -Execution $Audit

Write-Host "`n=======================================================" -ForegroundColor Cyan
Write-Host "       INVENTARIO SYSTEM FRAME CONCLUIDO COM SUCESSO!   " -ForegroundColor Green
Write-Host "=======================================================" -ForegroundColor Cyan
Write-Host "  [HTML]     $OutputFile" -ForegroundColor Yellow
Write-Host "  [PLANILHA] $ExcelFile" -ForegroundColor Yellow
Write-Host "  [AUDITORIA] $(Join-Path $ScriptDir $AuditFileName)" -ForegroundColor Yellow
Write-Host "  [LICENCA]   $($LicencaSistemaTipo) ($($LicencaSistemaDescricao))" -ForegroundColor Yellow
Write-Host "  [PLATAFORMA] $OSPlatform" -ForegroundColor Yellow
Write-Host "=======================================================`n" -ForegroundColor Cyan