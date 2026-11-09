<#
.SYNOPSIS
    Inventário de Hardware, BIOS, Softwares e Planilha Excel Automatizada com identidade visual System Frame.
#>

$ErrorActionPreference = "SilentlyContinue"
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Write-Host "Coletando informacoes do sistema... Aguarde..." -ForegroundColor Cyan

# -------------------------------------------------------------
# 1. COLETA DE DADOS DO SISTEMA
# -------------------------------------------------------------
$HostName    = $env:COMPUTERNAME
$CurrentUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

# Data no formato brasileiro (dd/MM/aaaa HH:mm:ss)
$DataHora    = (Get-Date).ToString("dd/MM/yyyy HH:mm:ss")

# Sistema Operacional
$OS = Get-CimInstance -ClassName Win32_OperatingSystem
$OSName  = if ($OS.Caption) { $OS.Caption } else { "Microsoft Windows" }
$OSBuild = if ($OS.Version) { "$($OS.Version) ($($OS.BuildNumber))" } else { "-" }
$OSArch  = if ($OS.OSArchitecture) { $OS.OSArchitecture } else { "-" }
$UptimeStr = "-"
if ($OS.LastBootUpTime) {
    $Uptime  = (Get-Date) - $OS.LastBootUpTime
    $UptimeStr = "{0} dias, {1} horas, {2} minutos" -f $Uptime.Days, $Uptime.Hours, $Uptime.Minutes
}

# Placa-mãe e BIOS
$CS = Get-CimInstance -ClassName Win32_ComputerSystem
$Fabricante = if ($CS.Manufacturer) { $CS.Manufacturer } else { "-" }
$Modelo     = if ($CS.Model) { $CS.Model } else { "-" }

$BIOS = Get-CimInstance -ClassName Win32_BIOS
$SerialTag    = if ($BIOS.SerialNumber) { $BIOS.SerialNumber } else { "-" }
$BiosVersion  = if ($BIOS.SMBIOSBIOSVersion) { $BIOS.SMBIOSBIOSVersion } else { "-" }
$BiosDate     = if ($BIOS.ReleaseDate) { ([datetime]$BIOS.ReleaseDate).ToString("dd/MM/yyyy") } else { "N/A" }
$BiosCompleto = if ($BiosDate -ne "N/A") { "$BiosVersion ($BiosDate)" } else { $BiosVersion }

# Status Secure Boot
$SecureBootText   = "Indisponivel (Legacy BIOS)"
$SecureBootStatus = "Indispon&iacute;vel (Legacy BIOS / N&atilde;o Suportado)"
try {
    if (Confirm-SecureBootUEFI) {
        $SecureBootText   = "Ativado (UEFI)"
        $SecureBootStatus = "<span style='color:#10b981; font-weight:bold;'>Ativado (UEFI)</span>"
    } else {
        $SecureBootText   = "Desativado"
        $SecureBootStatus = "<span style='color:#ef4444; font-weight:bold;'>Desativado</span>"
    }
} catch {
    $SecureBootText   = "Indisponivel (Legacy BIOS)"
    $SecureBootStatus = "Indispon&iacute;vel (Legacy BIOS)"
}

# Processador (CPU)
$CPU = Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1
$CPUName       = if ($CPU.Name) { $CPU.Name } else { "-" }
$CPUCoresClean = if ($CPU.NumberOfCores) { "$($CPU.NumberOfCores) Fisicos / $($CPU.NumberOfLogicalProcessors) Logicos" } else { "-" }
$CPUCoresHTML  = if ($CPU.NumberOfCores) { "$($CPU.NumberOfCores) F&iacute;sicos / $($CPU.NumberOfLogicalProcessors) L&oacute;gicos" } else { "-" }
$CPUClock      = if ($CPU.MaxClockSpeed) { [math]::Round($CPU.MaxClockSpeed / 1000, 2).ToString() + " GHz" } else { "-" }

# Memória RAM
$RAMModules = Get-CimInstance -ClassName Win32_PhysicalMemory
$TotalRAMBytes = ($RAMModules | Measure-Object -Property Capacity -Sum).Sum
$TotalRAMGB = if ($TotalRAMBytes) { [math]::Round($TotalRAMBytes / 1GB, 2) } else { 0 }
$RAMSlotsUsed = ($RAMModules | Measure-Object).Count

$ramFirst      = $RAMModules | Select-Object -First 1
$rawSmbiosType = if ($ramFirst -and $ramFirst.SMBIOSMemoryType) { [int]$ramFirst.SMBIOSMemoryType } else { 0 }
$rawMemType    = if ($ramFirst -and $ramFirst.MemoryType) { [int]$ramFirst.MemoryType } else { 0 }
$RAMSpeed      = if ($ramFirst -and $ramFirst.ConfiguredClockSpeed) { [int]$ramFirst.ConfiguredClockSpeed } elseif ($ramFirst -and $ramFirst.Speed) { [int]$ramFirst.Speed } else { 0 }
$RAMSpeedStr   = if ($RAMSpeed -gt 0) { "$RAMSpeed MHz" } else { "-" }

# Identificação do Tipo de Memória RAM (DDR, DDR2, DDR3, DDR4, DDR5, LPDDR4, etc.)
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

if (-not $RAMType) {
    switch ($rawMemType) {
        18 { $RAMType = "DDR" }
        19 { $RAMType = "DDR2" }
        20 { $RAMType = "DDR2" }
        21 { $RAMType = "DDR2 FB-DIMM" }
        22 { $RAMType = "DDR3" }
        24 { $RAMType = "DDR3" }
        26 { $RAMType = "DDR4" }
    }
}

# Heurística de fallback baseada na frequência (MHz) caso o SMBIOS não retorne o código
if (-not $RAMType -and $RAMSpeed -gt 0) {
    if ($RAMSpeed -ge 4000) {
        $RAMType = "DDR5"
    } elseif ($RAMSpeed -ge 2133) {
        $RAMType = "DDR4"
    } elseif ($RAMSpeed -ge 800) {
        $RAMType = "DDR3"
    } elseif ($RAMSpeed -ge 400) {
        $RAMType = "DDR2"
    }
}

# Texto completo incluindo Tipo e Frequência (Ex: DDR4 - 3200 MHz)
$RAMTypeStr = if ($RAMType -and $RAMSpeed -gt 0) {
    "$RAMType - $RAMSpeed MHz"
} elseif ($RAMType) {
    $RAMType
} elseif ($RAMSpeed -gt 0) {
    "$RAMSpeed MHz"
} else {
    "-"
}

# Armazenamento (Discos Lógicos)
$Disks = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType=3"
$TotalDiskSpace = ($Disks | Measure-Object -Property Size -Sum).Sum
$TotalFreeSpace = ($Disks | Measure-Object -Property FreeSpace -Sum).Sum
$TotalDiskGB = if ($TotalDiskSpace) { [math]::Round($TotalDiskSpace / 1GB, 2) } else { 0 }
$TotalFreeGB = if ($TotalFreeSpace) { [math]::Round($TotalFreeSpace / 1GB, 2) } else { 0 }
$TotalFreePct = if ($TotalDiskSpace -gt 0) { [math]::Round(($TotalFreeSpace / $TotalDiskSpace) * 100, 1).ToString() + "%" } else { "-" }

# GPU (Placas de Vídeo)
$GPUs = Get-CimInstance -ClassName Win32_VideoController
$GPUListHTML = ""
$GPUCleanList = @()
foreach ($gpu in $GPUs) {
    $vram = if ($gpu.AdapterRAM) { [math]::Round($gpu.AdapterRAM / 1GB, 2).ToString() + " GB" } else { "Compartilhada" }
    $resText = if ($gpu.VideoModeDescription) { " • Resolução: $($gpu.VideoModeDescription)" } else { "" }
    $GPUCleanList += "$($gpu.Name) ($vram$resText)"
    $GPUListHTML += @"
    <div style='margin-bottom: 8px;'>
        <strong>$($gpu.Name)</strong> &bull; VRAM: $vram &bull; Resolu&ccedil;&atilde;o: $($gpu.VideoModeDescription)
    </div>
"@
}
$GPUCleanText = if ($GPUCleanList.Count -gt 0) { $GPUCleanList -join " | " } else { "-" }

# Rede (Adaptadores Ativos)
$NetAdapters = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter "IPEnabled=True"
$NetListHTML = ""
$NetIPv4List = @()
$NetMACList = @()
foreach ($net in $NetAdapters) {
    $ips = ($net.IPAddress | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' }) -join ", "
    if ($ips) { $NetIPv4List += $ips }
    if ($net.MACAddress) { $NetMACList += $net.MACAddress }
    $NetListHTML += @"
    <div style='margin-bottom: 8px;'>
        <strong>$($net.Description)</strong><br>
        <span style='color:#64748b; font-size:13px;'>IPv4: <b>$ips</b> | MAC: $($net.MACAddress) | Gateway: $($net.DefaultIPGateway -join ', ')</span>
    </div>
"@
}
$NetIPv4Clean = if ($NetIPv4List.Count -gt 0) { $NetIPv4List -join ", " } else { "-" }
$NetMACClean  = if ($NetMACList.Count -gt 0) { $NetMACList -join ", " } else { "-" }

# -------------------------------------------------------------
# 2. FILTRAGEM DE SOFTWARES (PROGRAMAS E RECURSOS)
# -------------------------------------------------------------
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

$AppCount = ($InstalledApps | Measure-Object).Count

$SoftwareRowsHTML = ""
$SoftwareCleanRecords = @()

foreach ($app in $InstalledApps) {
    $name    = [System.Net.WebUtility]::HtmlEncode($app.DisplayName)
    $version = if ($app.DisplayVersion) { [System.Net.WebUtility]::HtmlEncode($app.DisplayVersion) } else { "-" }
    $pub     = if ($app.Publisher) { [System.Net.WebUtility]::HtmlEncode($app.Publisher) } else { "-" }
    
    # Formatação de data em dd/mm/aaaa
    $date = "-"
    $dateClean = "-"
    if ($app.InstallDate) {
        $raw = $app.InstallDate.ToString().Trim()
        if ($raw -match '^(\d{4})(\d{2})(\d{2})$') {
            $date = "$($matches[3])/$($matches[2])/$($matches[1])"
            $dateClean = $date
        } else {
            $date = [System.Net.WebUtility]::HtmlEncode($raw)
            $dateClean = $raw
        }
    }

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
        DisplayName    = $app.DisplayName
        DisplayVersion = if ($app.DisplayVersion) { $app.DisplayVersion } else { "-" }
        Publisher      = if ($app.Publisher) { $app.Publisher } else { "-" }
        InstallDate    = $dateClean
        DataColeta     = $DataHora
    }
}

# -------------------------------------------------------------
# 3. MONTAGEM DO HTML COM DEGRADÊ E LOGO TRANSPARENTE
# -------------------------------------------------------------
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$DataStoreFile = Join-Path $ScriptDir "Inventario_Dados.json"
$ExcelFile     = Join-Path $ScriptDir "Inventario_SystemFrame.xlsx"

$Database = $null
if (Test-Path $DataStoreFile) {
    try {
        $jsonRaw = Get-Content -Path $DataStoreFile -Raw -Encoding UTF8
        $Database = $jsonRaw | ConvertFrom-Json
    } catch {
        $Database = $null
    }
}

if (-not $Database) {
    $Database = [PSCustomObject]@{
        Computadores = @()
        Historico    = @()
        Softwares    = @()
    }
}

# Preservação de dados caso o WMI/CIM não tenha retornado no momento da execução
$existingComp = $Database.Computadores | Where-Object { $_.Hostname -eq $HostName } | Select-Object -First 1
if ($existingComp) {
    if ((-not $Fabricante -or $Fabricante -eq "-") -and $existingComp.Fabricante) { $Fabricante = $existingComp.Fabricante }
    if ((-not $Modelo -or $Modelo -eq "-") -and $existingComp.Modelo) { $Modelo = $existingComp.Modelo }
    if ((-not $SerialTag -or $SerialTag -eq "-") -and $existingComp.SerialTag) { $SerialTag = $existingComp.SerialTag }
    if ((-not $OSName -or $OSName -eq "Microsoft Windows") -and $existingComp.OSName) { $OSName = $existingComp.OSName }
    if ((-not $OSBuild -or $OSBuild -eq "-") -and $existingComp.OSBuild) { $OSBuild = $existingComp.OSBuild }
    if ((-not $OSArch -or $OSArch -eq "-") -and $existingComp.OSArch) { $OSArch = $existingComp.OSArch }
    if ((-not $CPUName -or $CPUName -eq "-") -and $existingComp.CPU) { $CPUName = $existingComp.CPU }
    if ((-not $CPUCoresClean -or $CPUCoresClean -eq "-") -and $existingComp.CPUCores) { 
        $CPUCoresClean = $existingComp.CPUCores
        $CPUCoresHTML  = $existingComp.CPUCores -replace "Fisicos", "F&iacute;sicos" -replace "Logicos", "L&oacute;gicos"
    }
    if ((-not $CPUClock -or $CPUClock -eq "-") -and $existingComp.CPUClock) { $CPUClock = $existingComp.CPUClock }
    if (($TotalRAMGB -eq 0 -or -not $TotalRAMGB) -and $existingComp.RAMTotal) { 
        $TotalRAMGB = [regex]::Match($existingComp.RAMTotal, '[\d\.,]+').Value 
    }
    if (($RAMSlotsUsed -eq 0 -or -not $RAMSlotsUsed) -and $existingComp.RAMSlots) {
        $RAMSlotsUsed = [regex]::Match($existingComp.RAMSlots, '\d+').Value
    }
    if ((-not $RAMTypeStr -or $RAMTypeStr -eq "-") -and $existingComp.RAMSpeed) {
        $RAMTypeStr = $existingComp.RAMSpeed
    }
    if (($TotalDiskGB -eq 0 -or -not $TotalDiskGB) -and $existingComp.DiscoTotal) {
        $TotalDiskGB = [regex]::Match($existingComp.DiscoTotal, '[\d\.,]+').Value
    }
    if (($TotalFreeGB -eq 0 -or -not $TotalFreeGB) -and $existingComp.DiscoLivre) {
        $TotalFreeGB = [regex]::Match($existingComp.DiscoLivre, '[\d\.,]+').Value
    }
    if ((-not $TotalFreePct -or $TotalFreePct -eq "-") -and $existingComp.DiscoPctLivre) {
        $TotalFreePct = $existingComp.DiscoPctLivre
    }
    if ((-not $GPUCleanText -or $GPUCleanText -eq "-") -and $existingComp.GPU) {
        $GPUCleanText = $existingComp.GPU
        $GPUListHTML  = "<div style='margin-bottom: 8px;'><strong>$($existingComp.GPU)</strong></div>"
    }
    if ((-not $NetIPv4Clean -or $NetIPv4Clean -eq "-") -and $existingComp.RedeIPv4) {
        $NetIPv4Clean = $existingComp.RedeIPv4
        $NetMACClean  = $existingComp.RedeMAC
        $NetListHTML  = "<div style='margin-bottom: 8px;'>IPv4: <b>$($existingComp.RedeIPv4)</b> | MAC: $($existingComp.RedeMAC)</div>"
    }
    if ((-not $UptimeStr -or $UptimeStr -eq "-") -and $existingComp.Uptime) {
        $UptimeStr = $existingComp.Uptime
    }
    if ((-not $BiosCompleto -or $BiosCompleto -eq "-") -and $existingComp.BiosVersion) {
        $BiosCompleto = $existingComp.BiosVersion
    }
}

$TargetSubfolder = ""
$Unidade = "-"

if ($HostName -like "MTZ*") {
    $TargetSubfolder = "Granado"
    $Unidade = "Granado"
} elseif ($HostName -like "VCT*") {
    $TargetSubfolder = "Ventura"
    $Unidade = "Ventura"
} elseif ($HostName -like "CBRECPC*") {
    $TargetSubfolder = "Passeio"
    $Unidade = "Passeio"
} elseif ($HostName -like "TC-*") {
    $TargetSubfolder = "The Controller"
    $Unidade = "The Controller"
}

$ExcelRelativePath = if ($TargetSubfolder) { "..\Inventario_SystemFrame.xlsx" } else { "Inventario_SystemFrame.xlsx" }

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
        
        /* Banner Superior com degradê suave e moderno */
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

        /* Botão para abrir planilha consolidada */
        .btn-excel {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            background: rgba(255, 255, 255, 0.2);
            border: 1px solid rgba(255, 255, 255, 0.4);
            color: #ffffff;
            text-decoration: none;
            padding: 7px 14px;
            border-radius: 8px;
            font-size: 13px;
            font-weight: 600;
            transition: all 0.2s ease;
        }
        .btn-excel:hover {
            background: rgba(255, 255, 255, 0.32);
            border-color: #ffffff;
            transform: translateY(-1px);
        }

        /* Logomarca System Frame integrada */
        .header-logo {
            display: flex;
            align-items: center;
        }

        .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 16px; margin-bottom: 24px; }
        .kpi-card {
            background: var(--card-bg);
            padding: 20px;
            border-radius: 14px;
            border-left: 5px solid transparent;
            box-shadow: 0 1px 3px rgba(0,0,0,0.05);
        }
        .kpi-card.blue { border-left-color: #3b82f6; }
        .kpi-card.green { border-left-color: #10b981; }
        .kpi-card.orange { border-left-color: #f59e0b; }
        .kpi-card.purple { border-left-color: #8b5cf6; }
        .kpi-title { font-size: 12px; font-weight: 700; text-transform: uppercase; color: var(--text-muted); margin-bottom: 8px; }
        .kpi-value { font-size: 20px; font-weight: 700; color: var(--text-main); }

        .section-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 24px; margin-bottom: 24px; }
        @media(max-width: 800px) { .section-grid { grid-template-columns: 1fr; } }
        
        .card {
            background: var(--card-bg);
            border-radius: 14px;
            padding: 24px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.05);
            margin-bottom: 24px;
        }
        .card-title {
            font-size: 16px;
            font-weight: 700;
            padding-bottom: 14px;
            margin-bottom: 16px;
            border-bottom: 1px solid var(--border-color);
            color: var(--text-main);
        }

        .data-row {
            display: flex;
            justify-content: space-between;
            padding: 10px 0;
            border-bottom: 1px dashed #f1f5f9;
            font-size: 14px;
        }
        .data-row:last-child { border-bottom: none; }
        .data-label { color: var(--text-muted); font-weight: 500; }
        .data-value { font-weight: 600; text-align: right; color: var(--text-main); }

        .search-box {
            width: 100%;
            padding: 12px 16px;
            border: 1px solid var(--border-color);
            border-radius: 8px;
            margin-bottom: 16px;
            font-size: 14px;
            outline: none;
        }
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
        <!-- Banner Superior com Degradê e Logo System Frame -->
        <div class="header-banner">
            <div>
                <h1>Hostname: $HostName</h1>
                <p>Gerado em: $DataHora | Usu&aacute;rio Atual: $CurrentUser | Unidade: <b>$Unidade</b></p>
                <div>
                    <a href="$ExcelRelativePath" class="btn-excel" download>
                        <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="16" y2="17"/><polyline points="10 9 9 9 8 9"/></svg>
                        Abrir Planilha Consolidada (Excel)
                    </a>
                </div>
            </div>
            <div class="header-logo">
                <svg width="170" height="30" viewBox="0 0 170 30" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <!-- Barras da Logomarca System Frame -->
                    <rect x="0" y="6" width="5" height="18" rx="1.5" fill="#FFFFFF"/>
                    <rect x="8" y="6" width="8" height="18" rx="1.5" fill="#FFFFFF"/>
                    <rect x="19" y="6" width="3" height="18" rx="1" fill="#FFFFFF" opacity="0.6"/>
                    <!-- Tipografia System Frame -->
                    <text x="28" y="21" fill="#FFFFFF" font-family="'Segoe UI', Roboto, sans-serif" font-size="18" font-weight="600" letter-spacing="-0.3px">System Frame</text>
                </svg>
            </div>
        </div>

        <!-- KPIs Rápidos -->
        <div class="kpi-grid">
            <div class="kpi-card blue">
                <div class="kpi-title">MEM&Oacute;RIA RAM</div>
                <div class="kpi-value">$TotalRAMGB GB ($RAMSlotsUsed slot usado)</div>
            </div>
            <div class="kpi-card green">
                <div class="kpi-title">ARMAZENAMENTO LIVRE</div>
                <div class="kpi-value">$TotalFreeGB GB / $TotalDiskGB GB</div>
            </div>
            <div class="kpi-card orange">
                <div class="kpi-title">PROCESSADOR (CPU)</div>
                <div class="kpi-value" style="font-size:16px;" title="$CPUName">$CPUName</div>
            </div>
            <div class="kpi-card purple">
                <div class="kpi-title">PROGRAMAS INSTALADOS</div>
                <div class="kpi-value">$AppCount aplicativos</div>
            </div>
        </div>

        <!-- Identificação do SO e BIOS -->
        <div class="section-grid">
            <div class="card" style="margin-bottom:0;">
                <div class="card-title">Identifica&ccedil;&atilde;o do Sistema Operacional</div>
                <div class="data-row">
                    <span class="data-label">Nome do Host:</span>
                    <span class="data-value">$HostName</span>
                </div>
                <div class="data-row">
                    <span class="data-label">Sistema Operacional:</span>
                    <span class="data-value">$OSName</span>
                </div>
                <div class="data-row">
                    <span class="data-label">Vers&atilde;o / Build:</span>
                    <span class="data-value">$OSBuild</span>
                </div>
                <div class="data-row">
                    <span class="data-label">Arquitetura:</span>
                    <span class="data-value">$OSArch</span>
                </div>
                <div class="data-row">
                    <span class="data-label">Tempo de Atividade (Uptime):</span>
                    <span class="data-value">$UptimeStr</span>
                </div>
            </div>

            <div class="card" style="margin-bottom:0;">
                <div class="card-title">Placa-M&atilde;e e BIOS</div>
                <div class="data-row">
                    <span class="data-label">Fabricante:</span>
                    <span class="data-value">$Fabricante</span>
                </div>
                <div class="data-row">
                    <span class="data-label">Modelo:</span>
                    <span class="data-value">$Modelo</span>
                </div>
                <div class="data-row">
                    <span class="data-label">N&uacute;mero de S&eacute;rie (Tag):</span>
                    <span class="data-value">$SerialTag</span>
                </div>
                <div class="data-row">
                    <span class="data-label">Vers&atilde;o da BIOS:</span>
                    <span class="data-value">$BiosCompleto</span>
                </div>
                <div class="data-row">
                    <span class="data-label">Secure Boot:</span>
                    <span class="data-value">$SecureBootStatus</span>
                </div>
            </div>
        </div>

        <!-- Hardware Detalhado -->
        <div class="card">
            <div class="card-title">Especifica&ccedil;&otilde;es de Hardware e Conectividade</div>
            <div class="data-row">
                <span class="data-label">Processador e N&uacute;cleos:</span>
                <span class="data-value">$CPUName &bull; $CPUCoresHTML</span>
            </div>
            <div class="data-row">
                <span class="data-label">Frequ&ecirc;ncia da CPU / Clock:</span>
                <span class="data-value">$CPUClock</span>
            </div>
            <div class="data-row">
                <span class="data-label">Mem&oacute;ria RAM:</span>
                <span class="data-value">$RAMTypeStr</span>
            </div>
            <div class="data-row">
                <span class="data-label">Placas de V&iacute;deo (GPU):</span>
                <span class="data-value">$GPUListHTML</span>
            </div>
            <div class="data-row">
                <span class="data-label">Conex&otilde;es de Rede:</span>
                <span class="data-value">$NetListHTML</span>
            </div>
        </div>

        <!-- Tabela de Softwares -->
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
                if (text.toLowerCase().indexOf(filter) > -1) {
                    rows[i].style.display = "";
                } else {
                    rows[i].style.display = "none";
                }
            }
        }
    </script>
</body>
</html>
"@

# -------------------------------------------------------------
# 4. GRAVAÇÃO DO ARQUIVO HTML (DESTINO CONDICIONAL)
# -------------------------------------------------------------
$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }

# Destino condicional baseado no prefixo do Hostname:
# MTZ* -> Granado | VCT* -> Ventura | CBRECPC* -> Passeio | TC-* -> The Controller | Outros -> Raiz
$TargetFolder = if ($TargetSubfolder) { Join-Path $ScriptDir $TargetSubfolder } else { $ScriptDir }
if ($TargetSubfolder -and -not (Test-Path $TargetFolder)) {
    New-Item -ItemType Directory -Path $TargetFolder -Force | Out-Null
}

$OutputFile = Join-Path $TargetFolder "$HostName.html"

[System.IO.File]::WriteAllText($OutputFile, $HtmlContent, [System.Text.Encoding]::UTF8)

Write-Host "`n[SUCESSO] Relatorio HTML gerado com sucesso!" -ForegroundColor Green
Write-Host "Arquivo salvo em: $OutputFile" -ForegroundColor Yellow
if ($TargetSubfolder) {
    Write-Host "Unidade detectada: $Unidade (Pasta: $TargetSubfolder)" -ForegroundColor Cyan
}

# -------------------------------------------------------------
# 5. GRAVAÇÃO E ATUALIZAÇÃO DA PLANILHA EXCEL SYSTEM FRAME
# -------------------------------------------------------------
Write-Host "`nAtualizando planilha automatizada System Frame..." -ForegroundColor Cyan

Add-Type -AssemblyName System.IO.Compression.FileSystem

function Escape-Xml([string]$str) {
    if ([string]::IsNullOrEmpty($str)) { return "" }
    return $str.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}

function Get-ExcelColName([int]$colNumber) {
    $dividend = $colNumber
    $colName = ""
    while ($dividend -gt 0) {
        $modulo = ($dividend - 1) % 26
        $colName = [char](65 + $modulo) + $colName
        $dividend = [int](($dividend - $modulo) / 26)
    }
    return $colName
}

function Build-WorksheetXml {
    param (
        [string]$SheetTitle,
        [string]$SheetSubtitle,
        [array]$Columns,
        [array]$RowsData,
        [bool]$IsActiveTab = $false
    )

    $colCount = $Columns.Count
    $lastColLetter = Get-ExcelColName $colCount
    $totalRows = 3 + $RowsData.Count
    if ($RowsData.Count -eq 0) { $totalRows = 3 }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.AppendLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    
    [void]$sb.AppendLine('  <sheetViews>')
    if ($IsActiveTab) {
        [void]$sb.AppendLine('    <sheetView tabSelected="1" workbookViewId="0">')
    } else {
        [void]$sb.AppendLine('    <sheetView workbookViewId="0">')
    }
    [void]$sb.AppendLine('      <pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>')
    [void]$sb.AppendLine('    </sheetView>')
    [void]$sb.AppendLine('  </sheetViews>')
    [void]$sb.AppendLine('  <sheetFormatPr defaultRowHeight="20"/>')

    [void]$sb.AppendLine('  <cols>')
    for ($i = 0; $i -lt $colCount; $i++) {
        $cIdx = $i + 1
        $w = $Columns[$i].Width
        [void]$sb.AppendLine("    <col min=""$cIdx"" max=""$cIdx"" width=""$w"" customWidth=""1""/>")
    }
    [void]$sb.AppendLine('  </cols>')

    [void]$sb.AppendLine('  <sheetData>')

    # Row 1: Banner Title (#0F2B92 - Azul Escuro Institucional)
    [void]$sb.AppendLine('    <row r="1" ht="34" customHeight="1">')
    $escapedTitle = Escape-Xml "  $SheetTitle"
    [void]$sb.AppendLine("      <c r=""A1"" s=""1"" t=""inlineStr""><is><t>$escapedTitle</t></is></c>")
    for ($i = 2; $i -le $colCount; $i++) {
        $cLetter = Get-ExcelColName $i
        [void]$sb.AppendLine("      <c r=""$($cLetter)1"" s=""1""/>")
    }
    [void]$sb.AppendLine('    </row>')

    # Row 2: Banner Subtitle (#1D4ED8 - Azul Royal)
    [void]$sb.AppendLine('    <row r="2" ht="20" customHeight="1">')
    $escapedSub = Escape-Xml "  $SheetSubtitle"
    [void]$sb.AppendLine("      <c r=""A2"" s=""2"" t=""inlineStr""><is><t>$escapedSub</t></is></c>")
    for ($i = 2; $i -le $colCount; $i++) {
        $cLetter = Get-ExcelColName $i
        [void]$sb.AppendLine("      <c r=""$($cLetter)2"" s=""2""/>")
    }
    [void]$sb.AppendLine('    </row>')

    # Row 3: Cabeçalho das Colunas (#1D4ED8 com texto em branco negrito)
    [void]$sb.AppendLine('    <row r="3" ht="28" customHeight="1">')
    for ($i = 0; $i -lt $colCount; $i++) {
        $cLetter = Get-ExcelColName ($i + 1)
        $hName = Escape-Xml $Columns[$i].Name
        [void]$sb.AppendLine("      <c r=""$($cLetter)3"" s=""3"" t=""inlineStr""><is><t>$hName</t></is></c>")
    }
    [void]$sb.AppendLine('    </row>')

    # Linhas de Dados (Iniciando na linha 4 com zebrado elegante)
    $rowNum = 4
    foreach ($dataRow in $RowsData) {
        $isZebra = ($rowNum % 2 -ne 0)
        [void]$sb.AppendLine("    <row r=""$rowNum"" ht=""22"" customHeight=""1"">")
        for ($i = 0; $i -lt $colCount; $i++) {
            $cLetter = Get-ExcelColName ($i + 1)
            $colDef = $Columns[$i]
            $val = ""
            if ($dataRow.PSObject -and $dataRow.PSObject.Properties[$colDef.Prop]) {
                $val = [string]$dataRow.$($colDef.Prop)
            } elseif ($dataRow -is [System.Collections.IDictionary] -and $dataRow.Contains($colDef.Prop)) {
                $val = [string]$dataRow[$colDef.Prop]
            }

            $align = if ($colDef.Align) { $colDef.Align } else { "L" }
            $styleId = 4
            
            switch ($align) {
                "L"      { $styleId = if ($isZebra) { 5 } else { 4 } }
                "C"      { $styleId = if ($isZebra) { 7 } else { 6 } }
                "R"      { $styleId = if ($isZebra) { 9 } else { 8 } }
                "BoldL"  { $styleId = if ($isZebra) { 11 } else { 10 } }
                "BoldC"  { $styleId = if ($isZebra) { 13 } else { 12 } }
                "Badge"  { $styleId = 14 }
                "Status" {
                    if ($val -match "Ativado") {
                        $styleId = 15
                    } elseif ($val -match "Desativado") {
                        $styleId = 16
                    } else {
                        $styleId = 17
                    }
                }
                Default  { $styleId = if ($isZebra) { 5 } else { 4 } }
            }

            $escapedVal = Escape-Xml $val
            [void]$sb.AppendLine("      <c r=""$($cLetter)$rowNum"" s=""$styleId"" t=""inlineStr""><is><t>$escapedVal</t></is></c>")
        }
        [void]$sb.AppendLine('    </row>')
        $rowNum++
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

function Save-SystemFrameExcel {
    param (
        [string]$FilePath,
        [array]$Computadores,
        [array]$Historico,
        [array]$Softwares
    )

    $tempFolder = Join-Path ([System.IO.Path]::GetTempPath()) ("systemframe_xlsx_" + [System.Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tempFolder -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\_rels" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl\_rels" -Force | Out-Null
    New-Item -ItemType Directory -Path "$tempFolder\xl\worksheets" -Force | Out-Null

    $contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
'@
    [System.IO.File]::WriteAllText("$tempFolder\[Content_Types].xml", $contentTypes, [System.Text.Encoding]::UTF8)

    $dotRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@
    [System.IO.File]::WriteAllText("$tempFolder\_rels\.rels", $dotRels, [System.Text.Encoding]::UTF8)

    $wbRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@
    [System.IO.File]::WriteAllText("$tempFolder\xl\_rels\workbook.xml.rels", $wbRels, [System.Text.Encoding]::UTF8)

    $wbXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews>
    <workbookView xWindow="0" yWindow="0" windowWidth="25600" windowHeight="14400"/>
  </bookViews>
  <sheets>
    <sheet name="Inventario Geral" sheetId="1" r:id="rId1"/>
    <sheet name="Historico de Coletas" sheetId="2" r:id="rId2"/>
    <sheet name="Programas Instalados" sheetId="3" r:id="rId3"/>
  </sheets>
</workbook>
'@
    [System.IO.File]::WriteAllText("$tempFolder\xl\workbook.xml", $wbXml, [System.Text.Encoding]::UTF8)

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
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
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
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
'@
    [System.IO.File]::WriteAllText("$tempFolder\xl\styles.xml", $stylesXml, [System.Text.Encoding]::UTF8)

    # Sheet 1: Inventario Geral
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
        @{ Name = "Tempo de Atividade (Uptime)"; Prop = "Uptime"; Width = 28; Align = "L" }
    )
    $sheet1Xml = Build-WorksheetXml -SheetTitle "SYSTEM FRAME  |  INVENTARIO DE EQUIPAMENTOS E HARDWARE" `
        -SheetSubtitle "Base de dados consolidada e atualizada automaticamente a cada execucao | Estacoes ativas" `
        -Columns $sheet1Cols -RowsData $Computadores -IsActiveTab $true
    [System.IO.File]::WriteAllText("$tempFolder\xl\worksheets\sheet1.xml", $sheet1Xml, [System.Text.Encoding]::UTF8)

    # Sheet 2: Historico de Coletas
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
    $sheet2Xml = Build-WorksheetXml -SheetTitle "SYSTEM FRAME  |  HISTORICO DE EXECUCOES DO INVENTARIO" `
        -SheetSubtitle "Registro cronologico de todas as coletas realizadas nas estacoes de trabalho" `
        -Columns $sheet2Cols -RowsData $Historico -IsActiveTab $false
    [System.IO.File]::WriteAllText("$tempFolder\xl\worksheets\sheet2.xml", $sheet2Xml, [System.Text.Encoding]::UTF8)

    # Sheet 3: Programas Instalados
    $sheet3Cols = @(
        @{ Name = "Hostname"; Prop = "Hostname"; Width = 18; Align = "BoldC" },
        @{ Name = "Nome do Aplicativo"; Prop = "DisplayName"; Width = 46; Align = "BoldL" },
        @{ Name = "Versao"; Prop = "DisplayVersion"; Width = 20; Align = "Badge" },
        @{ Name = "Fabricante / Fornecedor"; Prop = "Publisher"; Width = 32; Align = "L" },
        @{ Name = "Data de Instalacao"; Prop = "InstallDate"; Width = 20; Align = "C" },
        @{ Name = "Data da Coleta"; Prop = "DataColeta"; Width = 20; Align = "C" }
    )
    $sheet3Xml = Build-WorksheetXml -SheetTitle "SYSTEM FRAME  |  INVENTARIO DE SOFTWARES INSTALADOS" `
        -SheetSubtitle "Relacao completa de softwares e aplicativos detectados nos equipamentos da rede" `
        -Columns $sheet3Cols -RowsData $Softwares -IsActiveTab $false
    [System.IO.File]::WriteAllText("$tempFolder\xl\worksheets\sheet3.xml", $sheet3Xml, [System.Text.Encoding]::UTF8)

    # Compressão do pacote .xlsx
    try {
        if (Test-Path $FilePath) {
            $testStream = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            $testStream.Close()
            $testStream.Dispose()
            Remove-Item -Path $FilePath -Force
        }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($tempFolder, $FilePath)
        Write-Host "[OK] Planilha consolidada atualizada com sucesso!" -ForegroundColor Green
        Write-Host "Arquivo salvo em: $(Split-Path $FilePath -Leaf)" -ForegroundColor Cyan
    } catch {
        $backupPath = [System.IO.Path]::ChangeExtension($FilePath, "_$HostName.xlsx")
        if (Test-Path $backupPath) { Remove-Item -Path $backupPath -Force -ErrorAction SilentlyContinue }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($tempFolder, $backupPath)
        Write-Host "[AVISO] Arquivo principal bloqueado pelo Excel. Copia salva em: $(Split-Path $backupPath -Leaf)" -ForegroundColor Yellow
    } finally {
        Remove-Item -Recurse -Force $tempFolder -ErrorAction SilentlyContinue
    }
}

# -------------------------------------------------------------
# 6. ATUALIZAÇÃO DA BASE DE DADOS E ARQUIVO EXCEL
# -------------------------------------------------------------
$DataStoreFile = Join-Path $ScriptDir "Inventario_Dados.json"
$ExcelFile     = Join-Path $ScriptDir "Inventario_SystemFrame.xlsx"

$Database = $null
if (Test-Path $DataStoreFile) {
    try {
        $jsonRaw = Get-Content -Path $DataStoreFile -Raw -Encoding UTF8
        $Database = $jsonRaw | ConvertFrom-Json
    } catch {
        $Database = $null
    }
}

if (-not $Database) {
    $Database = [PSCustomObject]@{
        Computadores = @()
        Historico    = @()
        Softwares    = @()
    }
}

# Objeto do Equipamento Atual
$CurrentCompObj = [PSCustomObject]@{
    Hostname        = $HostName
    Unidade         = $Unidade
    DataHora        = $DataHora
    Usuario         = $CurrentUser
    Fabricante      = $Fabricante
    Modelo          = $Modelo
    SerialTag       = $SerialTag
    OSName          = $OSName
    OSBuild         = $OSBuild
    OSArch          = $OSArch
    SecureBoot      = $SecureBootText
    BiosVersion     = $BiosCompleto
    CPU             = $CPUName
    CPUCores        = $CPUCoresClean
    CPUClock        = $CPUClock
    RAMTotal        = if ($TotalRAMGB -gt 0) { "$TotalRAMGB GB" } elseif ($existingComp -and $existingComp.RAMTotal) { $existingComp.RAMTotal } else { "0 GB" }
    RAMSlots        = if ($RAMSlotsUsed -gt 0) { "$RAMSlotsUsed slot(s)" } elseif ($existingComp -and $existingComp.RAMSlots) { $existingComp.RAMSlots } else { "-" }
    RAMSpeed        = if ($RAMTypeStr -and $RAMTypeStr -ne "-") { $RAMTypeStr } elseif ($existingComp -and $existingComp.RAMSpeed) { $existingComp.RAMSpeed } else { "-" }
    DiscoTotal      = if ($TotalDiskGB -gt 0) { "$TotalDiskGB GB" } elseif ($existingComp -and $existingComp.DiscoTotal) { $existingComp.DiscoTotal } else { "0 GB" }
    DiscoLivre      = if ($TotalFreeGB -gt 0) { "$TotalFreeGB GB" } elseif ($existingComp -and $existingComp.DiscoLivre) { $existingComp.DiscoLivre } else { "0 GB" }
    DiscoPctLivre   = if ($TotalFreePct -and $TotalFreePct -ne "-") { $TotalFreePct } elseif ($existingComp -and $existingComp.DiscoPctLivre) { $existingComp.DiscoPctLivre } else { "-" }
    GPU             = if ($GPUCleanText -and $GPUCleanText -ne "-") { $GPUCleanText } elseif ($existingComp -and $existingComp.GPU) { $existingComp.GPU } else { "-" }
    RedeIPv4        = if ($NetIPv4Clean -and $NetIPv4Clean -ne "-") { $NetIPv4Clean } elseif ($existingComp -and $existingComp.RedeIPv4) { $existingComp.RedeIPv4 } else { "-" }
    RedeMAC         = if ($NetMACClean -and $NetMACClean -ne "-") { $NetMACClean } elseif ($existingComp -and $existingComp.RedeMAC) { $existingComp.RedeMAC } else { "-" }
    QtdSoftwares    = if ($AppCount -gt 0) { $AppCount } elseif ($existingComp -and $existingComp.QtdSoftwares) { $existingComp.QtdSoftwares } else { 0 }
    Uptime          = if ($UptimeStr -and $UptimeStr -ne "-") { $UptimeStr } elseif ($existingComp -and $existingComp.Uptime) { $existingComp.Uptime } else { "-" }
}

# Atualizar campo Unidade para registros já existentes na base
foreach ($c in $Database.Computadores) {
    if (-not $c.Unidade -or $c.Unidade -eq "-") {
        if ($c.Hostname -like "MTZ*") { $c.Unidade = "Granado" }
        elseif ($c.Hostname -like "VCT*") { $c.Unidade = "Ventura" }
        elseif ($c.Hostname -like "CBRECPC*") { $c.Unidade = "Passeio" }
        elseif ($c.Hostname -like "TC-*") { $c.Unidade = "The Controller" }
        else { $c.Unidade = "-" }
    }
}
foreach ($h in $Database.Historico) {
    if (-not $h.Unidade -or $h.Unidade -eq "-") {
        if ($h.Hostname -like "MTZ*") { $h.Unidade = "Granado" }
        elseif ($h.Hostname -like "VCT*") { $h.Unidade = "Ventura" }
        elseif ($h.Hostname -like "CBRECPC*") { $h.Unidade = "Passeio" }
        elseif ($h.Hostname -like "TC-*") { $h.Unidade = "The Controller" }
        else { $h.Unidade = "-" }
    }
}

# 1. Atualizar ou inserir na lista de Computadores
$existingCompIndex = -1
for ($idx = 0; $idx -lt $Database.Computadores.Count; $idx++) {
    if ($Database.Computadores[$idx].Hostname -eq $HostName) {
        $existingCompIndex = $idx
        break
    }
}
if ($existingCompIndex -ge 0) {
    $Database.Computadores[$existingCompIndex] = $CurrentCompObj
} else {
    $Database.Computadores = @($Database.Computadores) + $CurrentCompObj
}

# 2. Registrar no Histórico de Execuções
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

# 3. Atualizar Softwares deste Computador
$otherSoftwares = @($Database.Softwares | Where-Object { $_.Hostname -ne $HostName })
$Database.Softwares = $otherSoftwares + ($SoftwareCleanRecords | Sort-Object DisplayName)

# Salvar base JSON persistente
$jsonOut = $Database | ConvertTo-Json -Depth 6
[System.IO.File]::WriteAllText($DataStoreFile, $jsonOut, [System.Text.Encoding]::UTF8)

# Salvar Planilha Excel Consolidada
Save-SystemFrameExcel -FilePath $ExcelFile `
    -Computadores $Database.Computadores `
    -Historico $Database.Historico `
    -Softwares $Database.Softwares

Write-Host "`n=======================================================" -ForegroundColor Cyan
Write-Host "       INVENTARIO SYSTEM FRAME CONCLUIDO COM SUCESSO!   " -ForegroundColor Green
Write-Host "=======================================================" -ForegroundColor Cyan
Write-Host "  [HTML]     $OutputFile" -ForegroundColor Yellow
Write-Host "  [PLANILHA] $ExcelFile" -ForegroundColor Yellow
Write-Host "=======================================================`n" -ForegroundColor Cyan
