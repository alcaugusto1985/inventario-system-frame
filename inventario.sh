#!/bin/bash
# ================================================================
# Inventário System Frame - Launcher Cross-Platform (Linux/macOS)
# ================================================================
# Executa o script PowerShell 7+ (pwsh) para coleta de inventário
# Suporta: Linux (Ubuntu, Debian, RHEL, Fedora, Arch, Alpine, etc.)
#          macOS (Intel e Apple Silicon)
#
# Requisitos:
#   - PowerShell 7+ (pwsh)
#   - Linux: dmidecode (sudo), lscpu, lsblk, lspci, ip, dpkg/rpm/pacman
#   - macOS: system_profiler, sysctl, diskutil, networksetup, pkgutil, brew (opcional)
# ================================================================

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PS_SCRIPT="$SCRIPT_DIR/Inventario-CrossPlatform.ps1"
LOG_FILE="$SCRIPT_DIR/inventario_launcher.log"

# Cores para output
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
CYAN='\033[0;36m'
NC='\033[0m' # No Color

log() {
    local level="$1"
    shift
    local msg="$*"
    local timestamp=$(date '+%Y-%m-%d %H:%M:%S')
    echo -e "${timestamp} [${level}] ${msg}" | tee -a "$LOG_FILE"
}

info() { log "INFO" "${CYAN}$*${NC}"; }
warn() { log "WARN" "${YELLOW}$*${NC}"; }
error() { log "ERROR" "${RED}$*${NC}"; }
success() { log "SUCCESS" "${GREEN}$*${NC}"; }

check_pwsh() {
    if ! command -v pwsh &> /dev/null; then
        error "PowerShell 7+ (pwsh) não encontrado."
        error "Instale com:"
        error "  Linux (Debian/Ubuntu): sudo apt install -y powershell"
        error "  Linux (RHEL/Fedora):   sudo dnf install -y powershell"
        error "  Linux (Arch):          sudo pacman -S powershell"
        error "  Linux (Alpine):        sudo apk add powershell"
        error "  macOS (Homebrew):      brew install powershell"
        error "  Ou baixe em: https://github.com/PowerShell/PowerShell/releases"
        return 1
    fi

    local version=$(pwsh -NoProfile -Command '$PSVersionTable.PSVersion.ToString()' 2>/dev/null)
    info "PowerShell detectado: $version"

    # Verifica se é 7+
    local major=$(echo "$version" | cut -d. -f1)
    if [[ "$major" -lt 7 ]]; then
        error "Versão do PowerShell deve ser 7.0 ou superior. Encontrado: $version"
        return 1
    fi
    return 0
}

check_linux_deps() {
    local missing=()
    local recommended=()

    # Comandos essenciais
    for cmd in lscpu lsblk lspci ip; do
        if ! command -v "$cmd" &> /dev/null; then
            missing+=("$cmd")
        fi
    done

    # dmidecode (precisa sudo para info completa)
    if ! command -v dmidecode &> /dev/null; then
        recommended+=("dmidecode (para info de BIOS/hardware completa, requer sudo)")
    fi

    # Gerenciador de pacotes
    local has_pkg_mgr=false
    for cmd in dpkg-query rpm pacman zypper apk; do
        if command -v "$cmd" &> /dev/null; then
            has_pkg_mgr=true
            break
        fi
    done
    if [[ "$has_pkg_mgr" == false ]]; then
        recommended+=("gerenciador de pacotes (dpkg, rpm, pacman, zypper ou apk) para inventário de software")
    fi

    # Opcionais
    for cmd in mokutil snap flatpak; do
        if ! command -v "$cmd" &> /dev/null; then
            recommended+=("$cmd (opcional)")
        fi
    done

    if [[ ${#missing[@]} -gt 0 ]]; then
        warn "Comandos essenciais ausentes: ${missing[*]}"
        warn "Instale com: sudo apt install -y util-linux pciutils iproute2 (Debian/Ubuntu)"
        warn "               sudo dnf install -y util-linux pciutils iproute2 (RHEL/Fedora)"
    fi

    if [[ ${#recommended[@]} -gt 0 ]]; then
        info "Recomendados para coleta completa:"
        for r in "${recommended[@]}"; do
            info "  - $r"
        done
    fi

    return 0
}

check_macos_deps() {
    local missing=()

    for cmd in system_profiler sysctl diskutil networksetup pkgutil; do
        if ! command -v "$cmd" &> /dev/null; then
            missing+=("$cmd")
        fi
    done

    # Homebrew (opcional mas recomendado)
    if ! command -v brew &> /dev/null; then
        info "Homebrew não encontrado (opcional). Para instalar: /bin/bash -c \"\$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)\""
    fi

    if [[ ${#missing[@]} -gt 0 ]]; then
        error "Comandos essenciais do macOS ausentes: ${missing[*]}"
        return 1
    fi

    return 0
}

main() {
    echo "======================================================="
    echo "       INVENTÁRIO SYSTEM FRAME - LAUNCHER"
    echo "======================================================="
    echo ""

    info "Diretório do script: $SCRIPT_DIR"
    info "Script PowerShell: $PS_SCRIPT"

    if [[ ! -f "$PS_SCRIPT" ]]; then
        error "Script PowerShell não encontrado: $PS_SCRIPT"
        exit 1
    fi

    # Verifica PowerShell
    if ! check_pwsh; then
        exit 1
    fi

    # Detecta OS e verifica dependências
    local os_type="$(uname -s)"
    info "Sistema operacional: $os_type"

    case "$os_type" in
        Linux)
            info "Verificando dependências Linux..."
            check_linux_deps
            ;;
        Darwin)
            info "Verificando dependências macOS..."
            check_macos_deps
            ;;
        *)
            warn "SO não reconhecido: $os_type. Tentando mesmo assim..."
            ;;
    esac

    echo ""
    info "Iniciando coleta de inventário..."
    echo ""

    # Executa o script PowerShell
    # -NoProfile: não carrega profile do usuário (mais rápido)
    # -ExecutionPolicy Bypass: permite execução sem assinatura
    # -File: caminho do script
    if pwsh -NoProfile -ExecutionPolicy Bypass -File "$PS_SCRIPT" 2>&1 | tee -a "$LOG_FILE"; then
        echo ""
        success "Inventário concluído com sucesso!"
        info "Logs salvos em: $LOG_FILE"
    else
        local exit_code=${PIPESTATUS[0]}
        echo ""
        error "Falha na execução do inventário (código: $exit_code)"
        info "Verifique o log: $LOG_FILE"
        exit $exit_code
    fi
}

# Executa main
main "$@"