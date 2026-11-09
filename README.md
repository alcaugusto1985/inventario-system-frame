# 🖥️ Inventário System Frame

Solução automatizada em **PowerShell** e **Batch** para coleta de inventário de hardware, BIOS, conectividade e softwares instalados em estações Windows, com geração de relatório executivo em **HTML** e consolidação automática em **Planilha Excel (.xlsx)**.

---

## ✨ Recursos e Funcionalidades

- **Identificação Completa do Sistema:** Hostname, Usuário ativo, Sistema Operacional, Build, Arquitetura e Tempo de Atividade (Uptime).
- **Inventário de Hardware e BIOS:** Fabricante, Modelo, Service Tag (Número de Série), versão e data da BIOS, status do Secure Boot (UEFI / Legacy).
- **Processador e Memória:** Modelo da CPU, núcleos físicos/lógicos, frequência (Clock), capacidade total de RAM, slots utilizados e **tipo de tecnologia com velocidade** (ex: `DDR4 - 3200 MHz`, `DDR5 - 4800 MHz`, `DDR3`, etc.).
- **Armazenamento e Conectividade:** Discos locais (tamanho total, livre e % livre), GPU dedicada/integrada com VRAM, adaptadores de rede ativos com IPv4 e endereço MAC.
- **Auditoria de Softwares:** Relação completa de aplicativos instalados, versões, fornecedores e datas de instalação (com campo de pesquisa em tempo real no HTML).
- **Roteamento Inteligente por Filiais/Unidades:**
  - `MTZ*` $\rightarrow$ Salvo automaticamente na pasta `Granado/`
  - `VCT*` $\rightarrow$ Salvo automaticamente na pasta `Ventura/`
  - `CBRECPC*` $\rightarrow$ Salvo automaticamente na pasta `Passeio/`
  - `TC-*` $\rightarrow$ Salvo automaticamente na pasta `The Controller/`
- **Planilha Excel Automatizada (`Inventario_SystemFrame.xlsx`):**
  - Gerada via OpenXML nativo (sem depender de Excel ou Office instalado na máquina).
  - Identidade visual corporativa System Frame (tons de azul institucional `#0F2B92` e `#1D4ED8`, zebrado suave, badges e congelamento de cabeçalhos).
  - 3 abas estruturadas: **Inventário Geral**, **Histórico de Coletas** e **Programas Instalados**.
- **Histórico Persistente (`Inventario_Dados.json`):** Cada execução adiciona um registro cronológico de auditoria, atualizando os dados das estações sem perda de histórico.

---

## 📁 Estrutura do Repositório

```text
Inventário System Frame/
├── Granado/                  # Relatórios de máquinas da unidade Granado (prefixo MTZ*)
├── Passeio/                  # Relatórios de máquinas da unidade Passeio (prefixo CBRECPC*)
├── The Controller/           # Relatórios de máquinas The Controller (prefixo TC-*)
├── Ventura/                  # Relatórios de máquinas da unidade Ventura (prefixo VCT*)
├── Inventario.ps1            # Script principal de coleta e automação
├── Iventario_SystemFrame.bat # Inicializador de um clique para o usuário final
├── Inventario_SystemFrame.xlsx # Planilha consolidada de equipamentos e softwares
├── Inventario_Dados.json     # Base estruturada persistente de coletas
├── .gitignore                # Arquivos ignorados pelo Git
└── README.md                 # Documentação do projeto
```

---

## 🚀 Como Executar

### Opção 1: Inicializador Rápido (.bat)
Dê um duplo clique no arquivo:
```cmd
Iventario_SystemFrame.bat
```
O script cuidará da liberação temporária de execução do PowerShell (`Bypass`), executará a coleta, salvará os relatórios nas pastas corretas e abrirá o relatório HTML no navegador padrão.

### Opção 2: Linha de Comando (PowerShell)
Execute no terminal do PowerShell como usuário ou Administrador:
```powershell
powershell.exe -ExecutionPolicy Bypass -File .\Inventario.ps1
```

---

## 📋 Requisitos
- **Sistema Operacional:** Windows 10, Windows 11 ou Windows Server.
- **PowerShell:** Versão 5.1 ou superior (nativa no Windows).
- **Permissões:** Executável por usuários locais ou via script de logon/GPO de rede.

