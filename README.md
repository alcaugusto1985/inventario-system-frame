# 🖥️ Inventário System Frame

Solução automatizada em **PowerShell** e **Batch** para coleta de inventário de hardware, BIOS, conectividade e softwares instalados em estações Windows, com geração de relatório executivo em **HTML** e consolidação automática em **Planilha Excel (.xlsx)**.

---

## ✨ Recursos e Funcionalidades

- **Identificação Completa do Sistema:** Hostname, Usuário ativo, Sistema Operacional, Build, Arquitetura e Tempo de Atividade (Uptime).
- **Inventário de Hardware e BIOS:** Fabricante, Modelo, Service Tag (Número de Série), versão e data da BIOS, status do Secure Boot (UEFI / Legacy).
- **Processador e Memória:** Modelo da CPU, núcleos físicos/lógicos, frequência (Clock), capacidade total de RAM, slots utilizados e **tipo de tecnologia com velocidade** (ex: `DDR4 - 3200 MHz`, `DDR5 - 4800 MHz`, `DDR3`, etc.).
- **Armazenamento e Conectividade:** Discos locais (tamanho total, livre e % livre), GPU dedicada/integrada com VRAM, adaptadores de rede ativos com IPv4 e endereço MAC.
- **Auditoria de Softwares:** Relação completa de aplicativos instalados, versões, fornecedores e datas de instalação (com campo de pesquisa em tempo real no HTML).
- **Roteamento Deterministico por Prefixo do Hostname (insensível a maiúsculas/minúsculas, ignorando espaços extras):**
  - `MTZN` $\rightarrow$ aba `Granado` (e pasta `Granado/`)
  - `TC` $\rightarrow$ aba `The Controller` (e pasta `The Controller/`)
  - `VCT` $\rightarrow$ aba `Ventura` (e pasta `Ventura/`)
  - `CPC` $\rightarrow$ aba `Passeio` (e pasta `Passeio/`)
  - Hostnames sem prefixo reconhecido: registrados na aba `Excecoes Nao Classificados` (alerta no log de auditoria).
- **Planilha Excel Automatizada (`Inventario_SystemFrame.xlsx`):**
  - Gerada via OpenXML nativo (sem depender de Excel ou Office instalado na máquina).
  - Identidade visual corporativa System Frame (tons de azul institucional `#0F2B92` e `#1D4ED8`, zebrado suave, badges e congelamento de cabeçalhos).
  - 8 abas: **Inventário Geral**, **Histórico de Coletas**, **Programas Instalados**, **Granado**, **The Controller**, **Ventura**, **Passeio** e **Excecoes Nao Classificados** (evita duplicatas: reexecução atualiza a linha existente do hostname).
- **Histórico Persistente (`Inventario_Dados.json`):** Estrutura `Computadores / Historico / Softwares`; cada execução atualiza ou insere os registros das estações por chave única (sem duplicatas), preservando o histórico de coletas.
- **Chave Única e Upsert por Máquina:** Cada registro de máquina tem `MachineKey` = `HOSTNAME:<hostname normalizado em maiúsculas>`; quando aplicável, o fallback é `SERIAL:<numero de serie>` ou `UUID:<uuid da placa-mãe>`. Reexecução no mesmo equipamento atualiza o registro existente em vez de inserir duplicado.
- **Licenças de Software:** Coleta best-effort do tipo de licença do sistema e de softwares (`OEM`, `Retail`, `Volume`, `MAK`, `KMS`, `Trial`, `Evaluation`, `Free`, `OpenSource`, `Subscription`); campos ausentes são gravados como `Nao identificado` (veja [Limitações das fontes de licença](#limitações-das-fontes-de-licença)).
- **Validação de Campos Críticos:** Antes de gravar o JSON, campos obrigatórios (`Hostname`, `Fabricante`, `Modelo`, `OSName`) são validados; ausências são registradas no log de auditoria e o JSON não é gravado.
- **Log de Auditoria por Execução (`Inventario_Auditoria.json`):** registra data/hora, hostname, ação (`Insercao`/`Atualizacao`), aba de destino, status de cada etapa, avisos e erros.
- **Tratamento de Arquivo Bloqueado:** se o Excel estiver aberto, a execução aguarda com retry e salva uma cópia separada `Inventario_SystemFrame_Bloqueado_<hostname>_<data>.zip`.

---

## 📁 Estrutura do Repositório

```text
Inventário System Frame/
├── Granado/                  # Relatórios de máquinas da unidade Granado (prefixo MTZN)
├── Passeio/                  # Relatórios de máquinas da unidade Passeio (prefixo CPC)
├── The Controller/           # Relatórios de máquinas The Controller (prefixo TC)
├── Ventura/                  # Relatórios de máquinas da unidade Ventura (prefixo VCT)
├── Inventario.ps1            # Script principal de coleta e automação
├── Iventario_SystemFrame.bat # Inicializador de um clique para o usuário final
├── Inventario_SystemFrame.xlsx # Planilha consolidada de equipamentos e softwares
├── Inventario_Dados.json     # Base estruturada persistente de coletas
├── Inventario_Auditoria.json   # Log de auditoria por execução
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

---

## 🔍 Limitações das Fontes de Licença (documentação real)

A coleta de licenças é **best-effort nativo** — são fontes nativas do Windows e PowerShell, sem ferramentas de terceiros. Os campos ausentes são gravados como `Nao identificado` (ou `null`) e não quebram a serialização do JSON nem a exportação para o Excel.

| Fonte | Tipo de licença suportada | Limitações reais observadas |
|---|---|---|
| **CIM `SoftwareLicensingProduct`** (`root\cimv2\SoftwareLicensingService`) | `ProductKeyType` (via propriedade comum, ex.: `OEM`, `Retail`, `Volume`, `MAK`, `KMS`) | Em muitos ambientes (incluindo máquinas virtuais deste ambiente) a classe ou propriedade não está disponível; o script caminha para a próxima fonte. Propriedades dependem da versão do Windows e do SKU. |
| **CIM `SoftwareLicensingService`** (mesmo namespace) | Best effort (propriedades variadas por build) | Documentada acima; uso como fallback. |
| **Registro `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion`** | `ProductKeyType` (0=Embedded/Device, 1=Retail, 2=OEM, 3=OEM-variação Win8/10, 4=MAK, 5=KMS), `LicenseFamily`, `ProductName`, `ReleaseId`, `InstallationType` | Chaves podem não existir (ex.: não foram exportadas); tabela de referência pode variar por build — verificada em máquinas Windows 10/11 x64. |
| **Registro `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\LicenseType`** | `LicenseType` (1=Volume MAK, 2=Volume KMS, 3=OEM, 4=Retail, 5=System Builder, 6=Evaluation) | Inversamente a `ProductKeyType` em alguns SKUs; pode não existir. |
| **Uninstall / MSI / metadados de software** | **Não fornecem** tipo de licença confiável — são capturadas apenas para inventário de programas (`DisplayName`, `DisplayVersion`, `Publisher`, `InstallDate`) | Este é o contratual de licença para softwares que usam chave de produto distinta; para licenças de software (ex.: Office) a fonte nativa de referência é o CIM acima, com limite dependendo do SO. |
| **Locais alternativos sugeridos** | `slmgr /dli`, PowerShell 7+ | `slmgr /dli` é a ferramenta nativa de diagnóstico (não pode ser tratada via script de forma confiável); o PowerShell 7+ amplia cobertura, mas o script foi desenhado para rodar em 5.1. |

**Observação neste ambiente (Windows 11 Pro, VM):** na execução real, nenhuma fonte retornou dados de licença — o script gravou `LicencaSistemaTipo = "Nao identificado"` e `LicencaSistemaDescricao = "Windows 10 Pro"` (via registro) sem interromper o fluxo.

---

## 🧪 Testes e Validação

### 1. Reexecução no mesmo host (dedup/upsert)
1. Rode `powershell.exe -ExecutionPolicy Bypass -File .\Inventario.ps1`.
2. Rode novamente o mesmo comando.
3. Verifique no audit (`Inventario_Auditoria.json`): as duas execuções têm o mesmo `Hostname` e, na segunda, `Acao = "Atualizacao"` (e `JsonUpsert = "Atualizacao"`); `Computadores` em `Inventario_Dados.json` contém o hostname **uma única vez** (a linha é sobrescrita, não apendada).
4. A aba do cliente correspondente em `Inventario_SystemFrame.xlsx` contém a linha do hostname sem duplicatas (audit: `ExcelLinhas_<aba>` com `duplicatas removidas` já estamos cobertos).

### 2. Roteamento por prefixos
- `MTZN` → aba `Granado` (audit `ExcelLinhas_Granado`);
- `TC` → aba `The Controller`;
- `VCT` → aba `Ventura`;
- `CPC` → aba `Passeio`.
- Exemplo rápido de verificação de função: `Get-RouteByHostname " mtzn-01 "`, `Get-RouteByHostname "tc-2"`, `Get-RouteByHostname "VCT-x"`, `Get-RouteByHostname "cpx-9"` → respectivamente `Granado`, `The Controller`, `Ventura`, `Passeio` ou `$null` para prefixos não reconhecidos.

### 3. Simulação de arquivo Excel bloqueado
1. Deixe o arquivo `Inventario_SystemFrame.xlsx` aberto em Excel ou execute:
   ```powershell
   $h = [System.IO.File]::Open("Inventario_SystemFrame.xlsx", "Open", "ReadWrite", "None")
   ```
2. Rode o script; aguarde o retry (~15s) — ele detecta o bloqueio e grava `Inventario_SystemFrame_Bloqueado_<hostname>_<data>.zip`; o audit registra `ExcelSalvamento = "Fallback"` e o aviso `Arquivo principal bloqueado. Cópia salva em: ...`.

### 4. Falha de campo obrigatório no JSON
1. Abra `Inventario_Dados.json` e remova/limpe um campo crítico (`Hostname`, `Fabricante`, `Modelo` ou `OSName`) de um registro existente.
2. Rode o script; espera-se `[ERRO] Campos obrigatorios ausentes - Inventario_Dados.json nao sera gravado` no console, saída não-zero, e o audit com `ValidacaoJson = "Bloqueado"` + `Erros`.
3. Restaure o campo (ou o backup) e reexecute.

### 5. Verificação do log de auditoria
- Arquivo `Inventario_Auditoria.json` — formato `{ VersaoEsquema, Execucoes: [ { DataHora, Hostname, Unidade, Acao, Acoes: [{Etapa, Status, Detalhe}], AbasExcel, Avisos, Erros } ] }`.
- Exemplo de saída esperada (trimado): `"Acao": "Atualizacao"`, `"Etapas"` incluindo `Coleta=OK, JsonUpsert=Atualizacao, ValidacaoJson=OK, ExcelLinhas_Granado=OK, JsonSave=OK, ExcelSalvamento=OK, Auditoria=OK`.

