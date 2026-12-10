# 🧪 Guia da Suíte de Testes Automatizados — Ambientes Hub

<!-- doc-ref: tests/Helpers/RepoLocator.cs::RepoLocator -->
<!-- doc-ref: tests/Integration/SecurityAuditTests.cs::SecurityAuditTests -->
<!-- doc-ref: tests/Integration/DocsAsCodeTests.cs::DocsAsCodeTests -->

> **Manual de execução, arquitetura e convenções da suíte de testes em C# (.NET 8 com xUnit).**

---

## 1. Visão Geral

A suíte de testes do **Ambientes Hub** foi desenvolvida para assegurar estabilidade, integridade de processos, segurança SecOps e governança de documentação ("Docs as Code") em todas as operações de automação de ambientes, consulta ao Active Directory/SCCM, Bancada PostgreSQL/API e manipulação de credenciais DPAPI.

O repositório adota a política de **100% de sucesso contínuo** (0 falhas, 0 erros).

---

## 2. Estrutura Modular dos Testes

Os testes estão organizados em quatro camadas dentro da pasta [`tests/`](../../tests):

```text
tests/
├── AmbientesHub.Tests.csproj               # Projeto de testes .NET 8 com xUnit
├── run_all.ps1                             # Script runner interativo com saída formatada ANSI
│
├── Helpers/                                # Utilitários compartilhados da suíte
│   └── RepoLocator.cs                      # Localização da raiz do repositório e git ls-files
│
├── Unit/                                   # Testes Unitários de Modelos, Config, Segurança e Mapeamentos
│   ├── AdUserDetailsTests.cs               # Modelo de usuário AD e formatação de atributos
│   ├── AppLoggerServiceTests.cs            # Gravação de logs com rotação e thread-safety em concorrência
│   ├── BancadaDockerServiceTests.cs        # Validações e comandos seguros do controle Docker/WSL
│   ├── ConfigServiceTests.cs               # Carregamento de chaves do .env e valores padrão seguros
│   ├── CredentialServiceTests.cs           # Criptografia e descriptografia de cofre DPAPI do usuário
│   ├── DocEntryItemTests.cs                # Metadados de documentos Markdown e FAQs
│   ├── HardwareMappingsTests.cs            # Mapeamento de fabricantes, JEDEC, monitores, discos e datas
│   ├── InputValidatorTests.cs              # Whitelists estritas, sanitização e fail-closed
│   ├── MachineDetailsTests.cs              # Lógica de fallback de usuário ativo, formatação de IP e MAC
│   ├── NetworkPathModelsTests.cs           # Modelos de caminhos de rede e favoritos UNC
│   ├── RegistryOptimizerServiceTests.cs    # Tweaks de registro, backup .reg e rollback
│   └── StartupServiceTests.cs              # Inicialização com Windows (HKCU Run) e atalhos
│
├── Services/                               # Testes de Serviços e Integrações de Negócio
│   ├── AdSccmServiceTests.cs               # Consultas AD/SCCM e validação de parâmetros
│   ├── BancadaApiClientTests.cs            # Cliente HTTP REST da Bancada (local/remota)
│   ├── BancadaChamadosServiceTests.cs      # Consultas SQL parametrizadas de chamados OTRS/CitSmart
│   ├── BancadaCronServiceTests.cs          # Gestão de agendamentos Cron da Bancada
│   ├── BancadaImpressorasServiceTests.cs   # Consultas Npgsql de impressoras PaperCut
│   ├── BancadaOxeServiceTests.cs           # Consultas Npgsql de ramais da Central OXE
│   ├── BancadaServicesTests.cs             # Contratos compartilhados dos serviços da Bancada
│   ├── ClipboardHelperTests.cs             # Validações seguras de transferência para o clipboard
│   ├── DocumentationServiceTests.cs        # Descoberta segura e parsing de Markdown em Docs/
│   ├── UsefulLinksServiceTests.cs          # Catálogo, filtros e validação fail-closed de Links Úteis
│   ├── EnvironmentLauncherServiceTests.cs  # Orquestração de modos de trabalho
│   ├── FolderLauncherServiceTests.cs       # Abertura segura de diretórios e caminhos inexistentes
│   ├── NetworkPathServiceTests.cs          # Validação e abertura de caminhos UNC/rede
│   ├── PrinterMigrationServiceTests.cs     # Migração de impressoras e portas PaperCut TCP/IP
│   ├── RdpCatalogServiceTests.cs           # Persistência e gestão do catálogo RDP
│   ├── RemoteToolsServiceTests.cs          # Localização do CmRcViewer, mstsc e argumentos
│   ├── SajmpLauncherServiceTests.cs        # Validação de configuração e disparo do SAJ/MP
│   ├── SharePointFaqSyncServiceTests.cs    # Parser XML anti-XXE e sincronização de FAQs SharePoint
│   ├── SoftwareProvisioningServiceTests.cs # Provisionamento de pacotes RSAT/Winget/USMT
│   ├── SubnetNeighborsServiceTests.cs      # Parsing ARP e descoberta de vizinhos de sub-rede
│   ├── SystemPerformanceServiceTests.cs    # Telemetria de desempenho e privilégios
│   ├── TaskbarJumpListServiceTests.cs      # Parsing de --jump-action e IPC via Named Pipe
│   ├── UsmtBackupServiceTests.cs           # Validação de opções e comandos ScanState/LoadState
│   └── ZabbixEnrichmentServiceTests.cs     # Enriquecimento de hosts com dados Zabbix
│
└── Integration/                            # Testes de Integração, Segurança e Governança
    ├── DocsAsCodeTests.cs                  # Barreira Docs as Code (órfãos, links, H1, .env, doc-ref, CLI)
    ├── ProcessShieldTests.cs               # Validação do escudo de proteção (PID atual e títulos "🛠️ Modo")
    ├── SecurityAuditTests.cs               # Varredura SecOps de segredos/PII, .env.example e ACL 600
    └── VersioningTests.cs                  # Validação do versionamento SemVer (VERSION vs csproj)
```

---

## 3. Como Executar os Testes

### Opção 1: Runner Interativo PowerShell (Recomendado)

Apresenta um cabeçalho estilizado com medição de tempo e saída colorida:

```powershell
pwsh -File C:\AmbientesVirtuais\tests\run_all.ps1
```

### Opção 2: Linha de Comando Nativa .NET CLI

Executa a suíte de testes diretamente via SDK do .NET:

```powershell
dotnet test C:\AmbientesVirtuais\tests\AmbientesHub.Tests.csproj
```

### Opção 3: Executar com Saída Detalhada de Cada Teste

```powershell
dotnet test C:\AmbientesVirtuais\tests\AmbientesHub.Tests.csproj --logger "console;verbosity=detailed"
```

---

## 4. Diretrizes para Novos Testes

Ao criar novas implementações no código-fonte em [`AmbientesHub/`](../../AmbientesHub):

1. **Novos Modelos ou Propriedades:** Devem ser cobertos em `tests/Unit/`.
2. **Novos Serviços:** Devem ter validações de exceções e caminhos felizes em `tests/Services/`.
3. **Regras de Encerramento e Escudo:** Qualquer alteração no fechamento de janelas ou proteção de PIDs deve ser validada em `tests/Integration/ProcessShieldTests.cs`.
4. **Governança "Docs as Code":** Ao adicionar arquivos em `Docs/`, módulos em `AmbientesHub/`, variáveis `.env`, flags CLI ou referências `<!-- doc-ref: ... -->`, execute a suíte completa para validar `DocsAsCodeTests.cs`.
