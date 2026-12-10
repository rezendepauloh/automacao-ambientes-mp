# 🏛️ Ambientes Hub — Automação Corporativa & Produtividade Windows

<div align="center">

![.NET](https://img.shields.io/badge/.NET-8.0-512BD4?style=for-the-badge&logo=dotnet&logoColor=white)
![C#](https://img.shields.io/badge/C%23-12.0-239120?style=for-the-badge&logo=csharp&logoColor=white)
![WPF-UI](https://img.shields.io/badge/WPF--UI-4.3+-0078D7?style=for-the-badge&logo=windows&logoColor=white)
![Windows 11](https://img.shields.io/badge/Windows%2011-Fluent%20Mica-0078D4?style=for-the-badge&logo=windows11&logoColor=white)
![xUnit](https://img.shields.io/badge/xUnit-2.7+-blueviolet?style=for-the-badge)
![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%2F%207+-5391FE?style=for-the-badge&logo=powershell&logoColor=white)
![Active Directory](https://img.shields.io/badge/Active%20Directory-LDAP-00599C?style=for-the-badge&logo=microsoft&logoColor=white)
![SCCM](https://img.shields.io/badge/MECM%20%2F%20SCCM-WMI%20%2B%20CMSite-blue?style=for-the-badge)
![PostgreSQL](https://img.shields.io/badge/PostgreSQL-Npgsql%208.0-336791?style=for-the-badge&logo=postgresql&logoColor=white)
![Tests](https://img.shields.io/badge/Testes-100%25%20Passing-brightgreen?style=for-the-badge)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=for-the-badge)

**Central Unificada de Produtividade, Automação de Ambientes de Trabalho, Acesso Remoto Integrado e Saneamento de Recursos.**

[Central de Documentação (Docs)](Docs/README.md) • [Diretrizes de Engenharia (AGENTS.md)](AGENTS.md) • [Suíte de Testes (tests/)](tests/run_all.ps1) • [Manual do Hub Desktop](Docs/guias/guia_ambientes_hub_desktop.md) • [Licença MIT](LICENSE)

</div>

---

## 📋 Sumário Executivo

- [1. Visão Geral](#-1-visão-geral)
- [2. Arquitetura do Sistema](#-2-arquitetura-do-sistema)
- [3. Módulos & Funcionalidades](#-3-módulos--funcionalidades)
  - [3.1 Central de Ambientes Virtuais & Modos de Trabalho](#31-central-de-ambientes-virtuais--modos-de-trabalho)
  - [3.2 Central de Acesso Remoto & Diagnóstico Integrado (AD, SCCM & Rede)](#32-central-de-acesso-remoto--diagnóstico-integrado-ad-sccm--rede)
  - [3.3 Barra de Título com Pesquisa Global Inteligente (PowerToys Style)](#33-barra-de-título-com-pesquisa-global-inteligente-powertoys-style)
  - [3.4 Desprovisionamento & Limpeza de Ativos (AD & SCCM)](#34-desprovisionamento--limpeza-de-ativos-ad--sccm)
  - [3.5 Saneamento de Recursos & Limpeza de Memória (Teams, Navegadores & Explorer Nuclear)](#35-saneamento-de-recursos--limpeza-de-memória-teams-navegadores--explorer-nuclear)
  - [3.6 Inicialização com Windows & Bandeja do Sistema (Tray Icon)](#36-inicialização-com-windows--bandeja-do-sistema-tray-icon)
  - [3.7 Cofre Seguro de Credenciais DPAPI & Configurações (.env)](#37-cofre-seguro-de-credenciais-dpapi--configurações-env)
  - [3.8 Terminal de Logs, Central de Logs & Notificações Toast](#38-terminal-de-logs-central-de-logs--notificações-toast)
  - [3.9 Escudo de Processos & Proteção de Segurança](#39-escudo-de-processos--proteção-de-segurança)
  - [3.10 Backup & Restore USMT, Tweaks de Registro, Rede/Zabbix, Servidores RDP & Print Server](#310-backup--restore-usmt-tweaks-de-registro-redezabbix-servidores-rdp--print-server)
  - [3.11 Central de Chamados (OTRS & CitSmart — PostgreSQL da Bancada)](#311-central-de-chamados-otrs--citsmart--postgresql-da-bancada)
  - [3.12 Central Telefônica OXE & Impressoras PaperCut (PostgreSQL da Bancada)](#312-central-telefônica-oxe--impressoras-papercut-postgresql-da-bancada)
  - [3.13 Central de Documentação Integrada (Markdown, SharePoint OneDrive & HTML Offline)](#313-central-de-documentação-integrada-markdown-sharepoint-onedrive--html-offline)
- [4. Estrutura de Diretórios](#-4-estrutura-de-diretórios)
- [5. Como Executar & Compilar](#-5-como-executar--compilar)
- [6. Suíte de Testes Automatizados (xUnit + Runner ANSI)](#-6-suíte-de-testes-automatizados-xunit--runner-ansi)
- [7. Central de Documentação Técnica](#-7-central-de-documentação-técnica)

---

## 🎯 1. Visão Geral

O **Ambientes Hub** é uma aplicação nativa Windows desenvolvida em **C# (.NET 8)** com interface moderna **WPF-UI (Fluent Design / Mica)**, criada para consolidar e acelerar as atividades operacionais diárias de suporte técnico, administração de ativos e desenvolvimento em ambientes corporativos Windows.

A plataforma unifica em uma única interface responsiva a transição instantânea de perfis de trabalho (com encerramento seguro de distrações e preservação transacional do Office), central profunda de diagnóstico e acesso remoto de computadores (AD, SCCM, ICMP e RDP), rotinas de saneamento de memória e cofre de senhas criptografado por hardware.

---

## 🏛️ 2. Arquitetura do Sistema

O sistema foi arquitetado com base no padrão MVVM/Services desacoplado, garantindo execução assíncrona multithreaded para que a interface permaneça a 60 FPS contínuos durante operações de rede intensivas:

```mermaid
graph TD
    subgraph UI_Layer["Camada de Apresentação (WPF-UI / Mica)"]
        TB["Barra de Título Integrada<br/>(Busca Global PowerToys Style)"]
        NV["Menu Lateral Retrátil Responsivo<br/>(Splitter / Task Manager Style)"]
        VIEWS["Módulos Visuais:<br/>• Ambientes Virtuais<br/>• Acesso Remoto<br/>• Limpeza AD/SCCM<br/>• Saneamento<br/>• Configurações & Cofre"]
        LOGS["Terminal RichText Colorido<br/>(Dispatcher Assíncrono Background)"]
    end

    subgraph Service_Layer["Camada de Serviços C# Nativa (AmbientesHub.Services)"]
        AD_SVC["AdSccmService<br/>(LDAP DirectorySearcher + WMI + CMSite)"]
        REM_SVC["RemoteToolsService<br/>(CmRcViewer + MSTSC)"]
        CLN_SVC["CleanupService<br/>(Shield PID + COM Office + Explorer Nuclear)"]
        ENV_SVC["EnvironmentLauncherService<br/>(Process Start + Browser Tab Orchestration)"]
        FLD_SVC["FolderLauncherService<br/>(Explorer Args Grouping)"]
        CRD_SVC["CredentialService<br/>(Windows DPAPI C# Nativo)"]
        CFG_SVC["ConfigService<br/>(Parser .env / Defaults)"]
        LOG_SVC["AppLoggerService<br/>(Thread-Safe Rolling Log)"]
    end

    subgraph External_Systems["Infraestrutura & Domínio Corporativo"]
        AD["Active Directory (LDAP)<br/>(servidor.dominio)"]
        SCCM["Microsoft Configuration Manager (MECM)<br/>(servidor.dominio)"]
        HOSTS["Estações de Trabalho & Servidores<br/>(Ping ICMP / Porta 3389 RDP / CmRcViewer)"]
        WIN_SEC["Windows Data Protection API (DPAPI)<br/>(Chaves atreladas à sessão do usuário)"]
    end

    UI_Layer --> Service_Layer
    AD_SVC --> AD
    AD_SVC --> SCCM
    AD_SVC --> HOSTS
    REM_SVC --> HOSTS
    CRD_SVC --> WIN_SEC
    CLN_SVC --> LOG_SVC
```

---

## 🚀 3. Módulos & Funcionalidades

### 3.1 Central de Ambientes Virtuais & Modos de Trabalho

- **Modo Chamados:** Prepara o ambiente para atendimento e esteira de TI (SIMP, OTRS/CitSmart, planilhas corporativas, Teams e WhatsApp).
- **Modo Contratos:** Foco operacional na fiscalização de contratos, garantias SAJ e pastas de fornecedores.
- **Modo Impressoras:** Abertura do portal PaperCut MF, inventário de multifuncionais e relatórios de bilhetagem.
- **Modo PXE:** Carrega pastas de imagens WIM, scripts de bancada e ferramentas para formatação rápida.
- **Modo Estudo / Foco:** Ambiente blindado livre de distrações, com supressão de notificações e ferramentas de aprendizado.

### 3.2 Central de Acesso Remoto & Diagnóstico Integrado (AD, SCCM & Rede)

- **Pesquisa Ampla e Flexível:** Localiza ativos por parte do nome (ex: `80600`), nome completo (`DOMINIO-80600`), usuário conectado (`usuario.sobrenome`) ou endereço MAC.
- **Triangulação Completa em Tempo Real:**
  - **Sessão & Usuário:** Usuário logado ativamente (`CurrentLogonUser`), usuário primário cadastrado no SCCM, IP com medição de latência em milissegundos.
  - **Active Directory:** Sistema operacional, data de criação da conta de computador e Unidade Organizacional (OU) completa.
  - **Configuration Manager:** Status do agente do cliente (Ativo/Inativo), MAC Address, ResourceID e GUID SMSID.
- **Ações Rápidas de Conexão com 1 Clique:**
  - **Acessar CmRcViewer:** Conexão nativa do Configuration Manager Remote Control Viewer com fallback gracioso.
  - **Acessar RDP:** Disparo imediato do Cliente de Área de Trabalho Remota Oficial do Windows (`mstsc /v:HOST`).
  - **Botões de Cópia com 1 Clique:** Cópia rápida para o clipboard de Nome, Usuário, IP e MAC.

### 3.3 Barra de Título com Pesquisa Global Inteligente (PowerToys Style)

- **Roteamento Global Centralizado:** Integrada no cabeçalho não-cliente da janela com hit-testing nativo (`HTCLIENT`).
- **Navegação por Comandos:** Digitar termos de módulos (`chamados`, `saneamento`, `configurações`, `ad`) navega imediatamente para a aba correspondente.
- **Busca Global Direta:** Digitar o número ou nome de uma máquina ou usuário dispara automaticamente a pesquisa de diagnóstico na aba de Acesso Remoto.

### 3.4 Desprovisionamento & Limpeza de Ativos (AD & SCCM)

- **Exclusão Transacional de Máquinas:** Remove com segurança o objeto de computador no Active Directory (`DeleteTree`) e no banco de dados do Configuration Manager (via WMI nativo ou provedor CMSite).
- **Caixa de Confirmação Crítica:** Exige confirmação explícita do operador antes de qualquer remoção de ativo do parque.

### 3.5 Saneamento de Recursos & Limpeza de Memória (Teams, Navegadores & Explorer Nuclear)

- **Encerramento Transacional do Office (COM):** Inspeciona ativamente Excel e Word via COM API, salva planilhas e documentos alterados antes de finalizar, liberando ponteiros COM (`Marshal.ReleaseComObject`).
- **Limpeza de Caches Pesados:** Encerra instâncias de navegadores (Edge, Chrome, Firefox) e o Microsoft Teams.
- **Supressão de Telemetria:** Neutraliza processos de coleta de métricas em segundo plano (`CompatTelRunner`).
- **Modo Nuclear do Explorer:** Encerramento seguro do `explorer.exe`, expurgo de cache de ícones/miniaturas bloqueados e reinício limpo do shell do Windows em C# nativo.

### 3.6 Inicialização com Windows, Bandeja do Sistema (Tray Icon) & Notificações Toast

- **Boot & Logon Automático:** Opção ativada diretamente no painel de configurações para iniciar o Ambientes Hub junto com o Windows via registro (`HKCU\...\Run`).
- **Atalho no Menu Iniciar:** Criação/remoção com um clique do atalho `.lnk` com ícone oficial na lista de programas do usuário (`Environment.SpecialFolder.Programs`).
- **Menu de Contexto Produtivo na Bandeja (Tray):** Submenus para alternância de modos de trabalho, saneamento rápido de RAM, controle completo da Bancada Docker (Start/Stop/Rebuild/Browser/Status/Pasta), conexões RDP/SCCM inteligentes com leitura do Clipboard, acesso direto aos logs e alternância entre Modo Comum e Modo Administrador (com badge indicativo no cabeçalho da janela).
- **Notificações Toast do Windows:** Alertas nativos ao lado do relógio ao finalizar tarefas demoradas (USMT, Manutenção Remota, Perfis, Analisador, Provisionamento de Softwares, AD/SCCM, Tweaks de Registro e tarefas da Bancada Docker).

### 3.7 Cofre Seguro de Credenciais DPAPI & Configurações (.env)

- **Criptografia DPAPI de Alta Segurança:** Senhas criptografadas usando a API de Proteção de Dados do Windows (`DataProtectionScope.CurrentUser`), garantindo que o cofre só possa ser lido na sessão do próprio operador.
- **Zero Credenciais Hardcoded:** Todas as chaves, caminhos de relatórios (`DEVICE_REPORTS_DIR`, `CHAMADOS_REPORTS_DIR`), URLs da Bancada (`URL_BANCADA_LOCAL`, `BANCADA_API_URL` — inclusive apontando para host remoto via [Guia de Migração WSL Remoto](Docs/guias/migracao_wsl_remoto.md)), conexão PostgreSQL (`BANCADA_DB_*`) e nomes administrativos são gerenciados pelo arquivo `.env` local (com `.env.example` versionado para referência), incluindo botões de reset para valores recomendados dinâmicos, configuração automática de `USMT_PATH` e painel com **Informações desta Máquina** (Hostname, IPv4 local, Usuário e Sistema Operacional).

### 3.8 Terminal de Logs, Central de Logs & Notificações Toast

- **Colorização Sintática Automática:** Destaque em tempo real de mensagens de sucesso (Emerald 400), erros/falhas (Red 400), avisos (Amber 400) e etapas de progresso (Sky 400).
- **Central de Logs Integrada (`app.log`):** Aba dedicada com filtros por severidade (`[INFO]`, `[WARNING]`, `[DANGER]`, `[SUCCESS]`), busca textual em tempo real e rolagem automática.

### 3.9 Escudo de Processos & Proteção de Segurança

- **Imunidade de PIDs:** O próprio processo do `AmbientesHub` e seu processo-pai (terminal/launcher) são imunes a encerramento nas rotinas de limpeza.
- **Escudo por Título `"🛠️ Modo"`:** Qualquer janela ou aplicativo ativo pertencente a um modo de trabalho ativo é preservado contra encerramentos acidentais.
- **Hardening SecOps:** Validação whitelist + *fail-closed* em `InputValidator`, `ProcessStartInfo.ArgumentList` e ACL 600 em arquivos sensíveis.

### 3.10 Backup & Restore USMT, Tweaks de Registro e Bancada Docker

- **Backup & Restore de Perfis (Windows USMT):** Execução local ou remota (`ScanState` / `LoadState`) com seleção granular de usuários por checkbox, **zero exclusão de perfis**, suporte a criptografia opcional e download/configuração automática do recurso USMT do Windows ADK.
- **Otimizações de Registro (Tweaks & Rollback):** Ajustes cirúrgicos no Windows Registry com backup `.reg` automático pré-gravação e reversão em 1 clique.
- **Bancada Docker (WSL):** Inicialização, parada, reconstrução (`build --no-cache`) e streaming contínuo desbufferizado (`PYTHONUNBUFFERED=1`) dos logs do Streamlit.

### 3.11 Central de Chamados (OTRS & CitSmart — PostgreSQL da Bancada)

- **Conexão Direta Segura (`Npgsql`):** Integra-se diretamente ao banco PostgreSQL do container Docker da Bancada (`127.0.0.1:5432`) utilizando consultas SQL parametrizadas e credenciais isoladas no `.env` (`BANCADA_DB_HOST`, `BANCADA_DB_PORT`, `BANCADA_DB_NAME`, `BANCADA_DB_USER`, `BANCADA_DB_PASSWORD`) em modo *fail-closed*.
- **KPIs & Filtros Dinâmicos em Cascata:** Exibe contadores (`Total no Banco`, `Abertos`, `Base OTRS`, `Base CitSmart`), paginação (10 chamados por página), busca textual, filtro por Base, Status, **Tags** e **Localidade Física com seleção múltipla** (as opções de Tags e Localidades se ajustam dinamicamente aos filtros ativos).
- **Visualização, Edição & Comentários:** Modal de detalhes abre em modo somente leitura com datas em padrão `dd/MM/yyyy HH:mm:ss`, botão **Habilitar Edição** para atualizar `status`, `hostname`, `tag`, `cidade_predio`, `unidade`, `localidade_fisica`, `descricao` e `andamento` (gravando `tag_manual = 1` e `dados_manuais = 1` para proteger contra sobrescrita do orquestrador), além de carregar separadamente o histórico da tabela `comentarios`.
- **Ações Rápidas & Relatório HTML/PDF Responsivo:** Permite abrir o chamado ou portais no Firefox, enviar o `Hostname` direto para o **Acesso Remoto**, abrir a pasta de saída (`CHAMADOS_REPORTS_DIR`, padrão `%USERPROFILE%\ChamadosReports`) e exportar um relatório HTML único responsivo (ideal para envio via WhatsApp/celular e impressão em PDF), com accordions interativos, busca rápida, marcação de concluídos (`localStorage`), destaque de localidade e todos os comentários incluídos.

### 3.12 Central Telefônica OXE & Impressoras PaperCut (PostgreSQL da Bancada)

- **Menu Lateral estilo PowerToys:** Os módulos são organizados em grupos dropdown expansíveis/recolhíveis (**Acesso Remoto & AD**, **Máquina Local & Auditoria**, **Scripts & Migração** e **Bancada Streamlit**), mantendo compatibilidade total com a busca global e o Tray Icon.
- **Telefonia OXE (`central_telefonica`):** Consulta todos os ramais com KPIs (`Total`, `Com Nome/Usuário`, `Com IP/MAC`), paginação (15 por página), busca textual, 5 filtros combináveis (`Categoria do Dispositivo`, `Tipo de Estação`, `Grupo de Captura`, `Categoria Rede Pública`, `Função/Role`), 4 checkboxes (`Com/Sem MAC` e `Com/Sem IP`), modal de detalhes em 6 `Expander`s com dicionário JSON colorido e botão **Abrir Site OXE** (`URL_OXE`).
- **Impressoras PaperCut (`impressoras`):** Consulta todas as impressoras/dispositivos com KPIs (`Total`, `OK/Online`, `Com Alerta/Erro`, `Total de Páginas`), paginação (15 por página), filtros por `Tipo`, `Status`, `Servidor` e `Localização`, botões **Abrir Admin PaperCut** (`URL_PAPERCUT`) e **Abrir IP Web**, além de modal de detalhes com `Expander`s e JSON colorido para `detalhes_extra`.

### 3.13 Central de Documentação Integrada (Markdown, SharePoint OneDrive & HTML Offline)

- **Leitor Markdown Nativo WPF (`DocumentationService` + `MarkdownFlowDocumentBuilder` + `DocumentationView`):** Renderiza diretamente no Hub todos os guias técnicos de `Docs/` e, quando configurado no `.env` (`SHAREPOINT_FAQS_DIR`), os tutoriais corporativos em `Manuais Markdown\` sincronizados pelo OneDrive, com modo leitura retrátil, busca por título/conteúdo, filtros de origem/categoria, histórico (`◀` / `▶`), zoom tipográfico e botão **📋 Copiar** em blocos de código.
- **Mídia Sob Demanda (OneDrive Files On-Demand):** Imagens locais são carregadas apenas ao abrir o tutorial correspondente e vídeos `.mp4` contam com **player nativo embutido sob demanda (`MediaElement`)** + botão externo — sem baixar gigabytes de mídia antecipadamente.
- **Sincronização SharePoint (`SharePointFaqSyncService`) & Exportação para Campo:** Botão **☁️ Sincronizar** (via Firefox autenticado, com parser XML anti-XXE — ver [Guia de Sincronização SharePoint](Docs/guias/guia_sincronizacao_faqs_sharepoint.md)) e botão **📦 Exportar HTML** que gera um manual HTML5 responsivo (com menu lateral de títulos ocultável, lightbox de imagens em Base64 e links diretos do SharePoint para vídeos via `SHAREPOINT_FAQS_WEB_URL`).

---

## 🗂️ 4. Estrutura de Diretórios

```text
AmbientesVirtuais/
├── AmbientesHub/                             # Aplicação Desktop Principal (C# .NET 8 WPF-UI)
│   ├── AmbientesHub.csproj                   # Configurações do projeto e dependências NuGet
│   ├── App.xaml / App.xaml.cs                # Inicializador da aplicação e recursos visuais Fluent
│   ├── MainWindow.xaml / .xaml.cs            # Janela principal com Mica, Splitter, TitleBar e Abas
│   │
│   ├── Assets/                               # Ícones e logotipos vetoriais do sistema
│   │   ├── app.ico                           # Ícone oficial de alta resolução
│   │   └── app.svg                           # Versão vetorial
│   │
│   ├── Controls/                             # Controles customizados WPF / WinForms
│   │   └── EmbeddedRdpHost.cs                # Host embutido ActiveX RDP (MsTscAx)
│   │
│   ├── Models/                               # Modelos de dados e contratos
│   │   ├── AdUserDetails.cs                  # Ficha completa de usuário no Active Directory
│   │   ├── BancadaModels.cs                  # Modelos da Bancada e Diagnóstico/Perfis Remotos
│   │   ├── ChamadoItem.cs                    # Modelos de Chamados, KPIs e Comentários (PostgreSQL)
│   │   ├── CleanupOptions.cs                 # Opções e perfis de saneamento de processos
│   │   ├── CronScheduleItem.cs               # Agendamentos e histórico de execuções Cron da Bancada
│   │   ├── DocEntryItem.cs                   # Metadados de documentos Markdown e FAQs do SharePoint
│   │   ├── EnvironmentModeItem.cs            # Definição de modos de trabalho e recursos associados
│   │   ├── ImpressoraItem.cs                 # Modelos de Impressoras PaperCut (PostgreSQL)
│   │   ├── MachineDetails.cs                 # Ficha completa da máquina (AD, SCCM, IP, Status)
│   │   ├── NetworkPathModels.cs              # Caminhos de rede, atalhos UNC e favoritos
│   │   ├── OxeRamalItem.cs                   # Modelos de Ramais da Central Telefônica OXE (PostgreSQL)
│   │   ├── PerformanceAuditModels.cs         # Relatórios e opções de auditoria de sistema
│   │   ├── PrinterMigrationModels.cs         # Contratos de migração de impressoras e portas TCP/IP
│   │   ├── RdpServerModels.cs                # Catálogo de servidores RDP e proxy Segura
│   │   ├── RegistryTweakItem.cs              # Definição e status de tweaks do Registro
│   │   ├── SoftwarePackageItem.cs            # Catálogo de provisionamento de softwares/USMT
│   │   ├── SubnetNeighborsModels.cs          # Vizinhos de sub-rede (ARP, ICMP, DNS e Zabbix)
│   │   ├── UsefulLinkItem.cs                 # Modelo de atalho da aba Links Úteis do SharePoint
│   │   └── UsmtBackupModels.cs               # Opções e resultados de Backup/Restore USMT
│   │
│   ├── Services/                             # Camada de serviços autônomos em C#
│   │   ├── AdSccmService.cs                  # Conexão híbrida AD LDAP + SCCM WMI/CMSite + Ping
│   │   ├── AppLoggerService.cs               # Sistema de logs com rotação e stream em tempo real
│   │   ├── BancadaApiClient.cs               # Cliente HTTP para API REST da Bancada (local/remota)
│   │   ├── BancadaChamadosService.cs         # Consultas/edição Npgsql no PostgreSQL da Bancada
│   │   ├── BancadaCronService.cs             # Gestão de tarefas agendadas Cron via API da Bancada
│   │   ├── BancadaDockerService.cs           # Controle Docker/WSL com stream desbufferizado
│   │   ├── BancadaImpressorasService.cs      # Consultas Npgsql de impressoras PaperCut
│   │   ├── BancadaOxeService.cs              # Consultas Npgsql de ramais da Central OXE
│   │   ├── BrowserLauncherService.cs         # Orquestração segura de Firefox e WhatsApp PWA
│   │   ├── CleanupService.cs                 # Saneamento de memória, COM Office e Explorer Nuclear
│   │   ├── ClipboardHelper.cs                # Utilitário com retry para a Área de Transferência
│   │   ├── ComHelper.cs                      # Interoperabilidade COM segura (Office / Marshal)
│   │   ├── ConfigService.cs                  # Parser .env, merge seguro de chaves e ACL 600
│   │   ├── CredentialService.cs              # Gerador e validador nativo de cofre DPAPI
│   │   ├── DeviceAnalyzerService.cs          # Inventário completo de hardware e sistema
│   │   ├── DeviceReportExportService.cs      # Exportação de relatórios de inventário (HTML/CSV)
│   │   ├── DocumentationService.cs           # Descoberta segura, busca e leitura de guias Markdown
│   │   ├── UsefulLinksService.cs             # Catálogo de Links Úteis do SharePoint e abertura no Firefox
│   │   ├── EnvironmentLauncherService.cs     # Inicializador de modos de trabalho
│   │   ├── FolderLauncherService.cs          # Disparador agrupado de diretórios do Windows
│   │   ├── HardwareMappings.cs               # Dicionários de modelos, monitores, discos e JEDEC
│   │   ├── InputValidator.cs                 # Whitelists estritas e proteção fail-closed
│   │   ├── MarkdownFlowDocumentBuilder.cs    # Renderizador nativo Markdown para WPF FlowDocument
│   │   ├── NetworkPathService.cs             # Validação e abertura segura de caminhos de rede/UNC
│   │   ├── PrinterMigrationService.cs        # Automação de migração de impressoras e PaperCut
│   │   ├── RdpCatalogService.cs              # Persistência e gestão do catálogo de servidores RDP
│   │   ├── RegistryOptimizerService.cs       # Tweaks de registro com backup .reg e rollback
│   │   ├── RemoteMaintenanceService.cs       # Limpeza remota de disco e caches Windows
│   │   ├── RemoteManagementHelper.cs         # WMI, DCOM, StdRegProv, Win32_Process e SMB
│   │   ├── RemoteToolsService.cs             # Orquestrador do CmRcViewer e RDP Oficial (mstsc)
│   │   ├── RemoteUserProfileService.cs       # Auditoria e gerenciamento de perfis remotos
│   │   ├── SajmpLauncherService.cs           # Inicialização automatizada do SAJ/MP
│   │   ├── SharePointFaqSyncService.cs       # Sincronização de FAQs SharePoint (anti-XXE)
│   │   ├── SoftwareProvisioningService.cs    # Provisionamento RSAT, SCCM, Winget, MSI e USMT
│   │   ├── StartupService.cs                 # Registro HKCU Run e atalho no Menu Iniciar
│   │   ├── SubnetNeighborsService.cs         # Mapeamento de vizinhos de sub-rede e coleta ARP
│   │   ├── SystemPerformanceService.cs       # Telemetria de CPU/RAM e detecção de privilégios
│   │   ├── TaskbarJumpListService.cs         # JumpList da barra de tarefas e IPC via Named Pipe
│   │   ├── TrayIconService.cs                # Bandeja do sistema, menu produtivo e toasts Win32
│   │   ├── UsmtBackupService.cs              # Backup/Restore USMT local/remoto e setup ADK
│   │   ├── WindowPlacementService.cs         # Persistência de posição e estado das janelas
│   │   └── ZabbixEnrichmentService.cs        # Enriquecimento de hosts com dados de monitoramento Zabbix
│   │
│   ├── Views/                                # Janelas de diálogo, painéis e módulos visuais
│   │   ├── CredentialDialog.xaml             # Formulário Fluent para criação segura de credenciais
│   │   ├── DocumentationView.xaml            # Central de Documentação Markdown e exportação HTML
│   │   ├── UsefulLinksView.xaml              # Aba Links Úteis com cards Fluent e abertura em nova aba no Firefox
│   │   ├── NetworkPathView.xaml              # Gestão de caminhos de rede e favoritos UNC
│   │   ├── PrinterMigrationView.xaml         # Painel de migração de impressoras e Print Server
│   │   ├── RdpServersView.xaml               # Catálogo de servidores RDP e conexões embutidas
│   │   ├── SubnetNeighborsView.xaml          # Mapeamento visual de vizinhos de sub-rede
│   │   └── ZabbixMonitorView.xaml            # Painel integrado de monitoramento Zabbix
│   │
│   └── logs/                                 # Logs operacionais da aplicação
│       └── app.log                           # Histórico de execuções com timestamp
│
├── tests/                                    # Suíte Unificada de Testes Automatizados (xUnit)
│   ├── AmbientesHub.Tests.csproj             # Projeto de testes .NET 8 referenciando AmbientesHub
│   ├── run_all.ps1                           # Script runner interativo com banner ANSI e medição
│   ├── Helpers/                              # Utilitários de suporte aos testes (RepoLocator)
│   ├── Unit/                                 # Testes unitários (Models, Config, Logger, DPAPI, Mappings)
│   ├── Services/                             # Testes de serviços (AD/SCCM, Bancada, Docs, RDP, Rede, USMT)
│   └── Integration/                          # Testes de integração (Escudo PID, SecOps, Docs as Code)
│
├── Credenciais/                              # Diretório dos cofres DPAPI protegidos (ignorado no git)
│   ├── cred_admin.xml                        # Credencial do administrador local
│   └── cred_admin_ad.xml                     # Credencial do administrador do domínio
│
├── Docs/                                     # Central Unificada de Documentação Técnica
│   ├── README.md                             # Índice central e navegação da documentação
│   ├── arquitetura/                          # Decisões de arquitetura de software e COM
│   ├── guias/                                # Manuais do Hub, testes e operação de rotinas
│   └── issues/                               # Checklist de homologação e validações
│
├── AGENTS.md                                 # Diretrizes mandatórias para agentes de IA e engenharia
├── .env.example                              # Modelo seguro de variáveis de ambiente do sistema
└── README.md                                 # Este arquivo
```

---

## 📦 5. Como Executar & Compilar

### Pré-requisitos

- **Sistema Operacional:** Windows 10 (Build 19041+) ou Windows 11.
- **Ambiente de Desenvolvimento:** [.NET 8.0 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) instalado.
- **Permissões:** Executar com usuário padrão ou administrador para rotinas de sistema.

### 1. Clonar o Repositório e Configurar o `.env`

```powershell
# 1. Clonar o projeto do GitHub
git clone https://github.com/rezendepauloh/automacao-ambientes-mp.git C:\AmbientesVirtuais
cd C:\AmbientesVirtuais

# 2. Criar seu arquivo de configuração local a partir do modelo
Copy-Item .env.example AmbientesHub\.env

# 3. Restaurar dependências NuGet do .NET 8
dotnet restore .\AmbientesHub\AmbientesHub.csproj
```

> **Dica:** Abra `AmbientesHub\.env` (ou use a aba **Configurações & Credenciais** dentro do próprio app com os botões de preenchimento padrão) para informar seus dados locais. Nunca versione o `.env`.

### 2. Executar Diretamente (Modo Desenvolvimento)

```powershell
dotnet run --project C:\AmbientesVirtuais\AmbientesHub\AmbientesHub.csproj
```

### 3. Compilar e Publicar Executável (`.exe`) para Uso Diário

#### Opção A: Executável Leve (Recomendado para máquinas com .NET 8 instalado)

```powershell
dotnet publish C:\AmbientesVirtuais\AmbientesHub\AmbientesHub.csproj -c Release -r win-x64 --self-contained false -o C:\AmbientesVirtuais\AmbientesHub\bin\Publish
```

Se o `AmbientesHub` estiver aberto, encerre o processo antes de publicar para evitar bloqueio de arquivo:

```powershell
Stop-Process -Name AmbientesHub -Force -ErrorAction SilentlyContinue
dotnet publish C:\AmbientesVirtuais\AmbientesHub\AmbientesHub.csproj -c Release -r win-x64 --self-contained false -o C:\AmbientesVirtuais\AmbientesHub\bin\Publish
```

Para executar após publicar:

```powershell
Start-Process "C:\AmbientesVirtuais\AmbientesHub\bin\Publish\AmbientesHub.exe"
```

#### Opção B: Executável Autocontido e Portátil (Roda em qualquer PC sem .NET instalado)

```powershell
dotnet publish C:\AmbientesVirtuais\AmbientesHub\AmbientesHub.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o C:\AmbientesVirtuais\AmbientesHub\bin\Portatil
```

_Binário pronto em: `C:\AmbientesVirtuais\AmbientesHub\bin\Portatil\AmbientesHub.exe`._

### 4. Flags de Linha de Comando (CLI)

- `--jump-action=<acao>`: Encaminha uma ação rápida da JumpList da barra de tarefas (via Named Pipe IPC) para a instância já em execução do `AmbientesHub` e encerra o processo auxiliar imediatamente.

---

## 🧪 6. Suíte de Testes Automatizados (xUnit + Runner ANSI)

O repositório conta com política de integridade contínua: **qualquer modificação no código-fonte exige 100% de sucesso na suíte de testes (0 falhas, 0 erros)**, incluindo auditoria SecOps (`SecurityAuditTests`) e governança de documentação (`DocsAsCodeTests`).

### Executar via Runner Interativo (Recomendado)

Apresenta banner visual com cronômetro de precisão e relatório formatado:

```powershell
pwsh -File C:\AmbientesVirtuais\tests\run_all.ps1
```

### Executar via .NET CLI Nativa

```powershell
dotnet test C:\AmbientesVirtuais\tests\AmbientesHub.Tests.csproj
```

---

## 📚 7. Central de Documentação Técnica

Para guias aprofundados, diagramas conceituais e detalhamento de cada rotina técnica, consulte:

- **[Índice Central de Documentação (Docs/README.md)](Docs/README.md)**
- **[Arquitetura de Segurança & Hardening (SecOps)](Docs/arquitetura/seguranca_hardening.md)**
- **[Arquitetura do Hub Desktop (WinUI 3 / WPF-UI)](Docs/arquitetura/hub_winui3_arquitetura.md)**
- **[Análise Arquitetural: C# Nativo vs PowerShell](Docs/arquitetura/analise_arquitetural_powershell_vs_csharp.md)**
- **[Ciclo de Vida de Processos & Segurança COM do Office](Docs/arquitetura/ciclo_de_vida_e_seguranca_processos.md)**
- **[Guia Operacional do Ambientes Hub Desktop](Docs/guias/guia_ambientes_hub_desktop.md)**
- **[Manual da Suíte de Testes Automatizados](Docs/guias/suite_testes_automatizados.md)**
- **[Guia de Execução e Uso](Docs/guias/guia_execucao_e_uso.md)**
- **[Catálogo de Funções e Serviços C#](Docs/guias/catalogo_funcoes_biblioteca.md)**
- **[Preparação do Ambiente .NET 8](Docs/guias/preparacao_ambiente_dotnet.md)**
- **[Guia de Migração de Impressoras (Print Server & PaperCut)](Docs/guias/guia_migracao_impressoras_print_server.md)**
- **[Guia de Sincronização de FAQs SharePoint](Docs/guias/guia_sincronizacao_faqs_sharepoint.md)**
- **[Guia de Migração WSL Remoto](Docs/guias/migracao_wsl_remoto.md)**
- **[Checklist de Homologação: Acesso Remoto e Ambientes](Docs/issues/pendencias_testes_acesso_remoto_e_ambientes.md)**
- **[Diretrizes de Engenharia para Agentes (AGENTS.md)](AGENTS.md)**
