# 📚 Documentação Técnica — Ambientes Virtuais & Automações Corporativas

> **Central unificada de documentação de engenharia, arquitetura, manuais operacionais e guias práticos do repositório de automação de ambientes de trabalho no Windows.**  
> Rotinas de limpeza de memória, encerramento transacional seguro do Office via COM, supressão de telemetria, orquestração de navegadores e manipulação de janelas.

---

## 🗂️ Estrutura e Mapa de Navegação da Documentação

```text
Docs/
├── README.md                                         # Este índice central unificado
│
├── 🏛️ arquitetura/                                   # Decisões fundamentais de engenharia e modelagem
│   ├── analise_arquitetural_powershell_vs_csharp.md  # Comparativo técnico detalhado de performance e manutenção
│   ├── ciclo_de_vida_e_seguranca_processos.md        # Lógica de escudos de proteção (PID/Título) e COM Office
│   ├── hub_winui3_arquitetura.md                     # Arquitetura do Hub Desktop WinUI 3 + C# (Remoto, Ambientes e AD)
│   └── seguranca_hardening.md                        # Arquitetura SecOps: whitelists, fail-closed, DPAPI e ACLs
│
├── 📖 guias/                                         # Manuais práticos de operação e engenharia C#
│   ├── guia_ambientes_hub_desktop.md                 # Manual completo do aplicativo desktop AmbientesHub
│   ├── suite_testes_automatizados.md                 # Manual da suíte de testes automatizados xUnit e runner
│   ├── guia_execucao_e_uso.md                        # Guia de execução e compilação dos serviços C#
│   ├── catalogo_funcoes_biblioteca.md                # Catálogo técnico dos serviços C# (AmbientesHub.Services)
│   ├── preparacao_ambiente_dotnet.md                 # Instalação do .NET 8 SDK e configuração de build
│   ├── guia_migracao_impressoras_print_server.md     # Passo a passo: Print Server + PaperCut Port
│   ├── guia_sincronizacao_faqs_sharepoint.md         # Sincronização de FAQs do SharePoint e exportação HTML
│   └── migracao_wsl_remoto.md                        # Migração da Bancada WSL (Streamlit + API) para host remoto
│
└── 🚨 issues/                                        # Pendências e homologações
    └── pendencias_testes_acesso_remoto_e_ambientes.md# Checklist de validação humana para Acesso Remoto e Modos
```

---

## 🚀 Acessos Rápidos Mais Utilizados

### 1. Operação Técnica Diária & Testes

- **Suíte de Testes Automatizados (xUnit):** [Guia da Suíte de Testes](guias/suite_testes_automatizados.md)
- **Manual do Ambientes Hub Desktop:** [Guia do Aplicativo](guias/guia_ambientes_hub_desktop.md)
- **Sincronização dos FAQs do SharePoint:** [Guia de Sincronização SharePoint](guias/guia_sincronizacao_faqs_sharepoint.md)
- **Guia de Compilação & Uso dos Serviços C#:** [Guia de Execução e Uso](guias/guia_execucao_e_uso.md)
- **Catálogo dos Serviços C#:** [Catálogo de Serviços Nativos](guias/catalogo_funcoes_biblioteca.md)

### 2. Engenharia e Arquitetura de Software

- **Arquitetura de Segurança & Hardening (SecOps):** [Segurança e Hardening](arquitetura/seguranca_hardening.md)
- **PowerShell vs C# (.NET AOT) para performance:** [Análise Arquitetural](arquitetura/analise_arquitetural_powershell_vs_csharp.md)

### 3. Integração PostgreSQL da Bancada (Docker / WSL)

- **Serviços Npgsql (`AmbientesHub/Services/`):** `BancadaChamadosService` (chamados OTRS/CitSmart, comentários e flags `tag_manual`/`dados_manuais`), `BancadaOxeService` (ramais da `central_telefonica`) e `BancadaImpressorasService` (dispositivos `impressoras` PaperCut).
- **Segurança & Configuração:** Credenciais isoladas no `.env` (`BANCADA_DB_*`), consultas SQL parametrizadas e URLs de portais (`URL_OTRS`, `URL_CITSMART`, `URL_OXE`, `URL_PAPERCUT`) validadas via `InputValidator.IsSafeHttpUrl`.
- **Mecanismos de segurança e encerramento COM:** [Ciclo de Vida e Segurança de Processos](arquitetura/ciclo_de_vida_e_seguranca_processos.md)
- **Migração da Bancada WSL (Streamlit + API) para host remoto:** [Guia de Migração WSL Remoto](guias/migracao_wsl_remoto.md)
