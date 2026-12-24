🌐 **Language / Idioma:** **English** | [Português (PT-BR)](README.pt-BR.md)

# 📚 Technical Documentation — Bancada STI System

> **Unified hub for engineering documentation, architecture, operational manuals, and practical system guides.**  
> Integrated platform for Ticket Pipeline, AI Triage, Workbench & Asset Management, Corporate On-Call Schedules, and Remote Automation for the **Information Technology Department of the Public Prosecutor's Office of Mato Grosso do Sul (MPMS)**.

---

## 🗂️ Documentation Structure and Navigation Map

```text
Docs/
├── README.md                                            # This unified central index
│
├── 🏛️ arquitetura/                                      # Core engineering and modeling decisions
│   ├── dossie_arquitetura_sistema.md                    # Global context dossier of the Bancada STI ecosystem
│   ├── modelagem_banco_de_dados_hibrido.md              # Hybrid DAO layer (PostgreSQL and SQLite), schemas, and pools
│   ├── pipeline_ia_classificacao_tags.md                # spaCy batch, champion LinearSVC model, and GridSearchCV routine
│   ├── seguranca_criptografia_e_cofre.md                # Fernet symmetric encryption, vault, and graceful fallback
│   ├── automacao_remota_powershell_e_wmi.md             # bancada:// protocol, UTF-8 BOM scripts, and SCCM/WMI
│   ├── api_rest_integracao.md                           # Isolated ASGI REST API (AmbientesHub / RedHat / OpenAPI)
│   └── enriquecimento_chamados_e_notificacoes.md        # Cascade enrichment (AD/SCCM/DNS), services, and syncs
│
├── 📖 guias/                                            # Practical operation, installation, and utility manuals
│   ├── instalacao_e_deploy_docker.md                    # Docker Compose deploy, WSL->WSL, and network troubleshooting
│   ├── esteira_chamados_e_scrapers.md                   # Orchestrator, OTRS Fast with retry, CitSmart, and scrapers
│   ├── gestao_bancada_redistribuicao_termos.md          # Workstations, incremental donations, DMP deliveries, and OTRS HTML
│   ├── agendador_cron_daemon_e_tarefas.md               # BancadaCronDaemon, 18 default tasks, and domain locks
│   ├── central_telefonica_oxe_e_ramais.md               # Alcatel OXE exchange, available numbers, and official ranges
│   ├── manuais_markdown_e_faqs.md                       # SharePoint Markdown manuals, media, and HTML export
│   ├── manutencao_e_limpeza_banco.md                    # Cleanup of automated tickets, support tables, and NaNs
│   ├── migracao_dados_e_correcao_datas.md               # SQLite -> Postgres migrations, ISO dates, and manual units
│   └── conversao_arquivos_e_validacao.md                # PDF->PNG converter, FullCalendar JSON validator, and benchmarks
│
├── 🧪 testes/                                           # Automated test suite and integrity
│   └── suite_de_testes_automatizados.md                 # Manual for run_all.py runner, portability, and Docs as Code
│
└── 🚨 issues/                                           # Roadmap, pending items, and improvements registry
    ├── backlog_e_historico_de_issues.md                 # Recent delivery history and future roadmap
    └── historico_sprints_legadas.md                     # Detailed record of previous sprint deliveries (#1 to #12)
```

---

## 🚀 Most Frequently Used Quick Links

### 1. Daily Technical Operations
- **How to run the ticket pipeline and scrapers:** [Ticket Pipeline & Scrapers Guide](guias/esteira_chamados_e_scrapers.md)
- **How to generate reports, DMP deliveries, and OTRS terms:** [Workbench Management & Redistribution Guide](guias/gestao_bancada_redistribuicao_termos.md)
- **How to configure periodic background routines (18 tasks):** [Cron Daemon Guide](guias/agendador_cron_daemon_e_tarefas.md)
- **How to query available extensions and official ranges in OXE:** [OXE Telephony Exchange and Extensions Guide](guias/central_telefonica_oxe_e_ramais.md)
- **How to manage Markdown manuals and export standalone HTML:** [Markdown Manuals and FAQs Guide](guias/manuais_markdown_e_faqs.md)
- **How to convert PDF attachments to PNG and validate JSONs:** [Utilities and Conversion Guide](guias/conversao_arquivos_e_validacao.md)

### 2. Software Engineering & Architecture
- **Macro vision and technical system decisions:** [Global Architecture Dossier](arquitetura/dossie_arquitetura_sistema.md)
- **How the hybrid database layer (PostgreSQL/SQLite) works:** [Database Modeling](arquitetura/modelagem_banco_de_dados_hibrido.md)
- **How AI preprocesses and classifies tickets:** [Artificial Intelligence & TAGs Pipeline](arquitetura/pipeline_ia_classificacao_tags.md)
- **Cascade ticket enrichment, services, and workers:** [Ticket Enrichment & Corporate Services](arquitetura/enriquecimento_chamados_e_notificacoes.md)
- **Encryption policies and safe password fallback:** [Security & Credentials Vault](arquitetura/seguranca_criptografia_e_cofre.md)
- **Remote protocol integration and PowerShell scripts:** [Remote PowerShell & WMI Automation](arquitetura/automacao_remota_powershell_e_wmi.md)
- **Integration REST API (AmbientesHub / RedHat):** [Integration REST API](arquitetura/api_rest_integracao.md)
- **FastAPI + Vanilla JS Offline PWA migration study:** [Feasibility Analysis & Migration Plan](arquitetura/plano_migracao_fastapi_pwa.md)

### 3. Installation, Infrastructure & Quality
- **How to run the test suite and the Docs as Code gate:** [Automated Testing Manual](testes/suite_de_testes_automatizados.md)
- **How to spin up the full Docker Compose stack and deploy WSL→WSL:** [Docker Installation and Deployment Guide](guias/instalacao_e_deploy_docker.md)
- **How to migrate the SQLite database to PostgreSQL:** [Data Migration Guide](guias/migracao_dados_e_correcao_datas.md)
- **How to purge and clean up legacy data:** [Database Maintenance and Cleanup Guide](guias/manutencao_e_limpeza_banco.md)
- **Roadmap and delivery tracking:** [Backlog and Issues History](issues/backlog_e_historico_de_issues.md)
- **Historical archive of previous sprints (#1 to #12):** [Legacy Sprints History](issues/historico_sprints_legadas.md)
