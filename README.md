🌐 **Language / Idioma:** **English** | [Português (PT-BR)](README.pt-BR.md)

# 🏛️ Bancada STI System — Public Prosecutor's Office of Mato Grosso do Sul (MPMS)

<div align="center">

![Python](https://img.shields.io/badge/Python-3.11-3776AB?style=for-the-badge&logo=python&logoColor=white)
![FastAPI](https://img.shields.io/badge/FastAPI-0.115+-009688?style=for-the-badge&logo=fastapi&logoColor=white)
![Vanilla JS](https://img.shields.io/badge/Vanilla%20JS-ES%20Modules-F7DF1E?style=for-the-badge&logo=javascript&logoColor=black)
![PWA Offline](https://img.shields.io/badge/PWA-Offline--First-5A0FC8?style=for-the-badge&logo=pwa&logoColor=white)
![PostgreSQL](https://img.shields.io/badge/PostgreSQL-15-4169E1?style=for-the-badge&logo=postgresql&logoColor=white)
![Docker](https://img.shields.io/badge/Docker-Compose-2496ED?style=for-the-badge&logo=docker&logoColor=white)
![Playwright](https://img.shields.io/badge/Playwright-Chromium-2EAD33?style=for-the-badge&logo=playwright&logoColor=white)
![spaCy](https://img.shields.io/badge/spaCy-NLP-09A3D5?style=for-the-badge&logo=spacy&logoColor=white)
![Scikit-Learn](https://img.shields.io/badge/Scikit--Learn-LinearSVC-F7931E?style=for-the-badge&logo=scikit-learn&logoColor=white)
![Tests](https://img.shields.io/badge/Tests-100%25%20Passing-brightgreen?style=for-the-badge)
![Security](https://img.shields.io/badge/SecOps-Hardened%20%26%20Audited-blue?style=for-the-badge&logo=shield)

**Integrated Platform for Technical Support Management, IT Ticket Pipeline, Corporate Automation, and Artificial Intelligence.**

[Documentation Hub (Docs)](Docs/README.md) • [Engineering Guidelines (AGENTS.md)](AGENTS.md) • [Docker Deployment Guide](Docs/guias/instalacao_e_deploy_docker.md)

</div>

---

## 📋 Executive Summary

- [1. Overview](#-1-overview)
- [2. System Architecture](#-2-system-architecture)
- [3. Modules & Features](#-3-modules--features)
  - [3.1 Ticket Pipeline & Hybrid Extraction (OTRS / CitSmart)](#31-ticket-pipeline--hybrid-extraction-otrs--citsmart)
  - [3.2 Artificial Intelligence & Champion Pipeline (spaCy + LinearSVC)](#32-artificial-intelligence--champion-pipeline-spacy--linearsvc)
  - [3.3 Alcatel-Lucent OXE Telephony Exchange](#33-alcatel-lucent-oxe-telephony-exchange)
  - [3.4 Workbench Management, Donations & Redistribution](#34-workbench-management-donations--redistribution)
  - [3.5 Warranty Control & SAJ Contract Inspection](#35-warranty-control--saj-contract-inspection)
  - [3.6 On-Call Schedules, Vacations, Travel & General Outlook Calendar](#36-on-call-schedules-vacations-travel--general-outlook-calendar)
  - [3.7 Printer Fleet & PaperCut Multifunction Devices](#37-printer-fleet--papercut-multifunction-devices)
  - [3.8 Institutional Units & Extensions Directory](#38-institutional-units--extensions-directory)
  - [3.9 Active Directory (LDAP) & Interactive GoJS Org Chart](#39-active-directory-ldap--interactive-gojs-org-chart)
  - [3.10 SCCM / MECM Inventory & Remote Quick Actions](#310-sccm--mecm-inventory--remote-quick-actions)
  - [3.11 Remote PowerShell Automation & Local `bancada://` Launcher](#311-remote-powershell-automation--local-bancada-launcher)
  - [3.12 Smart WhatsApp Notifications (Evolution API)](#312-smart-whatsapp-notifications-evolution-api)
  - [3.13 Daemon Scheduling Engine (Cron Scheduler)](#313-daemon-scheduling-engine-cron-scheduler)
  - [3.14 Encrypted Credentials Vault & SecOps Hardening](#314-encrypted-credentials-vault--secops-hardening)
- [4. Directory Structure](#-4-directory-structure)
- [5. How to Run (Docker Compose)](#-5-how-to-run-docker-compose)
- [6. Automated Test Suite](#-6-automated-test-suite)
- [7. Technical Documentation Hub](#-7-technical-documentation-hub)

---

## 🎯 1. Overview

The **Bancada STI System** was designed and architected to fully meet Tier 1, Tier 2, and Tier 3 technical support demands for the Information Technology sector of the **Public Prosecutor's Office of the State of Mato Grosso do Sul (MPMS)**.

The platform unifies heterogeneous corporate data sources (legacy and modern ticketing systems, WMI/CIM network inventories, telephony exchanges, print servers, Active Directory domain controllers, and dynamic spreadsheets in Microsoft SharePoint/OneDrive) into a unified, reactive, modern interface built with **Streamlit**.

---

## 🏛️ 2. System Architecture

The ecosystem operates 100% containerized via **Docker Compose**, decoupling application, persistence, and messaging:

```mermaid
graph TD
    subgraph Host_Windows_Linux["Host (Windows / WSL / Linux)"]
        UI["User / Web Browser<br/>(Port 8501)"]
        PH["Protocol Handler bancada://<br/>(CmRcViewer, MSTSC, C$, Ping)"]
    end

    subgraph Docker_Compose["Docker Compose Stack"]
        subgraph Web_App["bancada_streamlit_app (Python 3.11)"]
            ST["Streamlit Interface (dashboard.py)"]
            ETR["Ticket Orchestrator (orquestrador.py)"]
            IA["Champion AI Engine (LinearSVC + spaCy)"]
            CRON["BancadaCronDaemon (cron_scheduler.py)"]
            SCRAPERS["Unified Scrapers<br/>(HTTP Requests + Playwright Chromium)"]
        end

        subgraph Database["bancada_postgres_db (PostgreSQL 15)"]
            PG[("PostgreSQL 15 Alpine<br/>(tickets, sccm, cron, ad, cache)")]
        end

        subgraph Evolution["bancada_evolution_api"]
            EVO["Evolution API v1.8+<br/>(WhatsApp Bot & D-1 Notifications)"]
        end
    end

    UI --> ST
    ST --> PG
    ETR --> PG
    CRON --> PG
    CRON --> EVO
    SCRAPERS --> ST
    ST -.-> PH
```

### Core Characteristics:
1. **Hybrid DAO Layer (`src/database/`):** Primary connection on **PostgreSQL 15** with an optimized connection pool, maintaining transparent compatibility with local **SQLite** for isolated development or contingency.
2. **Decoupled & Lightweight Web Engine:** Complete replacement of legacy Selenium with the modern **HTTP Requests** ecosystem (for ultra-fast scans of OTRS, official ordinances, and SharePoint) and **Playwright Chromium** (for dynamic portals with session authentication and XHR).
3. **Secure Persistence & Live Reload:** Docker-mapped volumes for source code (`src/`, `assets/`, `dashboard.py`), relational database (`postgres_data`), raw/processed data, and the encrypted vault.

---

## 🚀 3. Modules & Features

### 3.1 Ticket Pipeline & Hybrid Extraction (OTRS / CitSmart)
- **Fast OTRS Scraper (`otrs_scraper_fast.py`):** Engine based on native multithreaded requests via `requests.Session` and parsing with `BeautifulSoup`. Ticket collection time was reduced from **~4 minutes to under 10 seconds**.
- **Modern CitSmart Scraper (`citsmart_scraper.py`):** Playwright Chromium automation performing corporate authentication, asynchronous network interception of the internal `/tb_ticket_queue/list` route, and DOM/iframe fallback in milliseconds.
- **Deduplication & Automatic Closure:** The system detects tickets closed in the portals and automatically updates their status in the relational database to `Fechado`, ensuring accurate visibility of the active support queue.

### 3.2 Artificial Intelligence & Champion Pipeline (spaCy + LinearSVC)
- **Batch Preprocessing with spaCy:** Text sanitization via `nlp.pipe(batch_size=256, n_process=1, disable=["parser", "ner"])`, normalizing punctuation and stop words while preserving essential technical terms (such as *ssd*, *memoriaram*, *enderecoip*).
- **Multivariable Feature Enrichment:** The `compose_ticket_text` function consolidates Title, Unit, Description, and Comments to build the predictive semantic vector.
- **Champion LinearSVC Classifier:**
  ```python
  Pipeline([
      ('tfidf', TfidfVectorizer(ngram_range=(1, 2), max_df=0.7, min_df=1)),
      ('clf', LinearSVC(C=1.0, class_weight='balanced', random_state=42, dual=False))
  ])
  ```
- **Monthly Recalibration via GridSearchCV:** Scheduled routine in the Cron Daemon that re-evaluates multiple classifiers (`LinearSVC`, `RandomForest`, `MultinomialNB`, `ComplementNB`) and automatically re-tunes hyperparameters without manual intervention.

### 3.3 Alcatel-Lucent OXE Telephony Exchange
- **Accelerated Extraction via REST API (`oxe_scraper.py`):** Executed via Playwright with asynchronous `page.evaluate()` calls directly against the OXE exchange's internal API, downloading 1,800+ extensions in under 10 seconds.
- **Normalization and Technical Sheet:** Real-time device classification (*Telefone IP Físico*, *Softphone*, *Analógico*, *Virtual*), extraction of MAC Addresses, IPs, and cost centers with an interactive modal.
- **Available Number Detection & Official Ranges by Unit:** Automatic identification of unregistered extensions within active hundred-block ranges (e.g., `2000–2099`), quick sidebar filters, custom range queries, and an **Official Ranges by Unit** subtab cross-referenced in real time with OXE (occupancy, registered count, first free number, and Excel export).

### 3.4 Workbench Management, Donations & Redistribution
- **Movement Inventory:** Control of hardware assets designated for write-off, sustainable disposal, donation to partner entities, or redistribution across prosecutor's offices.
- **Report and Term Generator:** 1-click generation of technical dispatches and styled HTML tables (Zebra Striping) ready for insertion into SEI/SAJ administrative proceedings.

### 3.5 Warranty Control & SAJ Contract Inspection
- **Hybrid SharePoint Downloader (`sharepoint_downloader.py`):** Ultra-fast authenticated HTTP download reusing Office 365 session cookies with automatic Playwright Chromium fallback.
- **Smart Path Resolution:** Unified priority cascade (`system_settings` in DB ➔ `.env` ➔ safe default), preventing URL corruption and guaranteeing local caching in `uploads/`.

### 3.6 On-Call Schedules, Vacations, Travel & General Outlook Calendar
- **Unified General Calendar (FullCalendar v6):** Unified corporate view aggregating morning shifts (PGJ), weekly on-call shifts (SIMP), technical travel, vacation/inspector ordinances, and warranties.
- **Universal Outlook Subscription (RFC 5545 iCalendar):**
  - 1-click direct `.ics` file export.
  - Static web subscription route (`https://.../app/static/calendario.ics`), enabling automatic synchronization in Outlook Desktop, Web, and Mobile without duplicate events (persistent UIDs).

### 3.7 Printer Fleet & PaperCut Multifunction Devices
- **Automated Collection (`papercut_scraper.py`):** Headless Playwright Chromium performing secure login to PaperCut MF and exporting CSV reports via native download events (`page.expect_download`).
- **360° Unification & Network Diagnostics:** Smart merging of print queues and physical devices, with a real-time ICMP connectivity test (Ping) button integrated into the device modal.

### 3.8 Institutional Units & Extensions Directory
- **PDF Extensions Extractor (`ramais_scraper.py` + `pdfplumber`):** Downloads Intranet telephony PDFs and performs tabular extraction of departments, members, and extensions for the Capital and Interior.
- **Units Web Scraping (`unidades_scraper.py`):** Lightweight scan across ~280 institutional pages using `requests` and `BeautifulSoup`, identifying physical addresses and judicial districts.

### 3.9 Active Directory (LDAP) & Interactive GoJS Org Chart
- **Native Python Integration (`ldap3`):** LDAPv3 connection over ports 389/636 (LDAPS) with full support for Linux, WSL, and Docker (free of COM/pywin32 dependencies).
- **Dynamic GoJS Org Chart:** Hierarchical tree visualization of Organizational Units (OUs), detailing staff and computer counts along with complete directory cards including PaperCut RFID badge (`pager`).

### 3.10 SCCM / MECM Inventory & Remote Quick Actions
- **Hardware & Software Compliance:** Catalog of 2,800+ workstations and servers with manufacturer, model, Windows version, last logon, IPs, and SCCM agent versions.
- **1-Click Operational Shortcuts (`bancada://`):**
  - 🎮 **CmRcViewer:** Launches official SCCM remote assistance.
  - 🖥️ **RDP (MSTSC):** Remote Desktop connection.
  - 📂 **Explorer C$:** Directly opens the `\\hostname\c$` network share.
  - ⚡ **Ping ICMP:** Network diagnostics in a console window.

### 3.11 Remote PowerShell Automation & Local `bancada://` Launcher
- **Maintenance Scripts (`src/scripts_powershell/`):**
  - *Device Analyzer*: Deep collection of hardware, BIOS, disks, drivers, and software via CIM/WSMan, generating rich interactive HTML, PDF, and Excel reports.
  - *Remote Cleanup & Maintenance*: Purges temporary files, Prefetch, Recycle Bin, Windows.old, and performs disk optimization.
  - *Inactive Profile Purge*: Remote removal of orphaned accounts in `C:\Users`.
- **Strict Compatibility:** All `.ps1` scripts use **UTF-8 with BOM** (`utf-8-sig`) encoding and support both PowerShell 7+ (`pwsh`) and legacy Windows PowerShell 5.1.

### 3.12 Smart WhatsApp Notifications (Evolution API)
- **Dedicated Evolution API Container:** Connected to PostgreSQL with QR Code pairing directly inside the Streamlit web interface.
- **Automatic D-1 Dispatches at 12:00:** Proactive business-day reminders for on-call technicians, technical travel itineraries, and new official ordinances for team members.

### 3.13 Daemon Scheduling Engine (Cron Scheduler)
- **Native Daemon Thread (`BancadaCronDaemon`):** Runs in the background inside the web container independently of open browser sessions.
- **14 Decoupled Routines:** Periodic synchronization of tickets, SharePoint spreadsheets, SIMP/PGJ on-call schedules, WhatsApp, official ordinances, and inventories with atomic locks (`.lock`) and audit logs.

### 3.14 Encrypted Credentials Vault & SecOps Hardening
- **Fernet Symmetric Encryption (AES-128-CBC + HMAC-SHA256):** Corporate passwords stored in the database with machine-key derivation via PBKDF2HMAC.
- **Fail-Closed Architecture & 127.0.0.1 Isolation:** Binds strictly restricted to localhost for PostgreSQL and Evolution API; mandatory startup block if essential credentials are omitted.
- **Anti-Brute-Force Protection & Rate Limiting:** Automatic cooldown and temporary lockout (5-minute lockout) after 5 consecutive failed attempts on login and the vault.
- **Strict Injection Mitigation (Command/LDAP/WQL/Path Traversal):** Regex whitelist on hostnames and subprocess arguments, RFC 4515 LDAP sanitization, and safe file streaming with a 100 MB cap against DoS/Zip-Bomb attacks.
- **Transparent & Safe Fallback:** When a key is missing or the environment changes, the system avoids fatal crashes and automatically falls back to the OS Keyring or `.env` variables with strict `0600` permissions.

---

## 📂 4. Directory Structure

```text
automacao-chamados-sti/
├── 00-iniciar.cmd                    # Quick Windows launcher for Docker
├── 00-iniciar.sh                     # Main Linux / WSL launcher (Docker Compose + Menu)
├── AGENTS.md                         # Universal engineering guidelines and development lifecycle
├── Dockerfile                        # Python 3.11-slim image with uv (Rust), Playwright Chromium, and spaCy
├── docker-compose.yml                # Orchestration: Streamlit (8501), API (8510), PostgreSQL (5432), and Evolution API (8080)
├── dashboard.py                      # Streamlit web dashboard entry point
├── init.py                           # Container entrypoint (starts Cron Daemon and Streamlit)
├── orquestrador.py                   # Ticket ETL pipeline (Scrapers -> NLP -> AI -> DB)
├── .python-version                   # Pinned Python version (3.11) for uv
├── pyproject.toml                    # PEP 621 direct dependencies manifest and [tool.uv] configuration
├── uv.lock                           # Deterministic lockfile generated by uv
├── sistema-bancada.desktop           # Linux desktop application menu shortcut
│
├── Docs/                             # 📚 Unified Technical Documentation Hub
│   ├── README.md                     # Master documentation index with hyperlinks
│   ├── arquitetura/                  # Architecture decisions, hybrid database, security, and AI
│   ├── guias/                        # Operational manuals (Docker, pipeline, workbench, utilities)
│   ├── testes/                       # Test structure, master runner, and universal mocks
│   └── issues/                       # Official backlog, delivered milestones, and project roadmap
│
├── assets/                           # Visual identity, favicons, and custom CSS styles
├── data/                             # Centralized data directory (Docker volume ./data:/app/data)
│   ├── 01 - Dados Brutos/            # Raw files downloaded by bots and scrapers
│   ├── 02 - Dados tratados/          # Normalized intermediate data
│   ├── 03 - Dados prontos/           # Ready and consolidated datasets
│   ├── calendario.ics                # Automatically generated consolidated calendar
│   └── chamados.db                   # Optional: created on demand only if DB_TYPE=sqlite
├── debug_logs/                       # Module-segmented logs with periodic rotation
├── models/                           # Machine Learning models and classifiers (.joblib)
├── uploads/                          # Secure local cache directory for spreadsheets and media
│
├── src/
│   ├── auth.py                       # RBAC authentication, rate limiting, and signed tokens
│   ├── config.py                     # Centralized settings, logging, and spreadsheet resolution
│   ├── crypto_utils.py               # Fernet encryption (AES-128) with transparent fallback
│   ├── preprocess_chamados.py        # Sanitization and consolidation of OTRS/CitSmart tickets
│   ├── preprocess_oxe.py             # Normalization of raw OXE Exchange data
│   ├── salvar_senha.py               # CLI assistant for storing credentials in the vault
│   ├── tag_classifier.py             # AI pipeline: spaCy batch, champion LinearSVC, and --tune (GridSearchCV)
│   ├── terminal.py                   # ANSI formatting and bufferless console output
│   │
│   ├── api/                          # Isolated ASGI REST API (FastAPI + Uvicorn + Pydantic v2) + PWA shell (`web/`)
│   │   ├── app.py                    # /health, /openapi.json, /docs, and /api/v1/* routes
│   │   ├── security.py               # Fail-Closed authentication (X-API-Key/Bearer) and Rate Limiter
│   │   ├── schemas.py                # Pydantic v2 models for read and mutation operations
│   │   ├── service.py                # Parameterized queries and mutations (PostgreSQL/SQLite)
│   │   └── openapi.py                # OpenAPI 3.0.3 specification and Swagger UI
│   │
│   ├── components/                   # Reusable Streamlit UI components (7 modules)
│   │   ├── calendar.py               # Interactive FullCalendar v6
│   │   ├── dmp_patrimonio_report.py  # Multi-source asset cross-referencing and DMP report
│   │   ├── header.py                 # Header, authentication, and global navigation
│   │   ├── metric_cards.py           # Styled KPI cards
│   │   ├── pagination.py             # Deterministic pagination for tables and lists
│   │   ├── status_banner.py          # Status banners and persistent log expander
│   │   └── subtabs.py                # Internal subtab navigation
│   │
│   ├── database/                     # Hybrid relational DAO layer (PostgreSQL / SQLite — 22 modules)
│   │   ├── bootstrap.py              # Automatic, idempotent initialization of tables/seeds/indexes
│   │   ├── connection.py             # Pooled connection manager (get_connection)
│   │   ├── tickets_db.py             # Ticket persistence and queries
│   │   ├── cron_db.py                # Management of 18 default schedules and Cron Daemon logs
│   │   ├── sccm_db.py                # SCCM asset and inventory data
│   │   ├── ad_db.py                  # Cache of Active Directory Organizational Units and accounts
│   │   ├── central_db.py             # Technical inventory of the OXE Telephony Exchange
│   │   ├── donations_db.py           # Donations, incremental write-offs, and entregas_dmp
│   │   ├── settings_db.py            # Dynamic system settings persisted in the database
│   │   └── ...                       # Other DAO modules (plantoes, ramais, unidades, impressoras, garantia, fiscalizacao, ferias, viagens, events, map, notifications, senhas, whatsapp)
│   │
│   ├── scrapers/                     # Unified web collection engines (Requests + Playwright)
│   │   ├── otrs_scraper_fast.py      # Fast HTTP collector via requests + BeautifulSoup with retry
│   │   ├── otrs_scraper.py           # Historical reference of the OTRS collector
│   │   ├── citsmart_scraper.py       # Automated collector via Playwright Chromium (queue + comments)
│   │   ├── sharepoint_downloader.py  # Ultra-fast hybrid downloader (HTTP cache + Playwright)
│   │   ├── papercut_scraper.py       # Printer collector via native Playwright
│   │   ├── oxe_scraper.py            # OXE extension collector via Playwright + REST API
│   │   ├── plantoes_scraper.py       # SIMP and morning on-call schedule scraper
│   │   ├── ramais_scraper.py         # Extension PDF extractor using pdfplumber
│   │   ├── unidades_scraper.py       # Prosecutor's office collector from the institutional portal
│   │   └── faq_scraper.py            # SharePoint FAQ/manual knowledge base collector
│   │
│   ├── services/                     # Corporate services and background daemons
│   │   ├── cron_scheduler.py         # BancadaCronDaemon with autonomous execution and domain locks
│   │   ├── ticket_enrichment.py      # Cascade enrichment (sAMAccountName, IP, Hostname, BR dates)
│   │   ├── faq_markdown.py           # Reading, deduplication, media, and standalone HTML export of .md FAQs
│   │   ├── ad_ldap_service.py        # Active Directory authentication and sync (LDAPv3)
│   │   ├── sccm_service.py           # WMI/CIM integration and SCCM inventory import
│   │   ├── ics_export.py             # RFC 5545 calendar (.ics) export and publishing
│   │   ├── evolution_client.py       # Fail-closed Evolution API client for WhatsApp
│   │   └── member_matcher.py         # Deterministic matching of Bancada STI team members
│   │
│   ├── syncs/                        # Asynchronous workers for sync routines (11 modules)
│   ├── tabs/                         # 20 modular functional tabs of the Streamlit interface
│   ├── protocol_handler/             # Windows bancada:// launcher (bancada-launcher.ps1 + .reg/.cmd)
│   └── scripts_powershell/           # Remote PowerShell automations (UTF-8 with BOM)
│
├── tests/                            # Unified automated test suite
│   ├── run_all.py                    # Master validation runner with ANSI reporting
│   ├── test_helpers.py               # Universal mocks for isolated/portable execution
│   ├── unit/                         # Unit tests (DB, champion AI, crypto, API, OXE, FAQ Markdown, etc.)
│   ├── integration/                  # Integration tests (ICS, Docker, .env, and Docs as Code gate)
│   ├── components/                   # Tests for tabs, caches, and Streamlit components
│   ├── scripts/                      # Integrity tests for PowerShell and deploy scripts
│   └── services/                     # Tests for service workers (Cron Daemon, SCCM, WhatsApp)
│
└── util/
    ├── arquivos/                     # PDF -> PNG converter (converter_pdf.py)
    ├── deploy/                       # Initial WSL -> WSL migration (migrar_para_producao.sh)
    ├── diagnosticos/                 # Date diagnostics and FullCalendar JSON validation
    ├── limpeza_banco/                # Purge of automated tickets, printers, shifts, and NaNs
    ├── migracoes/                    # SQLite -> PostgreSQL migrations, ISO dates, and manual units
    ├── rede_firewall/                # Windows portproxy/firewall automation for WSL2
    ├── comparar_scrapers.py          # Comparative benchmark: OTRS Fast vs legacy
    ├── comparar_sharepoint_downloaders.py # Comparative benchmark of the hybrid SharePoint downloader
    └── schema_sqlite.sql             # Reference SQLite schema
```

---

## 📦 5. How to Run (Docker Compose)

The system was designed for **100% containerized** operation, with isolated containers for the web interface (`bancada_streamlit_app`), integration REST API (`bancada_api_server` on port `8510`, with OpenAPI `/docs` and *fail-closed* authentication via `X-API-Key`), database (`bancada_postgres_db`), and messaging (`bancada_evolution_api`).

> See [Docs/arquitetura/api_rest_integracao.md](Docs/arquitetura/api_rest_integracao.md) for REST API details and integration with **AmbientesHub** (`C:\AmbientesVirtuais`).

### 🐧 On Linux / WSL (Ubuntu):

1. **Clone the repository:**
   ```bash
   git clone https://github.com/rezendepauloh/automacao-chamados-sti.git
   cd automacao-chamados-sti
   ```

2. **Configure the environment:**
   ```bash
   cp .env.example .env
   chmod +x 00-iniciar.sh
   ```

3. **Start the system with the interactive assistant:**
   ```bash
   ./00-iniciar.sh
   ```

4. **CLI Shortcuts and Flags (`00-iniciar.sh` and `src/tag_classifier.py`):**
   - `./00-iniciar.sh --start` (or `-s`) : Starts the Bancada System (Streamlit Dashboard + Docker stack).
   - `./00-iniciar.sh --build` (or `-b`) : Rebuilds the `web` image and starts the system.
   - `./00-iniciar.sh --config-senhas` (or `--senhas`, `-p`) : Opens the interactive vault password configurator.
   - `./00-iniciar.sh --orquestrador` (or `-o`) : Runs the ticket collection and classification pipeline (`orquestrador.py`).
   - `./00-iniciar.sh --rebuild` (or `-r`) : Forces a clean rebuild of Docker images (`--no-cache`).
   - `./00-iniciar.sh --down` (or `--stop`, `-d`) : Stops containers while preserving volumes.
   - `./00-iniciar.sh --tests` (or `--test`, `-t`) : Runs the full automated test suite (`tests/run_all.py`).
   - `./00-iniciar.sh --deploy` (or `-dp`) : Syncs code changes via SSH/`rsync` to the production WSL machine and updates the `web` and `api` containers without overwriting `.env`, `.secret.key`, or data.
   - `./00-iniciar.sh --help` (or `-h`) : Displays full CLI options help.
   - `docker exec bancada_streamlit_app python src/tag_classifier.py --tune` : Runs deep AI recalibration via `GridSearchCV`.
   - `./util/deploy/migrar_para_producao.sh` : Runs the full initial migration (code, secrets, data, and Docker volumes) to a new production WSL machine.

---

### 🪟 On Windows:

Simply double-click **`00-iniciar.cmd`** in the project root. The script automatically starts the Docker containers through WSL and displays the status panel in the terminal.

---

### 🐳 Manual Docker Compose Commands:

```bash
# Start the entire stack in the background
docker compose up -d

# View real-time Streamlit logs
docker compose logs -f web

# View real-time REST API logs
docker compose logs -f api

# Restart only the web app after changes
docker compose restart web

# Stop services while preserving volume data
docker compose down
```

### ⚡ Dependency Management and Local Execution with `uv` (Rust):

The project manages dependencies deterministically with **`uv`** (`pyproject.toml` + `uv.lock` + `.python-version`), used natively in the `Dockerfile` (installing into `/opt/venv` with BuildKit cache and corporate TLS support) and available for running/testing outside Docker:

```bash
# Sync a local Python 3.11 environment identical to the container
uv sync --frozen

# Add or update dependencies in pyproject.toml and uv.lock
uv add <package>
```

---

## 🧪 6. Automated Test Suite

The repository enforces a continuous integrity policy (including the automated **"Docs as Code"** gate in `tests/integration/test_docs_as_code.py`): **any modification requires 100% test suite success (0 failures, 0 errors)**.

To run all tests inside the Docker container (or locally via `uv` / portable mode in CI/sandbox):

```bash
docker exec bancada_streamlit_app python tests/run_all.py
# Or outside Docker with the full environment via uv:
uv run --frozen python tests/run_all.py
# Or portable mode with stdlib + mocks only:
python3 tests/run_all.py
```

---

## 📚 7. Technical Documentation Hub

For detailed guides, engineering specifications, and step-by-step manuals, explore the documentation in the **[`Docs/`](Docs/README.md)** folder:

### 🏛️ Architecture (`Docs/arquitetura/`)
- [Global System Architecture Dossier](Docs/arquitetura/dossie_arquitetura_sistema.md)
- [Hybrid Database Modeling (PostgreSQL & SQLite)](Docs/arquitetura/modelagem_banco_de_dados_hibrido.md)
- [Artificial Intelligence Pipeline and TAG Classification](Docs/arquitetura/pipeline_ia_classificacao_tags.md)
- [Ticket Enrichment, Corporate Services, and Notifications](Docs/arquitetura/enriquecimento_chamados_e_notificacoes.md)
- [Security, Encryption, and Credentials Vault](Docs/arquitetura/seguranca_criptografia_e_cofre.md)
- [Remote Automation, PowerShell, and SCCM/WMI Integration](Docs/arquitetura/automacao_remota_powershell_e_wmi.md)
- [Integration REST API (`src/api/`)](Docs/arquitetura/api_rest_integracao.md)
- [Migration Plan: FastAPI + Vanilla JS Offline PWA](Docs/arquitetura/plano_migracao_fastapi_pwa.md)

### 📖 Operational Guides (`Docs/guias/`)
- [Installation, Docker Deployment, and WSL → WSL](Docs/guias/instalacao_e_deploy_docker.md)
- [Ticket Pipeline and Scraping Engines](Docs/guias/esteira_chamados_e_scrapers.md)
- [Workbench Management, Redistribution, DMP Deliveries, and Terms](Docs/guias/gestao_bancada_redistribuicao_termos.md)
- [Background Task Scheduler (BancadaCronDaemon)](Docs/guias/agendador_cron_daemon_e_tarefas.md)
- [Alcatel-Lucent OXE Telephony Exchange and Extensions Directory](Docs/guias/central_telefonica_oxe_e_ramais.md)
- [Markdown Manuals, FAQ Knowledge Base, and HTML Export](Docs/guias/manuais_markdown_e_faqs.md)
- [Database Maintenance and Cleanup](Docs/guias/manutencao_e_limpeza_banco.md)
- [Data Migration and Date Correction](Docs/guias/migracao_dados_e_correcao_datas.md)
- [Utilities, File Conversion, Validation, and Benchmarks](Docs/guias/conversao_arquivos_e_validacao.md)

### 🧪 Testing, Governance & Roadmap (`Docs/testes/`, `Docs/issues/`)
- [Automated Test Suite Guide and Docs as Code Gate](Docs/testes/suite_de_testes_automatizados.md)
- [Backlog, Delivery History, and Roadmap](Docs/issues/backlog_e_historico_de_issues.md)
- [Legacy Sprints History (#1 to #12)](Docs/issues/historico_sprints_legadas.md)
- [Engineering Guidelines and Definition of Done (`AGENTS.md`)](AGENTS.md)

---

<div align="center">
Developed for the <b>Information Technology Sector — MPMS</b>.<br/>
<i>Promoting efficiency, stability, and intelligence in IT routines.</i>
</div>
