🌐 **Language / Idioma:** **English** | [Português (PT-BR)](dossie_arquitetura_sistema.pt-BR.md)

# Bancada STI System — Global Architecture Context Dossier

> **Last Updated:** December 2026  
> **Objective:** Restore point, technical alignment, and global understanding of the Bancada STI System (MPMS) ecosystem. Centralizes the architecture of the ETR pipeline, containerization, REST API, hybrid database, Machine Learning engine, security, and remote automations.
>
> 📌 *The navigation map and master documentation index can be found in [Docs/README.md](../README.md).*

<!-- doc-ref: init.py::setup_environment -->
<!-- doc-ref: orquestrador.py::main -->
<!-- doc-ref: src/config.py::ensure_project_directories -->
<!-- doc-ref: src/config.py::get_spreadsheet_setting -->
<!-- doc-ref: src/config.py::resolve_spreadsheet_path -->

---

## 1. System Overview

The **Bancada STI System** is an integrated software engineering platform developed for the Information Technology department of the **Public Prosecutor's Office of the State of Mato Grosso do Sul (MPMS)**.

- **Mission:** Centralize, automate, and accelerate the IT support operational cycle, eliminating manual rework in ticket triage, physical control of equipment under maintenance/donation, corporate on-call schedules, and remote workstation diagnostics.
- **Architectural Principles:**
  1. **Speed and Efficiency:** Batch processing, direct HTTP connections without unnecessary browser overhead, and CPU parallelism.
  2. **Resilience and Fault Tolerance:** Transparent database fallbacks (PostgreSQL with SQLite contingency) and encryption supporting environment migration.
  3. **Isolation and Reproducibility:** 100% containerized execution via Docker Compose across 4 isolated services with deterministic dependency management via **`uv`** (`pyproject.toml` + `uv.lock`, with no manual `venv` required on the host machine).

---

## 2. Infrastructure Topology & Containers

The ecosystem operates through **Docker Compose** orchestrating four dedicated services in an isolated internal network:

```mermaid
flowchart LR
    subgraph Host ["Host Machine (WSL2 / Linux / Windows)"]
        Browser["Browser / User"]
        Clients["External Clients (AmbientesHub)"]
        Script["00-iniciar.sh / 00-iniciar.cmd"]
    end

    subgraph DockerNet ["Internal Docker Network (bridge)"]
        subgraph AppContainer ["Container: bancada_streamlit_app"]
            Streamlit["Streamlit UI (Port 8501)"]
            Orquestrador["ETR Orchestrator"]
            CronDaemon["BancadaCronDaemon (Thread Worker)"]
            TagIA["LinearSVC Classifier"]
        end

        subgraph ApiContainer ["Container: bancada_api_server"]
            RestApi["FastAPI/Uvicorn REST API (Port 8510)"]
        end

        subgraph DBContainer ["Container: bancada_postgres_db"]
            Postgres["PostgreSQL 15 (Port 5432)"]
            PGData[("Volume: postgres_data")]
        end

        subgraph EvoContainer ["Container: bancada_evolution_api"]
            Evolution["Evolution API WhatsApp (Port 8080)"]
        end
    end

    Browser -->|HTTP :8501| Streamlit
    Clients -->|HTTP :8510 / X-API-Key| RestApi
    Script -->|docker compose up| AppContainer
    AppContainer -->|TCP :5432 / psycopg2 pool| Postgres
    ApiContainer -->|TCP :5432 / psycopg2 pool| Postgres
    AppContainer -->|HTTP :8080| Evolution
    Evolution -->|TCP :5432| Postgres
    Postgres --- PGData
```

### Ports and Services:

| Service | Docker Container | Host Port | Internal Port | Description |
| :--- | :--- | :--- | :--- | :--- |
| **Bancada App (`web`)** | `bancada_streamlit_app` | `8501` | `8501` | Interactive Streamlit dashboard, ETR pipeline, and Cron Daemon |
| **REST API (`api`)** | `bancada_api_server` | `127.0.0.1:8510` | `8510` | Isolated ASGI API (FastAPI + Uvicorn + Pydantic v2) with OpenAPI `/docs` and PWA shell (`web/`) |
| **PostgreSQL (`db`)** | `bancada_postgres_db` | `127.0.0.1:5432` | `5432` | Official corporate relational database storing tickets, inventory, and schedules |
| **Evolution API (`evolution-api`)** | `bancada_evolution_api` | `127.0.0.1:8080` | `8080` | WhatsApp gateway for D-1 alerts on on-call shifts, travel, and ordinances |

---

## 3. Main Subsystems and Data Flows

### 3.1 IT Ticket Pipeline (ETR / Orchestrator)
The [`orquestrador.py`](../../orquestrador.py) script executes the Extract, Transform, and Load pipeline:
1. **Fast OTRS Collection (`src/scrapers/otrs_scraper_fast.py`):** Native HTTP session authentication via `requests.Session` with automatic retry, HTML queue parsing with `BeautifulSoup`, and parallel extraction of live articles/notes with `ThreadPoolExecutor`.
2. **CitSmart Collection (`src/scrapers/citsmart_scraper.py`):** Automated headless navigation via Playwright/Chromium to extract tickets and comments from the corporate platform.
3. **Preprocessing (`src/preprocess_chamados.py` and `src/tag_classifier.py`):** Text cleaning, control character removal, metadata enrichment, and batch lemmatization via spaCy (`clean_texts_batch`).
4. **Intelligent Classification:** Instant technical TAG assignment via the champion `LinearSVC` model trained and inferred in milliseconds.
5. **Relational Persistence and Enrichment:** Surgical insertion and update in PostgreSQL via `src/database/tickets_db.py`, complemented in real time in the UI by `src/services/ticket_enrichment.py` (sAMAccountName, IP, Hostname, and Brazilian date formats).

### 3.2 Workbench & Asset Management (`src/tabs/redistribuicao.py`)
- Control of equipment undergoing preparation, diagnostics, or technical triage, including DMP deliveries (`entregas_dmp`) and consolidated asset reports (`src/components/dmp_patrimonio_report.py`).
- Management of asset write-offs and formal donation terms for city halls and public agencies.
- Route calculation and logistics grouping for equipment delivery to inland districts.
- Generation of structured HTML for direct logging and pasting into OTRS tickets.

### 3.3 Background Scheduling Engine (BancadaCronDaemon)
- Managed by `src/services/cron_scheduler.py` with 18 configurable default schedules persisted in the `cron_schedules` table.
- Executes background tasks such as SCCM/AD inventory updates, extensions/OXE/PaperCut/on-call synchronization, `.ics` publishing, WhatsApp alerts, and monthly deep AI retraining via `GridSearchCV`.

### 3.4 Security Vault & Encryption (`src/crypto_utils.py`)
- Symmetric encryption with `cryptography.fernet.Fernet`.
- Master key persisted in `.secret.key` with restricted `600` permissions.
- Safe fallback to the operating system keyring or environment variables in case of machine migration or undecryptable key.

### 3.5 UI Components (`src/components/`) & Tabs (`src/tabs/`)
- **Reusable components:** `calendar.py`, `dmp_patrimonio_report.py`, `header.py`, `metric_cards.py`, `pagination.py`, `status_banner.py`, `subtabs.py`.
- **Modular tabs (20 modules):** `active_directory.py`, `calendario_geral.py`, `central_telefonica.py`, `chamados.py`, `configuracoes.py`, `ferias.py`, `fiscalizacao.py`, `garantia.py`, `impressoras.py`, `links_faqs.py`, `mapas.py`, `notificacoes.py`, `plantoes.py`, `portarias.py`, `redistribuicao.py`, `sccm.py`, `scripts_automacao.py`, `senhas.py`, `unidades.py`, `viagens.py`.

---

## 4. Consolidated Technology Stack

- **Language:** Python 3.11+
- **Web Interface:** Streamlit with custom HTML components (`st.components.v1.html`) and unbuffered logs (`PYTHONUNBUFFERED=1`), plus coexisting Offline-First Vanilla JS PWA prototype (`web/`)
- **REST API:** FastAPI + Uvicorn + Pydantic v2 (`src/api/`)
- **Natural Language Processing (NLP):** spaCy (`pt_core_news_sm`) batch-optimized without parser/ner pipes
- **Machine Learning:** Scikit-Learn (`LinearSVC`, `TfidfVectorizer`, `GridSearchCV`, `joblib`)
- **Database:** PostgreSQL 15 (with `psycopg2` pool in `connection.py`) and SQLite 3 (local contingency)
- **Web Automation:** Requests + BeautifulSoup (OTRS Fast / SharePoint), Playwright / Headless Chromium (CitSmart / OXE / PaperCut / SIMP / FAQs)
- **Data Engineering:** Pandas, OpenPyXL, XlsxWriter, pdfplumber, PyMuPDF (`fitz`)
- **Remote Automation:** PowerShell 5.1 / 7 (scripts with UTF-8 BOM) and custom URI protocol (`bancada://`)
- **Infrastructure:** Docker, Docker Compose, Linux (WSL2 / Debian Slim)
