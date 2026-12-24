🌐 **Language / Idioma:** **English** | [Português (PT-BR)](suite_de_testes_automatizados.pt-BR.md)

# Automated Test Suite and Integrity Guide

> **Master Runner:** [`tests/run_all.py`](../../tests/run_all.py)  
> **Universal Mock Helper:** [`tests/test_helpers.py`](../../tests/test_helpers.py)  
> **Docs as Code Gate:** [`tests/integration/test_docs_as_code.py`](../../tests/integration/test_docs_as_code.py)

<!-- doc-ref: tests/run_all.py::run_suite -->
<!-- doc-ref: tests/run_all.py::main -->
<!-- doc-ref: tests/integration/test_docs_as_code.py::TestDocsAsCodeGovernance -->

---

## 🎯 1. Testing Philosophy and Portability

To ensure continuous stability and prevent regressions in critical MPMS IT operations:
- **Strict Acceptance Criterion:** 100% pass rate (**0 failures and 0 errors**).
- **Canonical Environment (Docker):** In development/production, the full suite runs inside the `bancada_streamlit_app` container with all heavy dependencies (`pandas`, `scikit-learn`, `spacy` + `pt_core_news_sm` model, `openpyxl`).
- **Portability in CI / Sandbox (`tests/test_helpers.py`):** When run outside Docker or without `.env`, `tests/test_helpers.py` provides safe mocks for UI/network libraries (`streamlit`, `requests`, `pandas`, `dotenv`, `keyring`, `ldap3`, `bs4`, `psycopg2`, etc.) and exposes real-availability flags (`HAS_REAL_PANDAS`, `HAS_REAL_SKLEARN`, `HAS_REAL_SPACY_PT_MODEL`, `HAS_REAL_OPENPYXL`), enabling clean `skipTest` when offline dependencies (such as the spaCy `pt_core_news_sm` model or Excel/ML engines) are not cached.

---

## 🚀 2. How to Run the Full Suite

### Inside the Docker Container (Full Environment):
```bash
docker exec bancada_streamlit_app python tests/run_all.py
```

### In CI / Sandbox / Local Host (via `uv` or Portable Mode):
```bash
# Full deterministic environment via uv (recommended outside Docker):
uv run --frozen python tests/run_all.py

# Portable mode using only stdlib + universal mocks:
python3 tests/run_all.py
```

---

## 📂 3. Test Module Organization

The suite is divided into 5 functional categories automatically discovered by `tests/run_all.py`:

### 1. `tests/unit/` (Unit Tests for Business Rules, AI, Security, and DAOs)
- `test_api.py`: FastAPI `/health`, `/openapi.json`, `/docs`, `/api/v1/*` endpoints (including schedules, FAQs, operations, and Fail-Closed vault metadata/reveal), PWA static shell (`/`, `/sw.js`, `/manifest.webmanifest`, JS/CSS assets), *fail-closed* authentication (`X-API-Key`/Bearer), Pydantic v2 validation, and per-IP rate limiting.
- `test_auth.py`: Signed token validation, expiration, RBAC (`is_admin`, `can_edit`), and `ADMIN_USERS_JSON` loading.
- `test_bootstrap.py`: Automatic and idempotent initialization of schema, seeds, and indexes via `src/database/bootstrap.py`.
- `test_central_telefonica_missing.py`: Detection of missing extensions/gaps in OXE, custom range, ordered merging, and the **Official Ranges by Unit** table.
- `test_citsmart_scraper.py`: Validation of the current group filter (`assignments_groupname`) and comment extraction/merging (`ticket_ocorrencia`) in CitSmart JSON.
- `test_crypto.py`: Symmetric Fernet encryption, decryption with graceful fallback for incompatible keys, and safe masking (`mask_secret`).
- `test_data_paths.py`: Centralization of directories in `data/`, `uploads/`, `models/`, and `ensure_project_directories()`.
- `test_database.py`: CRUD operations on tickets, AD, DMP deliveries (`entregas_dmp`), indexes, `NaN` sanitization, and on-call parsers.
- `test_donations_ram.py`: Reading the `Memória RAM` column and synchronizing donations from Excel (portable `skipTest` if real `pandas`/`openpyxl` are absent).
- `test_faq_markdown.py`: `src/services/faq_markdown.py` service (SharePoint URLs, deduplication, media resolution, callouts, and standalone HTML export).
- `test_ferias.py`: Vacation period parser, date overlap detection, and schedule rules.
- `test_firewall_auth.py`: FortiGate captive portal (`fgtauth`) detection, dynamic parsing of hidden fields (`magic`, `4Tredir`), multiple retries, and reactive fallback integrated into `OTRSClient.login()`.
- `test_ml_champion_pipeline.py`: Champion model hyperparameters (`LinearSVC` + `TfidfVectorizer`), batch spaCy, feature enrichment (`compose_ticket_text`), and `retrain_ia_gridsearch` task (portable `skipTest` without `sklearn`/`pt_core_news_sm`).
- `test_no_selenium_dependency.py`: Ensures scrapers and syncs operate without a mandatory Selenium dependency.
- `test_orchestrator_and_utils.py`: `orquestrador.py` locks/duration, pagination (`pagination.py`), `dmp_patrimonio_report.py` helpers, `OTRSClient` HTTP retry, `central_db.py`, `fiscalizacao_db.py`, `preprocess_oxe.py`, and `terminal.py`.
- `test_postgres_compatibility.py`: Cross-database SQL compatibility, `ON CONFLICT DO UPDATE` upserts, and notifications between SQLite and PostgreSQL.
- `test_security_hardening.py`: SecOps validations (*fail-closed*, anti-Command/LDAP/Path Traversal injection, `0600` permissions, Zip-Bomb/100 MB protection, rate limiting).
- `test_senhas.py`: Corporate encrypted password vault CRUD and auditing.
- `test_sharepoint_downloader.py`: Authenticated hybrid download via `requests`, cookie caching, and rejection of HTML login pages.
- `test_spreadsheet_config.py`: `system_settings` ➔ `.env` ➔ default priority cascade and protection against SharePoint URL corruption.
- `test_tag_classifier.py`: Text pre-cleaning, preservation of IT terms, and classifier utilities.
- `test_ticket_enrichment.py`: Cascade enrichment of `sAMAccountName`, IP, Hostname, and Brazilian date formatting (`src/services/ticket_enrichment.py`).

### 2. `tests/services/` (Background Services and Integrations)
- `test_services.py`: Lifecycle and concurrency isolation of `BancadaCronDaemon`, registration/dispatch of `sync_ad_catalog` and `sync_sccm` tasks, temporary file purging, and WhatsApp/Evolution API client.

### 3. `tests/components/` (Streamlit Components, Caches, and UI)
- `test_components.py`: HTML report generation for OTRS and DMP, route calculation, ordinance formatting, status banners, enriched ticket modal, and bufferless button logging.
- `test_cache_suites.py`: Validation of `@st.cache_data` decorators and safe cache invalidation across tabs.

### 4. `tests/scripts/` (System Scripts, PowerShell, and Deploy)
- `test_scripts.py`: Existence of `.ps1` scripts, mandatory **UTF-8 with BOM (`utf-8-sig`)** compliance, `bancada://` protocol, SCCM queries, and security of deploy scripts (`00-iniciar.sh`, `migrar_para_producao.sh`).

### 5. `tests/integration/` (Integration, Environment, and Docs as Code Gate)
- `test_integration.py`: RFC 5545 `.ics` calendar generation, critical `.env.example` keys, and `docker-compose.yml` hardening.
- `test_docs_as_code.py`: **Automated "Docs as Code" gate** — validates absence of orphan files in `Docs/`, `# H1` titles, relative Markdown link integrity, listing of modules/daemons/utilities/tests, `.env.example` variable coverage, CLI flags in `README.md`, and symbols in `<!-- doc-ref: path::symbol -->` via AST (Python) and regex (other languages).
- `test_uv_packaging.py`: Validation of `uv` manifests (`pyproject.toml`, `.python-version`, `uv.lock`), synchronization via `uv lock --check`, corporate TLS configuration in `Dockerfile` (`/etc/uv/uv.toml`, `UV_INSECURE_HOST`, `/opt/venv`), and integration in `00-iniciar.sh`.
- `test_versioning.py`: SemVer versioning validation (`VERSION`), manifest synchronization (`pyproject.toml`), OCI labels in `Dockerfile`/`docker-compose.yml`, and requirement to update `VERSION` for functional changes in the working tree.

---

## 🧪 4. How to Run a Specific Test

```bash
# Docs as Code gate:
docker exec bancada_streamlit_app python -m unittest tests/integration/test_docs_as_code.py

# Specific unit test:
docker exec bancada_streamlit_app python -m unittest tests/unit/test_ml_champion_pipeline.py
docker exec bancada_streamlit_app python -m unittest tests/unit/test_orchestrator_and_utils.py
```
