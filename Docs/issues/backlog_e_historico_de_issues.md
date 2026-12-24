🌐 **Language / Idioma:** **English** | [Português (PT-BR)](backlog_e_historico_de_issues.pt-BR.md)

# Backlog, Delivery History, and Roadmap

> **Last Updated:** December 2026  
> **System:** Bancada STI — Public Prosecutor's Office of the State of Mato Grosso do Sul (MPMS)  
> 📜 *To consult the detailed history of previous development cycles (#1 to #12), see [historico_sprints_legadas.md](historico_sprints_legadas.md).*

---

## 🏆 1. Recent Improvements and Delivery History

### 🚀 Milestone: Docs-as-Code Governance, REST API, Markdown FAQs & OXE (Dec/2026)
- [x] **Isolated REST API (`src/api/`):** ASGI FastAPI + Uvicorn + Pydantic v2 service in a dedicated container (`bancada_api_server:8510`) with *fail-closed* authentication, per-IP rate limiting, automatic OpenAPI 3.0.3/Swagger (`/docs`), and coexisting Offline-First Vanilla JS PWA prototype (`web/` — Phases 0–4 on branch `feat/fastapi-pwa-migration`, tracked in [Issue #3](https://github.com/rezendepauloh/automacao-chamados-sti/issues/3)).
- [x] **Initial Migration & Continuous WSL → WSL Deploy:** Scripts [`util/deploy/migrar_para_producao.sh`](../../util/deploy/migrar_para_producao.sh), `./00-iniciar.sh --deploy`, and [`util/rede_firewall/configurar_portproxy_firewall.ps1`](../../util/rede_firewall/configurar_portproxy_firewall.ps1).
- [x] **Markdown Manuals & Standalone HTML Export (`src/services/faq_markdown.py`):** Integration with the SharePoint `Manuais Markdown` library, deduplication, media/callout resolution, and self-contained `.html` export.
- [x] **OXE Telephone Exchange — Available Extensions & Official Ranges (`src/tabs/central_telefonica.py`):** Automatic numeric gap detection, custom range support, and real-time cross-referenced **Official Ranges by Unit** subtab.
- [x] **Incremental Donations, DMP Deliveries & OTRS Retry:** Incremental donation synchronization, `entregas_dmp` table, advanced filters in HTML reports, automatic retry in `otrs_scraper_fast.py`, and persistent log expander in the UI.
- [x] **Automated "Docs as Code" Gate (`tests/integration/test_docs_as_code.py`):** Continuous validation of relative links, orphan files in `Docs/`, H1 titles, `.env.example` variables, CLI flags, and `<!-- doc-ref: ... -->` references via AST/regex.

### 🚀 Milestone: Architecture Modernization and AI Engineering (Nov/2026)
- [x] **Fast HTTP OTRS Scraper (`src/scrapers/otrs_scraper_fast.py`):**
  - Replacement of heavy automation with a native multithreaded HTTP session (`requests` + `BeautifulSoup`).
  - Reduced ticket extraction time from minutes to under 10 seconds (~24x faster).
  - Live capture of notes and comments for in-progress tickets via parallelism (`ThreadPoolExecutor`).
- [x] **AI Pipeline Acceleration and Champion Model (`src/tag_classifier.py`):**
  - Batch spaCy optimization (`clean_texts_batch`) with slow components disabled.
  - Locked champion model `LinearSVC` with `TfidfVectorizer` (F1 ~ 0.8423) for routine runs, cutting training time to fractions of a second.
  - Implementation of a monthly scheduled task (`retrain_ia_gridsearch`) in the Cron Daemon for deep recalibration via `GridSearchCV`.
  - Feature enrichment combining Title, Unit, Description, and Comments (`compose_ticket_text`).
- [x] **Transition to Hybrid PostgreSQL & SQLite Database:**
  - Successful migration of over 16,000 records to a PostgreSQL 15 container (`bancada_postgres_db`).
  - Resilient pooled connection manager with automatic fallback in `src/database/connection.py`.
- [x] **Resilient Security Vault (`src/crypto_utils.py`):**
  - Protection against environment-switch failures: incompatible tokens do not block authentication and gracefully fall back to keyring and environment variables.
- [x] **Standardization for Autonomous Agents (`AGENTS.md`):**
  - Definition of the Mandatory 4-Step Engineering Cycle: Evaluate -> Plan -> Test -> Document + Definition of Done.
  - Complete restructuring of documentation under the unified `Docs/` standard.
- [x] **Ticket Modal Upgrade & Cascade Enrichment (`src/tabs/chamados.py`, `src/services/ticket_enrichment.py`):**
  - Automatic display of `sAMAccountName` in parentheses after the user's name (via `id_cliente`, `ad_cache_users`, `sccm_cache_users`, and LDAP fallback).
  - Cascade discovery of Source IP and Hostname (text/comments, asset tag, `sccm_cache_devices`, `ad_cache_computers`, ticket history, DNS/rDNS, and live SCCM) with guaranteed final fallback to `N/A`.
  - Display of creation and update dates in Brazilian format `dd/mm/aaaa hh:mm:ss` and balanced repositioning of accordions in the modal.

---

## 📌 2. Backlog and Next Steps (Roadmap)

### Short Term (Operations & Performance):
- [ ] Implement direct vector PDF export of donation terms via Playwright in the redistribution module.
- [ ] Add dynamic relative date filters ("Last 7 days", "Current month") to the dashboard's analytical charts.
- [ ] Create a visual alert in the interface when there are VIP tickets or tickets with over 48h without activity.

### Medium Term (Infrastructure & Integrations):
- [ ] Microsoft Teams webhook integration to send IT on-call reports on weekends.
- [ ] Automate periodic remote workstation auditing via WMI/SCCM for proactive detection of drives with imminent failure.
- [ ] Expand the technical FAQ catalog with vector semantic search.
