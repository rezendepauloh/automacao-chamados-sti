🌐 **Language / Idioma:** **English** | [Português (PT-BR)](esteira_chamados_e_scrapers.pt-BR.md)

# Ticket Pipeline and Scraping Engines Guide

> **Pipeline:** [`orquestrador.py`](../../orquestrador.py) | [`src/preprocess_chamados.py`](../../src/preprocess_chamados.py)  
> **Fast OTRS Scraper:** [`src/scrapers/otrs_scraper_fast.py`](../../src/scrapers/otrs_scraper_fast.py)  
> **CitSmart Scraper:** [`src/scrapers/citsmart_scraper.py`](../../src/scrapers/citsmart_scraper.py)  
> **SharePoint Downloader:** [`src/scrapers/sharepoint_downloader.py`](../../src/scrapers/sharepoint_downloader.py)

<!-- doc-ref: orquestrador.py::acquire_lock -->
<!-- doc-ref: orquestrador.py::release_lock -->
<!-- doc-ref: orquestrador.py::format_duration -->
<!-- doc-ref: src/scrapers/otrs_scraper_fast.py::OTRSClient -->
<!-- doc-ref: src/scrapers/otrs_scraper_fast.py::scrape_otrs_fast -->
<!-- doc-ref: src/scrapers/citsmart_scraper.py::scrape_citsmart -->
<!-- doc-ref: src/scrapers/sharepoint_downloader.py::download_sharepoint_file -->

---

## 🎯 1. How the Master Orchestrator Works (`orquestrador.py`)

The orchestrator is the central script for continuous collection and synchronization of MPMS IT support tickets, protected by a PID lock (`acquire_lock` / `release_lock`) against concurrent execution collisions.

```mermaid
flowchart TD
    A["Orchestrator Start"] --> B["1. OTRS Collection (otrs_scraper_fast.py)"]
    B --> C["2. CitSmart Collection (citsmart_scraper.py)"]
    C --> D["3. Consolidation & Cleaning (src/preprocess_chamados.py)"]
    D --> E["4. Champion AI Classification (src/tag_classifier.py)"]
    E --> F["5. Relational Sync (PostgreSQL) & Summary"]
    F --> G["End of Cycle (~1 min + new ticket counter)"]
```

### How to Run the Orchestrator:
```bash
docker exec bancada_streamlit_app python orquestrador.py
```

---

## ⚡ 2. Fast OTRS Scraper vs. Legacy (Benchmark)

Historically, the OTRS scraper used heavy browser automation (`src/scrapers/otrs_scraper.py`), prone to rendering freezes, high memory consumption, and slow execution (over 4 minutes per cycle).

The current implementation [`src/scrapers/otrs_scraper_fast.py`](../../src/scrapers/otrs_scraper_fast.py):
- Connects via a native HTTP session (`requests.Session`) with an **automatic connection retry policy** (`urllib3.util.retry.Retry` / `HTTPAdapter`), sending authenticated credentials directly to the `/otrs/index.pl` endpoint.
- Parses ticket tables using `BeautifulSoup`.
- Opens non-closed tickets in parallel via `ThreadPoolExecutor` to capture the latest articles/comments and notes.
- Writes persistent logs viewable in real time through the log expander in the Streamlit interface (`src/components/status_banner.py`).

### Comparative Benchmark (`util/comparar_scrapers.py`):
```text
======================================================================
METRIC                     FAST OTRS (HTTP)      LEGACY OTRS
======================================================================
Total Time (5 tickets)     8.95 seconds          40.29 seconds
Relative Speedup           4.5x faster in test (24x at scale)
Resource Consumption       Zero Chrome instances / 15MB RAM
Session / Timeout Failures 0% failures           Frequent in Chrome
======================================================================
```

---

## 🤖 3. CitSmart Scraper via Playwright

The CitSmart platform relies on heavy dynamic rendering as a Single Page Application (SPA).
- The [`src/scrapers/citsmart_scraper.py`](../../src/scrapers/citsmart_scraper.py) module uses Playwright with an optimized headless Chromium browser to extract ticket tables and **scrape service comments/histories** (`clean_html_comment`).
- Raw data is saved to `data/01 - Dados Brutos` before going through sanitization (`src/preprocess_chamados.py`).

---

## 📦 4. Complete Scraper Ecosystem (`src/scrapers/`)

| Module | Technology | Purpose |
| :--- | :--- | :--- |
| `otrs_scraper_fast.py` | `requests` + `BeautifulSoup` | Ultra-fast HTTP collection of OTRS tickets and notes with automatic retry |
| `otrs_scraper.py` | Legacy (reference) | Historical implementation preserved for reference/benchmarking |
| `citsmart_scraper.py` | Playwright Chromium | Extraction of the CitSmart queue and comments |
| `sharepoint_downloader.py` | HTTP Cache + Playwright | Hybrid authenticated download of corporate spreadsheets (benchmark in `util/comparar_sharepoint_downloaders.py`) |
| `oxe_scraper.py` | Playwright + REST API | Extraction of extensions and devices from the Alcatel-Lucent OXE PBX |
| `papercut_scraper.py` | Playwright Chromium | CSV export of PaperCut MF queues and MFDs |
| `plantoes_scraper.py` | Playwright + `requests` | Scraping of SIMP on-call and morning shift schedules |
| `ramais_scraper.py` | `requests` + `pdfplumber` | Tabular extraction from official Intranet extension PDFs |
| `unidades_scraper.py` | `requests` + `BeautifulSoup` | Collection of addresses and judicial districts from the MPMS institutional portal |
| `faq_scraper.py` | Playwright / SharePoint | Synchronization of the corporate manuals and FAQs knowledge base |
