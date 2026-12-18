🌐 **Language / Idioma:** **English** | [Português (PT-BR)](conversao_arquivos_e_validacao.pt-BR.md)

# Utilities, File Conversion, and Validation Guide

> **Scripts in:** `util/arquivos/` and `util/diagnosticos/`

---

## 🎯 1. Converting PDFs to PNG Images (`converter_pdf.py`)

In Sistema Bancada STI, some attachments, flowcharts, and ordinance/inspection documents arrive in `.pdf` format. To preview them dynamically in the interface without additional plugins, this utility converts the first page of each PDF located in the `uploads/` folder into a `.png` image.

The utility uses the `PyMuPDF` (`fitz`) library, applying a 2.0x scale matrix to preserve text legibility and sharpness.

### How to Run:
Ensure the PDFs are saved in the `uploads/` directory and execute inside the Docker container:
```bash
docker exec bancada_streamlit_app python util/arquivos/converter_pdf.py
```

---

## 📅 2. FullCalendar Event Validation (`test_json_events.py`)

The General Calendar tab aggregates into a single interactive timeline:
- IT Tickets (with ISO creation date, author, location, and note history);
- Morning and weekly on-call schedules;
- Vacations, warranties, and technical trips.

The `util/diagnosticos/test_json_events.py` script simulates loading tickets from the database and validates that all attributes expected by the FullCalendar JavaScript frontend (such as `id`, `title`, `start`, `backgroundColor`, `extendedProps`) are properly formatted with no JSON serialization errors.

### How to Run:
```bash
docker exec bancada_streamlit_app python util/diagnosticos/test_json_events.py
```

---

## ⚡ 3. Scraper and Downloader Benchmarks (`util/`)

- [`util/comparar_scrapers.py`](../../util/comparar_scrapers.py): Comparative performance benchmark between the fast HTTP OTRS collector (`otrs_scraper_fast.py`) and the legacy implementation.
- [`util/comparar_sharepoint_downloaders.py`](../../util/comparar_sharepoint_downloaders.py): Comparative benchmark of the hybrid SharePoint downloader (`sharepoint_downloader.py`) with cookie reuse vs. Playwright.

<!-- doc-ref: util/arquivos/converter_pdf.py -->
<!-- doc-ref: util/diagnosticos/test_json_events.py -->
<!-- doc-ref: util/diagnosticos/inspect_db_dates.py -->
<!-- doc-ref: util/comparar_scrapers.py -->
<!-- doc-ref: util/comparar_sharepoint_downloaders.py -->
