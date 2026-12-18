🌐 **Language / Idioma:** **English** | [Português (PT-BR)](central_telefonica_oxe_e_ramais.pt-BR.md)

# Alcatel-Lucent OXE PBX and Extension Catalog Guide

> **Scrapers:** [`src/scrapers/oxe_scraper.py`](../../src/scrapers/oxe_scraper.py) | [`src/scrapers/ramais_scraper.py`](../../src/scrapers/ramais_scraper.py)  
> **Preprocessing:** [`src/preprocess_oxe.py`](../../src/preprocess_oxe.py)  
> **DAOs:** [`src/database/central_db.py`](../../src/database/central_db.py) | [`src/database/ramais_db.py`](../../src/database/ramais_db.py)  
> **Streamlit Interface:** [`src/tabs/central_telefonica.py`](../../src/tabs/central_telefonica.py) | [`src/tabs/unidades.py`](../../src/tabs/unidades.py)  
> **Unit Tests:** [`tests/unit/test_central_telefonica_missing.py`](../../tests/unit/test_central_telefonica_missing.py)

<!-- doc-ref: src/tabs/central_telefonica.py::OFFICIAL_EXTENSION_RANGES -->
<!-- doc-ref: src/tabs/central_telefonica.py::get_unit_for_extension -->
<!-- doc-ref: src/tabs/central_telefonica.py::build_official_ranges_status_df -->
<!-- doc-ref: src/tabs/central_telefonica.py::find_missing_extensions -->
<!-- doc-ref: src/tabs/central_telefonica.py::summarize_missing_by_range -->
<!-- doc-ref: src/tabs/central_telefonica.py::merge_registered_and_missing -->
<!-- doc-ref: src/preprocess_oxe.py::preprocess_oxe -->
<!-- doc-ref: src/database/central_db.py::get_central_telefonica_df -->

---

## 🎯 1. Overview

The telephony subsystem of Sistema Bancada STI combines two complementary sources:
1. **Alcatel-Lucent OXE PBX (`central_telefonica`):** Technical inventory extracted directly from the PBX internal API via Playwright (`src/scrapers/oxe_scraper.py`) and normalized by `src/preprocess_oxe.py`, containing station type (*IP Phone*, *Softphone*, *Analog*, *Virtual*), IP address, MAC Address, Rack/Board/Terminal, and cost center.
2. **Institutional Extension Catalog (`ramais_mpms`):** Automatically extracted from official Intranet PDFs by `src/scrapers/ramais_scraper.py` using `pdfplumber` and persisted in `src/database/ramais_db.py`.

---

## 🔢 2. Available Extension Detection and Numeric Gaps

To speed up the creation of new extensions without collisions or manual lookup in the OXE terminal, the [`src/tabs/central_telefonica.py`](../../src/tabs/central_telefonica.py) tab implements:
- **Automatic detection per active hundred-block (`find_missing_extensions`):** Identifies gaps among registered extensions in each active range (e.g., `2001..2009` jumping to `2015` highlights `2010..2014` as `Disponível para Criação` / Available for Creation).
- **Custom range lookup:** Accepts arbitrary start/end bounds (including free endpoints and tolerating inverted bounds, with protection against spans larger than `MAX_CUSTOM_RANGE_SPAN = 10000`).
- **Ordered merge (`merge_registered_and_missing`):** Interleaves existing and available extensions in strict numeric order for continuous display in the table.
- **Range summary (`summarize_missing_by_range`):** Groups capacity, registered counts, and summarized gaps by interval (`format_gap_ranges`).

---

## 🏢 3. Official Ranges by Unit

The `OFFICIAL_EXTENSION_RANGES` constant maps the official numbering blocks by building/district (PGJ 1 to 4, PJCHA, PJCGR, PJESP, Corumbá, and Três Lagoas). The `build_official_ranges_status_df()` function cross-references these blocks with the extensions registered in OXE to display in the **Ranges Oficiais por Unidade** (Official Ranges by Unit) subtab:
- Total range capacity and registered vs. available count;
- Occupancy percentage (`Ocupação (%)`);
- Suggested **Primeiro Livre** (First Free) extension for immediate allocation;
- Consolidated gap list and direct export to Excel.

---

## ⚙️ 4. Environment Variables and Scheduling

- `OXE_URL`, `OXE_USER`, and `OXE_PASS` (optional in `.env` / encrypted vault).
- Automatic tasks in `BancadaCronDaemon`: `sync_oxe` and `sync_ramais` (run periodically every 7 days).

---

## 🧪 5. Automated Validation

```bash
docker exec bancada_streamlit_app python -m unittest tests/unit/test_central_telefonica_missing.py
```
