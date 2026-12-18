🌐 **Language / Idioma:** **English** | [Português (PT-BR)](historico_sprints_legadas.pt-BR.md)

# 🧭 General Context of the Bancada System — STI Ticket Automation

> **Living Context Document & Evolutionary Roadmap**  
> **Last Updated:** 02/10/2026  
> **Purpose:** Serve as a unified central reference to align the current state of the architecture, delivered modules, and design decisions, and to guide the next stages of development and bug resolution.

---

## 🏛️ 1. System Overview

The **Bancada STI System** is a corporate platform developed for the Information Technology team of the Public Prosecutor's Office of the State of Mato Grosso do Sul (MPMS). The system automates the extraction, unification, intelligent processing, and visualization of technical tickets, integrating multiple data sources (OTRS, CitSmart, OXE Telephone Exchange, Active Directory, SCCM, PaperCut, and SIMP).

### 🛠️ Core Technology Stack
- **Interface / Dashboard:** Python 3.11+, Streamlit (modern multi-tab architecture, modular components `subtabs`, `metric_cards`, `calendar`).
- **Relational Persistence:** Local SQLite in WAL mode (`chamados.db`) and corporate PostgreSQL support via Docker.
- **Credential Security:** Symmetric Fernet encryption (AES-128-CBC + HMAC-SHA256) in `crypto_utils.py` with persistent `python_keyring` vault.
- **Containers & Orchestration:** Docker Compose (`web`, `db` PostgreSQL, and `evolution-api` for WhatsApp).
- **Windows/WSL Integration:** Local Protocol Handler `bancada://` triggering native PowerShell scripts (`bancada-launcher.ps1`, `sccm_sync.ps1`, etc.).

---

## 🧩 2. Implemented Modules and Features

### A. IT Tickets (OTRS, CitSmart & OXE Exchange)
- **Automated Scraping:** Dedicated collectors (`otrs_scraper.py`, `citsmart_scraper.py`, and `oxe_scraper.py`) with relational persistence.
- **Cleaning & NLP:** Removal of greetings/signatures, closure of missing tickets (`close_missing_tickets_by_base`), and intelligent remote support routing (e.g., Costa Rica -> Ricardo Brandão II).
- **AI Classification:** Machine Learning pipeline (TF-IDF + Naive Bayes / SVM) for automatic categorization by support TAGs.
- **Interactive Table & Modal (`@st.dialog`):** Detailed ticket sheet with executive summary, requester data, physical location, note history, and real-time editing of title and location.

### B. Asset & Infrastructure Management
- **Active Directory (LDAP):** Tree org chart of Organizational Units (OUs), user accounts with PaperCut RFID badge (`pager`), computer/server inventory, and remote actions (RDP, C$, Ping).
- **MECM/SCCM Inventory:** Relational cache of devices (`SMS_R_System`), users, and collections, with official remote control launcher (`CmRcViewer.exe`) and PowerShell synchronizer.
- **OXE Telephony & Extensions:** Inventory of analog/IP extensions, direct lines, trunks, and quick search by user/department.
- **PaperCut Printers:** Monitoring of print servers, queue status, and page counters.

### C. Operational Support & Logistics
- **On-Call Schedules (SIMP):** Daily morning on-call and weekly standby schedules, with detection and highlighting of workbench technicians.
- **Contracts & Warranties:** Tracking of active IT equipment warranties.
- **Inspection & Ordinances:** Monitoring of official publications and designations of technical inspectors.
- **Travel Control:** Scheduling of technical trips to interior judicial districts.
- **Master Calendar (FullCalendar v6):** Integrated calendar displaying tickets, on-call shifts, trips, and warranties with RFC 5545 `.ics` export.
- **WhatsApp Notifications:** Dispatch of on-call notices and alerts via Evolution API.

### D. Quality & Automated Testing
- **Unified Suite (`tests/run_all.py`):** 29 automated tests covering database, cryptography, services, UI components, PowerShell scripts, and integrations, with a colored ANSI runner and execution via `./00-iniciar.sh --tests` or from the menu (option `6`).

---

## 🎯 3. Current Focus & Next Steps

### ✅ Completed: Definitive Resolution of the Source IP and Hostname Bug in Modals
- **Status:** **Resolved and Validated (100% of tests passing)**.
- **Deliverables:**
  1. **Null Value Sanitization in the UI ([`src/tabs/chamados.py`](../../src/tabs/chamados.py)):**
     - Created local helper `_sanitize_val()` that intercepts `float('nan')`, `"nan"`, `None`, `null`, or empty strings, cleanly displaying `N/A`.
     - Added real-time dynamic enrichment when `ip_origem` or `hostname` are missing on the ticket opened in the modal.
     - Added instant remote action buttons (`bancada://run?tool=cmrc` and `bancada://run?tool=rdp`) when the machine or IP is identified.
  2. **Lookup and Fallback in the SCCM Relational Cache ([`src/database/sccm_db.py`](../../src/database/sccm_db.py) and [`src/config.py`](../../src/config.py)):**
     - Created [`get_device_by_user()`](../../src/database/sccm_db.py) searching by `last_logon_user` in `sccm_cache_devices`, prioritizing active machines and internal `10.x` network IPs.
     - Integrated transparent lookup at the start of [`fetch_sccm_data()`](../../src/config.py), allowing data to be obtained instantly even without a direct WMI/CIM connection or in container environments.
     - Created [`update_ticket_device_info()`](../../src/database/tickets_db.py) to persist the enriched IP/Hostname in SQLite.
  3. **Database Save Routine and Scrapers ([`src/database/tickets_db.py`](../../src/database/tickets_db.py), [`src/preprocess_chamados.py`](../../src/preprocess_chamados.py), [`citsmart_scraper.py`](../../src/scrapers/citsmart_scraper.py), and [`otrs_scraper.py`](../../src/scrapers/otrs_scraper.py)):**
     - [`save_tickets_to_db()`](../../src/database/tickets_db.py) sanitizes all entries before writing, enriching new or updated tickets via the SCCM cache and preserving existing data.
     - Scrapers and preprocessing scripts now include `.fillna("")` and cache sanitization so no `NaN` value is generated or written to intermediate files or the database.
  4. **Automated Tests ([`tests/unit/test_database.py`](../../tests/unit/test_database.py)):**
     - New unit tests added (`test_sccm_get_device_by_user` and `test_tickets_save_nan_sanitization_and_enrichment`), raising the suite to 29 tests executed with 100% success.

### ✅ Completed: Definitive Resolution of the 'nan' and 'Não encontrado no AD' Location Bug
- **Status:** **Resolved and Validated (100% of 30 tests passing)**.
- **Deliverables:**
  1. **Location Classification and Composition ([`src/tag_classifier.py`](../../src/tag_classifier.py)):**
     - Created `_clean_loc()` function in the physical location fallback to intercept `nan`, `none`, `null`, `n/d`, and gender variations such as `"Não encontrado no AD"` and `"Não encontrada no AD"`.
     - Prevents incorrect concatenation `"nan - Não encontrado no AD"`, setting it to `"Não identificada"` or using the valid existing part.
  2. **Sanitization on Database Load and Persistence ([`src/database/tickets_db.py`](../../src/database/tickets_db.py)):**
     - In `save_tickets_to_db()`, null values or AD lookup errors are handled before INSERT/UPDATE.
     - In `load_data()`, filters sanitize `cidade_predio`, `unidade`, and `localidade_fisica`, ensuring residual strings never reach DataFrames or the graphical interface.
  3. **Modal Interface and Manual Editing ([`src/tabs/chamados.py`](../../src/tabs/chamados.py)):**
     - Sanitization in `show_ticket_details()` for clean display of `Localidade: Não identificada` when missing.
     - Inputs in the "Editar Localização Manual" expander now use `_sanitize_val()`, preventing text fields from opening pre-filled with the literal text `"nan"`.
  4. **Production Cleanup and Migration Scripts ([`util/limpeza_banco/limpar_localidades_nan.sql`](../../util/limpeza_banco/limpar_localidades_nan.sql) and [`util/limpeza_banco/limpar_localidades_nan.py`](../../util/limpeza_banco/limpar_localidades_nan.py)):**
     - Created SQL and Python scripts ready for execution in staging and production environments, sanitizing existing tickets in `chamados.db`.
  6. **Standardization of Campo Grande Buildings without Sub-sectors (`src/manual_entries.py`):**
     - PGJ IP ranges (e.g., `10.111.144.0/24` and `10.111.145.0/24`) were standardized to `"Campo Grande - PGJ"` instead of appending sector suffixes (`" - CI"` or `" - STI"`), keeping the physical location clean and consistent with the building list.
     - Updated cleanup scripts (`limpar_localidades_nan.sql` and `limpar_localidades_nan.py`) to normalize legacy tickets with duplicate suffixes.
  7. **Standardization of Interior Judicial Districts ([`src/tag_classifier.py`](../../src/tag_classifier.py)):**
     - The fallback logic now directly assigns the clean district/city to `Localidade física` (e.g., `Terenos`, `Paranaíba`, `Cassilândia`, `Ivinhema`) without concatenating the internal prosecutor's office name (e.g., `1ª PJ de Terenos`), leaving the PJ specification exclusively in the `Unidade` field and filter.

### ✅ Completed: Intelligent Title Generation for Untitled Tickets (CitSmart)
- **Status:** **Resolved and Validated (100% of 33 tests passing)**.
- **Deliverables:**
  1. **Description Analysis and Title Synthesis ([`src/tag_classifier.py`](../../src/tag_classifier.py)):**
     - Implemented [`generate_synthetic_title(tag, description)`](../../src/tag_classifier.py), combining the `TAG` predicted by the Scikit-Learn model (SVM / ComplementNB) with Natural Language Processing (NLP).
     - Strips HTML tags, entities, compound greetings ("Bom dia Prezados", "Olá tudo bem"), and bureaucratic preambles ("Por determinação do Promotor...", "solicito a...", "venho por meio deste solicitar...").
     - Isolates the core noun clause of the issue or request, composing objective titles such as `[IMPRESSORA] Instalação da impressora PRT-5394 no setor` or `[INSTALAÇÃO HARDWARE] Instalação do Microcomputador Pat. 80700`.
  2. **Preservation of Native Titles and Manual Edits:**
     - [`generate_missing_titles(df)`](../../src/tag_classifier.py) acts exclusively on records where the `Título` column is empty or null, ensuring native OTRS titles remain intact.
     - [`save_tickets_to_db()`](../../src/database/tickets_db.py) checks whether the ticket already has a title (or a manual edit saved via UI modal) so it is never overwritten with blank data.
  3. **Database Migration and Update:**
     - Integrated into [`util/limpeza_banco/limpar_localidades_nan.py`](../../util/limpeza_banco/limpar_localidades_nan.py) so all databases (including production) can retroactively populate empty titles.

### ✅ Completed: Strict Shielding of Maintenance Queues (OTRS & CitSmart)
- **Status:** **Resolved and Validated (100% of 33 tests passing)**.
- **Deliverables:**
  1. **Direct OTRS Navigation ([`src/scrapers/otrs_scraper.py`](../../src/scrapers/otrs_scraper.py)):**
     - The scraper navigates directly to `QueueID=11` (STI Maintenance) with a safe fallback to `QueueID=0`, ensuring queue ticket exclusivity.
  2. **Strict DOM Validation and Group Filter in CitSmart ([`src/scrapers/citsmart_scraper.py`](../../src/scrapers/citsmart_scraper.py)):**
     - Identified that the CitSmart backend returned XHR responses with 100 items without the group key populated in the JSON.
     - Implemented bidirectional cross-referencing: the scraper reads the IDs rendered in the DOM table (`#table tbody tr`) of the selected queue (`copilot_novo` / `[N1] Manutenção`) and strictly filters captured tickets, discarding any extraneous tickets from other teams.
     - Immediate discard of automated tickets (`Monitoramento Adm MPMS` and `Adm Ticket Por Email`) in both the scraper and [`save_tickets_to_db()`](../../src/database/tickets_db.py).
  3. **Sanitization and Reorganization of Utilities ([`util/`](../../util/)):**
     - Scripts organized into subfolders (`limpeza_banco/`, `migracoes/`, `diagnosticos/`, `arquivos/`, `docs/`) with standardized Markdown documentation for Bash execution (Linux / WSL / Red Hat).
     - SQLite database purged, accurately matching the team's volume (52/53 OTRS + 19 CitSmart).

---

### ✅ Completed: SCCM Tab Optimization & Intelligent Windows 11 Normalization
- **Status:** **Resolved and Validated (100% of 36 tests passing)**.
- **Deliverables:**
  1. **Migration of Filters, Searches, and Pagination to the Sidebar ([`src/tabs/sccm.py`](../../src/tabs/sccm.py)):**
     - Search inputs, selection controls, and the universal items-per-page selector (`render_items_per_page_selector`) dynamically contextualized in `st.sidebar` for all subtabs (`💻 Dispositivos`, `👤 Usuários`, `📁 Coleções de Dispositivos`, `👥 Coleções de Usuários`, and `🛡️ Configurações & Conformidade`).
     - Full pagination integration via [`src/components/pagination.py`](../../src/components/pagination.py) with navigation bar (`render_pagination_controls`), support for `10, 25, 50, 100, "Todos"` records, and selection persistence in the quick actions modal.
     - The main area now highlights KPI metric cards, full data tables, and instant remote actions (`bancada://run?tool=cmrc`, `rdp`, `explorer`, `ping`) with maximum visibility.
  2. **Technical Detection and Normalization of Windows 11 by Build ([`src/database/sccm_db.py`](../../src/database/sccm_db.py)):**
     - Created `extract_windows_build(os_version)` and `normalize_os_name(os_name, os_version)`.
     - Addressed the SCCM `SMS_R_System` class limitation (which reports "Microsoft Windows NT Workstation 10.0" due to shared NT 10.0 kernel):
       * `Build >= 22000` (e.g., 26100, 26200, 22631, 22621) normalized to `"Windows 11"`.
       * `Build < 22000` (e.g., 19045) normalized to `"Windows 10"`.
       * Servers normalized to `"Windows Server 2022"`, `"Windows Server 2019"`, `"Windows Server 2016"`, `"Windows Server 2025"`, etc.
     - Implemented idempotent migration routine `migrate_sccm_os_normalization()` executed at table startup, sanitizing over 2,450 workstations in the local relational cache.
     - `save_sccm_devices()` and `get_sccm_devices_df()` hardened with automatic normalization.
  3. **Expansion of the Computer Technical Sheet & Hardware Modal ([`src/tabs/sccm.py`](../../src/tabs/sccm.py)):**
     - Modal reconfigured to `@st.dialog(..., width="large")`, providing a wide, clean executive view.
     - Panel divided into 3 specification columns:
       * **Hardware & Components:** Manufacturer, Machine Model, Processor (CPU), RAM Memory, and Disks/Storage (with capacity and free space).
       * **System & Agent:** Normalized Operating System, Build Version, SCCM Client Version, Last Check-in, and Resource ID.
       * **Network & Domain:** IP(s), MAC Address, AD Site, and corporate Domain.
     - Added **Bancada Remote Diagnostics** button (`bancada://run?tool=analisador&host={name}`) alongside CmRcViewer, RDP, Explorer C$, and Ping Test.
     - Enriched [`src/scripts_powershell/sccm_sync.ps1`](../../src/scripts_powershell/sccm_sync.ps1) to query `SMS_G_System_COMPUTER_SYSTEM`, `SMS_G_System_PROCESSOR`, and `SMS_G_System_LOGICAL_DISK`, persisting into the new hardware columns in [`src/database/sccm_db.py`](../../src/database/sccm_db.py).
   4. **Hardware Model Aliases and Dynamic Model Filter ([`src/database/sccm_db.py`](../../src/database/sccm_db.py) & [`src/tabs/sccm.py`](../../src/tabs/sccm.py)):**
      - Centralized documented `HARDWARE_MODEL_ALIASES` dictionary for converting Lenovo/Dell Machine Types / MTMs (e.g., `11DUSD3R00` -> `"Lenovo ThinkCentre M70q Gen 2"`, `12TES8R800` -> `"Lenovo ThinkCentre M70q Gen 5"`, `20W1S6CB00` -> `"Lenovo ThinkPad T14 Gen 1"`, etc.).
      - `normalize_hardware_model()` function with exact and MTM prefix matching, paired with startup migration routine `migrate_sccm_model_aliases()`.
      - New dynamic `<select>` filter in the sidebar (`st.sidebar.selectbox` "⚙️ Modelo de Hardware") automatically populated with models existing in the database.
      - Smart search in sidebar and SQL (`get_sccm_devices_df()`): simultaneous search by Hostname, User, IP, commercial Model, Manufacturer, and original MTM code (including inside `raw_json`).
      - In the wide modal, mapped models display the friendly commercial name accompanied by the discreet factory code (e.g., *Lenovo ThinkCentre M70q Gen 2 (11DUSD3R00)*).
   5. **Date and Time Standardization in Brazilian Format (DD/MM/AAAA HH:MM:SS) ([`src/tabs/sccm.py`](../../src/tabs/sccm.py)):**
      - Created helper function `format_sccm_datetime()`, performing resilient parsing of SCCM WMI/CIM timestamps (e.g., `20260929080059.657000+***`) and ISO-8601 into the Brazilian mask `DD/MM/AAAA HH:MM:SS`.
      - Applied in **Device and User Collections** tables (*Última Atualização* column), in the **Compliance** subtab (*Última Atividade* column), and in the **Technical Sheet** modal (*Último Check-in*).
   6. **Validation and Automated Tests ([`tests/unit/test_database.py`](../../tests/unit/test_database.py) & [`tests/components/test_components.py`](../../tests/components/test_components.py)):**
      - Added tests `test_sccm_os_normalization_and_build_detection`, `test_sccm_hardware_model_aliases_and_filter`, and `test_format_sccm_datetime`.
      - Unified test suite (`tests/run_all.py`) running 100% green (**36 tests passing**).

### ✅ Completed: Operational Stabilization, Housekeeping, and Credential Resilience
- **Status:** **Resolved and Validated (100% of 39 tests passing)**.
- **Deliverables:**
  1. **Resolution of Cron Daemon Exception (`'dict' object has no attribute 'to_dict'`) ([`src/services/cron_scheduler.py`](../../src/services/cron_scheduler.py)):**
     - The error occurred during the daemon's continuous loop due to `.to_dict()` incompatibility when iterating over DataFrames in test mock environments or native structures.
     - Implemented defensive polymorphic conversion (`hasattr(row, "to_dict")` with fallback to `dict(row)`).
     - Updated universal mock [`tests/test_helpers.py`](../../tests/test_helpers.py) with `MockSeries(dict)` class implementing `.to_dict()` and full compatibility with real pandas.
     - Also protected row conversion points in [`src/tabs/central_telefonica.py`](../../src/tabs/central_telefonica.py), [`src/tabs/sccm.py`](../../src/tabs/sccm.py), [`src/tabs/unidades.py`](../../src/tabs/unidades.py), and [`src/scrapers/papercut_scraper.py`](../../src/scrapers/papercut_scraper.py).
  2. **Resilient Credential Handling and Cross-Environment Portability ([`src/crypto_utils.py`](../../src/crypto_utils.py)):**
     - Added strict integrity validation for Fernet keys (`_is_valid_fernet_key()`), automatically generating a new master key if `.secret.key` is corrupted or `APP_SECRET_KEY` is invalid, preventing fatal crashes (`ValueError`).
     - Implemented detection of incompatible Fernet tokens (`is_fernet_token()`), logging guidance (`logger.warning`) instead of passing invalid encrypted strings to AD/OTRS/CitSmart authentication attempts when migrating the database to another machine without the original key.
     - Expanded suite in [`tests/unit/test_crypto.py`](../../tests/unit/test_crypto.py) with tests for corrupted keys and legacy tokens.
  3. **Housekeeping of Silent Exceptions and Structured Logging:**
     - Cleaned up `except: pass` and `except Exception: pass` blocks in [`src/tabs/active_directory.py`](../../src/tabs/active_directory.py) (exporting users and machines to Excel via openpyxl), [`src/tabs/chamados.py`](../../src/tabs/chamados.py) (persisting machine network data on tickets), and [`src/database/cron_db.py`](../../src/database/cron_db.py) (default task fallback).
  4. **Expansion of Automated Tests:**
     - Added tests for `BancadaCronDaemon` in [`tests/services/test_services.py`](../../tests/services/test_services.py).
     - Unified test suite (`python3 tests/run_all.py`) running at **100% pass rate (39 tests)** in ~196ms.
  5. **Restoration of Map Editing and Mesh Controls ([`src/tabs/mapas.py`](../../src/tabs/mapas.py)):**
     - Identified that during the migration to modular tabs, Leaflet buttons in the top-right corner (`topright`), below the fullscreen button, were not being instantiated.
     - Restored buttons:
       - `MeshToggleControl` (`👁️`): Toggles visibility of the pathfinding mesh and nodes (`debugLayer`).
       - `DevModeControl` (`🛠️`): Toggles map edit mode, enabling `crosshair` cursor, `draggable` elements, edit popups, and node/pin creation on click.
       - `SaveControl` (`💾`): Save changes button appearing dynamically in dev mode and syncing via HTTP POST (`http://localhost:8099/save_config`) with SQLite and the physical JSON.
     - Restored global interaction functions (`saveConfigToDb`, `saveDevElement`, `connectToLastNode`, `removeNode`, `removePin`, `removeEdge`, `updateNode`, `updatePin`, `setLastNode`).
  6. **Support for the "Chamado Diária" Column in Trips ([`src/tabs/viagens.py`](../../src/tabs/viagens.py)):**
     - Added `chamado_diaria TEXT` column to the `viagens` table in [`src/database/viagens_db.py`](../../src/database/viagens_db.py) with defensive migration routine (`PRAGMA table_info` + `ALTER TABLE`).
     - Resilient reading and normalization of the column from the official Excel spreadsheet (`Chamado Diária`, `Chamado Diaria`, `Diária`).
     - Added the column to the interactive table in the Trips tab with `st.column_config.TextColumn("💵 Chamado Diária")`, text search filter, Excel export, master calendar `extendedProps` ([`src/components/calendar.py`](../../src/components/calendar.py) and [`src/tabs/calendario_geral.py`](../../src/tabs/calendario_geral.py)), `.ics` export ([`src/services/ics_export.py`](../../src/services/ics_export.py)), and WhatsApp messages ([`src/syncs/sync_whatsapp_scheduler.py`](../../src/syncs/sync_whatsapp_scheduler.py)).
     - Adjusted the trip configuration modal to `width="large"`.
     - Test suite expanded to 40 tests (100% passing).
  7. **Chronological Sorting of Trip Dates ([`src/tabs/viagens.py`](../../src/tabs/viagens.py)):**
     - Fixed click-to-sort behavior on "Saída" and "Retorno" headers in the trips table, which previously sorted alphabetically because they were Brazilian-formatted strings (`DD/MM/YYYY`).
     - Converted columns to native `datetime` objects (`data_saida` and `data_retorno`) from `saida_iso`/`retorno_iso` with resilient fallback parsing of `saida_br`/`retorno_br`.
     - Configured `st.dataframe` with official `st.column_config.DateColumn("📅 Saída", format="DD/MM/YYYY")` and `st.column_config.DateColumn("🏁 Retorno", format="DD/MM/YYYY")`, ensuring strictly chronological ascending/descending sorting with friendly Brazilian display and standardized Excel export.
  8. **Chronological Sorting of SCCM Tables ([`src/tabs/sccm.py`](../../src/tabs/sccm.py)):**
     - Fixed click-to-sort behavior on "Última Atualização" (Device and User Collections subtabs) and "Última Atividade" (Settings & Compliance subtab) headers.
     - Created helper function `parse_sccm_datetime(val)` that parses CIM/WMI dates (e.g., `YYYYMMDDHHmmss.microsec+tz`), ISO-8601, and common variants into native `datetime`/`Timestamp` objects.
     - Tables now use `st.column_config.DatetimeColumn(format="DD/MM/YYYY HH:mm:ss")`, allowing strictly chronological sorting (year, month, day, hour) instead of lexical string sorting.
     - Updated unit tests in [`tests/components/test_components.py`](../../tests/components/test_components.py) covering both `format_sccm_datetime` and `parse_sccm_datetime`.

   9. **Stabilization of the FAQ Reader, Authenticated Media, and Test Suite ([`src/tabs/links_faqs.py`](../../src/tabs/links_faqs.py)):**
      - **Diagnosis of Broken Images (HTTP 401 Unauthorized):** SharePoint Online tutorial screenshots require corporate session cookies (`rtFa`, `FedAuth`, etc.). When loading the page in Streamlit at `localhost:8501`, the browser enforces strict SameSite/CORS restrictions on cross-origin `<img>` requests, blocking cookies and causing 401 errors.
      - **Automatic Cookie Extraction & Per-Tutorial Folder Organization:**
        * Created a mechanism that extracts authenticated corporate SharePoint cookies directly from the Firefox user profile (`/mnt/c/Users/<usuario_windows>/.../cookies.sqlite`) and stores them securely in `uploads/faq/sharepoint_cookies.json`.
        * **Standardized Folder Structure per Tutorial:** Instead of saving loose files in the root, both images and videos have dedicated subfolders (`uploads/faq/imagens/<slug_tutorial>/` and `uploads/faq/videos/<slug_tutorial>/`), ensuring uniform mirrored organization.
        * Implemented automatic defensive migration: files previously downloaded to the root were relocated to their respective tutorial folders.
        * The **Image Gallery** and **Video Tab** group and display media by tutorial folder with dynamic counters, integrated carousel, and intranet shortcuts.
        * Implemented [`ensure_sharepoint_image_cached()`](../../src/tabs/links_faqs.py), [`ensure_sharepoint_video_cached()`](../../src/tabs/links_faqs.py), [`get_image_as_base64()`](../../src/tabs/links_faqs.py), and [`get_video_as_base64()`](../../src/tabs/links_faqs.py), which inject base64 Data URIs directly into the FAQ reader HTML, eliminating 401s and ensuring 100% offline reading and video playback.
        * **Elimination of Blank Space in SharePoint Videos:** Resolved empty placeholder issues (`aria-busy="true"` with `min-height: 694px` from `DocumentEmbedWebPart`) by mapping SharePoint REST API calls (`CanvasContent1`), enriching HTML content in the local relational database, and replacing placeholders with styled responsive native `<video controls>` players (`.sp-video-card`).
        * **Smart Handling of Heavy Videos (>75MB):** High-definition videos of hundreds of megabytes (such as the *Lenovo T14* workbench video at 514MB) overloaded browser memory when injected directly as base64 via DOM. For these cases, the system displays a highlighted card with a dual shortcut: instant opening in the OS local player / VLC (`bancada://run?tool=vlc&target=...`) and a corporate shortcut to Microsoft Stream Online, while smaller videos (such as *HP Elitedesk 800 G5* at 41MB and the printer video at 8MB) continue playing directly in the modal via HTML5 player.
        * **`tool=vlc` Support in Protocol Handler ([`src/protocol_handler/bancada-launcher.ps1`](../../src/protocol_handler/bancada-launcher.ps1)):** Exempted the mandatory `host` parameter for `vlc` and `player` tools, added automatic translation of Docker container paths (`/app/...`) to Windows/WSL UNC network paths (`\\wsl.localhost\Ubuntu-26.04\...`), automatic detection of the VLC executable (`vlc.exe`), or direct fallback to the default Windows media player.
        * **SharePoint URL Mapping Fix:** Handled URL-encoded link discrepancies (`%20` vs space) in the webpart extraction routine and fixed the *HP Elitedesk 800 G5* video link, which pointed to a non-existent generic SharePoint link.
        * **Generalization and Universal Normalization of Media URLs:** Implemented [`normalize_sharepoint_url()`](../../src/tabs/links_faqs.py) which resolves relative paths and properly encodes special characters and spaces (`quote/unquote`) in both images (`<img>`, `.imagePlugin`) and videos (`.sp-video-embed`, `controldata`).
        * **Automatic Cleanup of Avatars and Placeholders:** Removal of author profile images (`userphoto.jpg`), Office CDN font/icon libraries, and residual empty containers across all 36 FAQ pages.
        * **Enriched Batch Synchronization:** The **`🔄 Sincronizar Mídias dos FAQs`** button in the sidebar now uses BeautifulSoup to recursively scan all tags and metadata of the 27 tutorials containing media (172 unique images and 22 videos), ensuring resilient per-tutorial downloading.
        * **Generalization of Standalone Video and Image Subtabs:**
          - **FAQ Videos Tab (`🎥 Vídeos FAQ (Tutoriais)`):**
            * Replaced the slow legacy Selenium download flow with the ultra-fast [`ensure_sharepoint_video_cached()`](../../src/tabs/links_faqs.py) routine using corporate SharePoint cookies.
            * Automatic support for large videos (>75MB): the modal detects file size and renders a direct button with the Windows launcher `bancada://run?tool=vlc&target=...`, preserving memory and preventing browser crashes.
            * On each video card in the grid, when the video already exists locally, a **`▶️ VLC ↗`** button is shown with a direct `bancada://` link for instant playback in VLC Player on Windows, alongside the SharePoint Stream button.
            * Resilient mapping of local videos even when saved in different organized subfolders.
          - **FAQ Images Tab (`🖼️ Imagens FAQ (Galeria)`):**
            * Gallery folder structure now mapped directly from the official SharePoint **`Imagens FAQ`** library (`catalog_by_cat` from SQLite + folders in `uploads/faq/imagens/`), decoupling it from the FAQ articles/pages table (`df_faqs`).
            * Each folder card now points specifically to its corresponding subfolder inside the SharePoint library (`.../Shared Documents/Tutoriais-FAQs/Imagens FAQ/<pasta>`), fixing the erroneous redirect that previously led to article pages (`SitePages/*.aspx`).
            * Unification of the SQLite catalog (`faq_imagens`, 260 cataloged records across 21 real library folders) with local images, ensuring accurate counters and complete viewing in the photo carousel.
            * In the image modal carousel, support for on-demand cookie-authenticated download for images not yet downloaded locally, plus direct Base64 Data URI rendering eliminating CORS blocks and 401s.
        * **100% Dynamic Synchronization via SharePoint Online REST API ([`sync_sharepoint_catalog_via_api`](../../src/tabs/links_faqs.py)):**
          - Implemented extractor querying native SharePoint REST APIs directly with corporate session cookies:
            * `Site Pages` (`_api/web/lists/getbytitle('Site Pages')/items`): 40 articles and tutorials with Canvas HTML content retrieved and synced into `faqs`.
            * `Vídeos FAQ` (`_api/web/GetFolderByServerRelativeUrl(...)/Folders & /Files`): 69 videos organized in 23 folders synced into `faq_videos`.
            * `Imagens FAQ` (multi-level recursive): 260 images synced into `faq_imagens`.
          - **Asynchronous Background Worker ([`src/syncs/sync_sharepoint_catalog.py`](../../src/syncs/sync_sharepoint_catalog.py)):**
            * Non-blocking execution via subprocess and lock file (`sharepoint_catalog_sync.lock`).
            * Styled ASCII header in terminal and Docker (`╔════ WORKER - SINCRONIZAÇÃO DE CATÁLOGO SHAREPOINT ════╗`).
            * Dedicated log written to `debug_logs/faq/sync_sharepoint_catalog.log`.
            * Real-time dynamic accordion (`render_log_expander`) at the top of the FAQ page with 3s auto-refresh and toast notification on completion.
        * **Improvements and Bug Fixes in Active Directory and SCCM:**
          - **Resolution of SCCM Modal Loop ([`src/tabs/sccm.py`](../../src/tabs/sccm.py)):** Fixed continuous re-triggering of `modal_device_details` by adding state control in `st.session_state["last_selected_sccm_dev"]` and an explicit close button that clears selection, preventing the modal from reopening on every rerun.
          - **Asynchronous Active Directory Sync ([`src/syncs/sync_ad_catalog.py`](../../src/syncs/sync_ad_catalog.py)):** Created dedicated non-blocking worker for corporate LDAP queries with ASCII header in terminal/Docker, log in `debug_logs/ad/sync_ad.log`, real-time dynamic accordion (`render_log_expander`), and cron scheduler integration (`sync_ad_catalog`).
          - **Bidirectional AD ↔ SCCM Cross-Bridge:**
            * From AD Computer Sheet (`show_computer_details_dialog`): direct button *"🔍 Ver Inventário Completo de Hardware no SCCM"* with automatic URL search prefill.
            * From AD User Sheet (`show_user_details_dialog`): direct button *"💻 Buscar Dispositivos do Usuário no SCCM"* to audit workstations used by the employee.
            * From SCCM Technical Sheet (`modal_device_details`): quick buttons to open the machine account in AD and the logged-in user's profile in AD with 1 click.
        * **Hybrid Navigation in Main Menu ([`src/components/header.py`](../../src/components/header.py)):**
          - Each top (hamburger) menu item now has a two-column layout (`[5, 1]`):
            * **Left side:** Main internal navigation button that updates the page while keeping the same tab and session states.
            * **Right corner:** Button with `↗` icon (`st.link_button` with relative link `?tab=<slug>`), opening the page directly in a **new tab (`target="_blank"`)**.
          - Refined styling in [`assets/css/styles.css`](../../assets/css/styles.css) with balanced width and hover micro-interactions.
        * **Full Suite of 46 Automated Tests 100% Green (`python3 tests/run_all.py`).**

    10. **Completed Implementation: Bancada Vacations Module ([`src/tabs/ferias.py`](../../src/tabs/ferias.py)):**
       - **Data Source & SharePoint Spreadsheet Extraction:**
         * Integrated the official `Previsão de Férias-Manutencao.xlsx` spreadsheet hosted in the `Shared Documents/DIT-Manutenção` SharePoint library.
         * Robust parser in [`src/database/ferias_db.py`](../../src/database/ferias_db.py) supporting annual fiscal years (2024, 2025, 2026, 2027) and modalities: *Férias Regulamentares*, *Licenças & Compensações*, and *Recesso Forense*.
         * Extraction of continuous periods and date lists (`DD a DD`, `DD/MM a DD/MM`, `DD-DD/MM`, `3-7/ago`, `30 e 31`, etc.).
       - **SQLite Relational Persistence:**
         * Created dedicated `ferias_bancada` table in `chamados.db` with automatic day calculation, schedule type, and institutional color palette.
       - **Background Sync Worker ([`src/syncs/sync_ferias.py`](../../src/syncs/sync_ferias.py)):**
         * Non-blocking async execution with lock file (`ferias_sync.lock`), dedicated log in `debug_logs/ferias/sync_ferias.log`, and real-time auto-refresh accordion (`render_log_expander`).
         * Support for authenticated HTTP download via SharePoint cookies, reading local OneDrive synced copy, and Selenium contingency.
         * Integrated into the periodic task scheduler daemon ([`src/services/cron_scheduler.py`](../../src/services/cron_scheduler.py) and [`src/database/cron_db.py`](../../src/database/cron_db.py)).
       - **Streamlit Interface & Subtabs with URL State (`?tab=ferias&subtab=...`):**
         * **📊 Planilha & Escala:** Full table with filters by year, member, and modality, dynamic pagination (`paginate_items`), CSV export, and summary KPIs (periods, total days, members, and expandable alert with automatic detection of team absence overlaps).
         * **📅 Calendário de Férias:** Interactive FullCalendar rendered via [`render_master_calendar()`](../../src/components/calendar.py) with thematic colors per member and smart detail modal.
         * **Integrated Master Calendar:** Added Bancada Vacations layer in [`src/tabs/calendario_geral.py`](../../src/tabs/calendario_geral.py) with sidebar checkbox toggle.
       - **Hybrid Header Navigation ([`src/components/header.py`](../../src/components/header.py)):**
         * Route mapping `"🏖️ Férias da Bancada": "ferias"` with internal hamburger menu navigation and `↗` shortcut for opening in a new tab (`target="_blank"`).
       - **Test Suite 100% Green:**
         * Implemented unit tests in [`tests/unit/test_ferias.py`](../../tests/unit/test_ferias.py).
         * Full suite now at **50 automated tests passing with 100% success** (`python3 tests/run_all.py`).

    11. **Completed Implementation: Warranty Module Evolution (Appointments & Ticket Openings) ([`src/tabs/garantia.py`](../../src/tabs/garantia.py)):**
        - **Database & Relational Persistence ([`src/database/garantia_db.py`](../../src/database/garantia_db.py)):**
          * Created SQLite table `garantia_agendamentos` (`id`, `tecnico`, `data_prevista`, `hora_prevista`, `chamado_a_atender`, `data_atualizacao`).
          * Added `data_abertura` column to `garantia_chamados` with defensive migration via `PRAGMA table_info` and `ALTER TABLE`.
          * Updated `sync_garantia_from_excel()` parser with support for converting Excel serial date numbers (e.g., `45911` -> `2025-09-11`), BR and ISO strings for the `Abertura` column in the `Chamados` sheet and the new `Agendamento` sheet.
          * Implemented and exported `get_garantia_agendamentos_df()`.
        - **New Streamlit Subtab (`🕒 Agendamentos de Atendimento`):**
          * Added to `GARANTIA_SUBTAB_MAP` dictionary (slug: `agendamentos`).
          * Dynamic KPI cards: Total appointments, scheduled for today, upcoming appointments, and total assigned technicians.
          * Paginated table (`paginate_items` and `render_pagination_controls`), global text search by technician/ticket/time, filters by technician and scheduled date, and Excel export.
        - **Display of "Abertura" Field in `🛠️ Chamados de Garantia` Subtab:**
          * `Abertura` column formatted in Brazilian format (`DD/MM/AAAA`) using `st.column_config.DateColumn`.
        - **Calendar Integration (FullCalendar):**
          * **Warranty Calendar ([`src/tabs/garantia.py`](../../src/tabs/garantia.py)):**
            - Technical Appointment events integrated (purple `#a855f7` with time and ticket).
            - Warranty Ticket Opening events integrated (light blue `#0ea5e9` with asset tag/ticket).
            - Sidebar updated with event type selector: *Todos*, *Início de Garantia*, *Fim / Vencimento*, *Agendamento de Atendimento*, and *Abertura de Chamado*.
          * **Master Calendar ([`src/tabs/calendario_geral.py`](../../src/tabs/calendario_geral.py)):**
            - Appointments and Openings incorporated into the Warranties layer with thematic colors.
            - Smart modal ([`src/components/calendar.py`](../../src/components/calendar.py)) updated to conditionally display technician, scheduled time, ticket to attend, defect, and asset tag fields.
        - **Test Suite 100% Green (51 tests passing):**
          * Added unit test `test_garantia_tables_and_agendamentos_crud` in [`tests/unit/test_database.py`](../../tests/unit/test_database.py).
          * Unified validation via `python3 tests/run_all.py` running **51 tests 100% passing** with no failures.

    12. **Completed Implementation: Password Manager Module (Bancada Vault) ([`src/tabs/senhas.py`](../../src/tabs/senhas.py)):**
        - **Cryptography & Relational Persistence ([`src/database/senhas_db.py`](../../src/database/senhas_db.py)):**
          * SQLite table `senhas_cofre` (`id`, `titulo`, `categoria`, `url_sistema`, `usuario`, `senha_cifrada`, `observacoes`, `data_criacao`, `data_atualizacao`).
          * Encryption at rest AES-128-CBC + HMAC-SHA256 via Fernet ([`src/crypto_utils.py`](../../src/crypto_utils.py)).
          * Secure CRUD operations: `salvar_senha`, `listar_senhas` (with `••••••••` masking), `obter_senha_decifrada`, `obter_credencial_por_id`, `atualizar_senha`, `excluir_senha`, and `get_senhas_stats`.
        - **Unlock and Reveal Mechanism ("Browser-Style"):**
          * Operator credential authentication via Active Directory/LDAP ([`src/services/ad_ldap_service.py`](../../src/services/ad_ldap_service.py)) with safe fallback.
          * 5-minute session timeout (`st.session_state`) with immediate manual lock or automatic expiration.
          * Default password masking with quick reveal (`👁️`), hide (`🙈`), copy to clipboard (`📋`), and edit (`✏️`) buttons.
        - **Streamlit Interface & UX ([`src/tabs/senhas.py`](../../src/tabs/senhas.py)):**
          * Top KPI cards: Total credentials, active categories, systems with link/IP, and vault status.
          * Interactive table with instant search, category filter, and standardized pagination.
          * Native `@st.dialog` modals: Creation with built-in secure password generator, edit/delete, and authentication dialog.
        - **Routing & Navigation:**
          * Integrated into hamburger menu [`src/components/header.py`](../../src/components/header.py) (`"🔐 Cofre de Senhas": "senhas"`) with internal navigation and new-tab opening (`?tab=senhas`).
          * Route added to [`dashboard.py`](../../dashboard.py).
        - **Test Suite 100% Green (58 tests passing):**
          * Implemented [`tests/unit/test_senhas.py`](../../tests/unit/test_senhas.py) covering password generator, CRUD, masking, decryption, and authentication.
          * Automated test suite running **58 tests with 100% success**.

    13. **Completed Implementation: Automatic Scheduling of Active Directory and SCCM via Cron Daemon ([`src/services/cron_scheduler.py`](../../src/services/cron_scheduler.py)):**
        - **Tasks Integrated into Official Scheduler (`DEFAULT_TASKS` in [`src/database/cron_db.py`](../../src/database/cron_db.py)):**
          * `sync_ad_catalog` (`🌳 Catálogo do Active Directory (LDAP)`): default 6-hour interval (or fixed time), keeping OUs, users, computers, and corporate groups continuously updated in the local SQLite cache.
          * `sync_sccm` (`💻 Inventário do SCCM / MECM`): default 12-hour interval, importing the latest collected computer, collection, and user data or running WMI/CIM queries.
        - **Log Mapping and Real-Time Monitoring:**
          * Added lock file support and log redirection in [`src/tabs/configuracoes.py`](../../src/tabs/configuracoes.py) (`subtab=schedules`), enabling on-demand triggers (`🚀 Executar Agora`), schedule adjustment, and live execution log viewing.
        - **Unit Tests:**
          * Automated test `test_cron_tasks_ad_and_sccm_registered` added in [`tests/services/test_services.py`](../../tests/services/test_services.py), ensuring 100% schedule integrity.

    14. **Completed Implementation: Unified Asset Location Report for DMP ([`src/components/dmp_patrimonio_report.py`](../../src/components/dmp_patrimonio_report.py)):**
        - **Batch Multi-Source Cross-Referencing:**
          * Supports batch input (line-by-line pasted text from Teams/Excel or `.xlsx`/`.csv` file upload).
          * Cross-references asset numbers with Active Directory machines (`ad_cache_computers`), SCCM hardware inventory (`sccm_cache_devices`), corporate users (`ad_cache_users`), and disposal/donation history (`equipamentos_doados`).
          * Extracts and correlates: Asset Tag, Hostname, normalized commercial Model, Serial Number (BIOS/Asset Registry), Last User (Login and Full Name), Sector/Department, Physical Location/Assignment, Asset Audit Status, and Last Activity formatted in Brazilian format (`DD/MM/AAAA HH:MM:SS`).
        - **Exports and Integrations:**
          * Styled Excel spreadsheet (`.xlsx`) generation via `openpyxl` with institutional navy blue header (`#2F5597`), striped rows, auto-adjusted column widths, borders, and frozen top row.
          * Formatted HTML table with a button to copy directly into OTRS tickets or internal communications.
        - **Integrated Screen Access:**
    15. **Completed Implementation: Unified Authentication, Access Control (RBAC), and Browser Session Persistence ([`src/auth.py`](../../src/auth.py)):**
        - **Direct Active Directory (LDAP) Authentication:**
          * Integrated front-end login using corporate domain credentials (`sAmAccountName` and AD password) with no separate local passwords, validated directly via `authenticate_user_credentials` ([`src/services/ad_ldap_service.py`](../../src/services/ad_ldap_service.py)).
        - **Durable Session Persistence (Cookies & LocalStorage):**
          * Cryptographically HMAC-signed token with timestamp (`URLSafeTimedSerializer`) stored in a secure cookie valid for 30 days.
          * Automatic silent session reading and restoration in new tabs or page reloads (F5) via `st.context.cookies` and `restore_session_from_cookie()`.
          * "🚪 Sair / Logout" button in the system header that instantly clears the session and browser cookies.
        - **Role-Based Access Control (RBAC) & Individual Admin Accounts:**
          * Configurable dynamic mapping of Bancada analysts as Administrators via the `ADMIN_USERS_JSON` environment variable with full privileges and audit accounts (`admin_sys` and `admin_ad`).
          * Collaborators and outsourced staff receive the `viewer` (read-only) role, with automatic hiding of the **Password Vault** and restriction on confidential routes.
        - **Dashboard Protection & Navigation ([`dashboard.py`](../../dashboard.py) and [`src/components/header.py`](../../src/components/header.py)):**
          * Pre-render authentication interception with a modern institutional login screen.
          * Display of logged-in technician identity, RBAC role, and linked admin accounts in the menu popover.
        - **Test Suite 100% Green (64 tests passing):**
          * Implemented [`tests/unit/test_auth.py`](../../tests/unit/test_auth.py) covering creation, decoding, rejection of expired/tampered tokens, and `is_admin()` / `can_edit()` permission helpers.
          * Unified validation via `python3 tests/run_all.py` running **64 tests 100% passing**.

    16. **Completed Implementation: Work Location (Office) and GoJS People Org Chart ([`src/tabs/active_directory.py`](../../src/tabs/active_directory.py)):**
        - **Work Location / Building (`physicalDeliveryOfficeName` / `office`):**
          * Added *"Localização / Prédio"* column to the main Active Directory users table, enabling instant identification of corporate assignments (e.g., `Assep2`, `STI`, `PGJ`, `11ª Promotoria de Justiça de Dourados`).
          * Added dedicated Location/Building filter selector in the AD sidebar integrated with [`get_ad_offices()`](../../src/database/ad_db.py) with natural sorting and ordinal handling.
        - **Hierarchical Leadership & Teams Org Chart (Microsoft Teams Style):**
          * Created the **"👥 Organograma de Pessoas (Teams)"** subtab inside Active Directory using the **GoJS** graphics engine.
          * Automatic construction of the institutional hierarchy tree based on AD `manager` attributes, connecting Attorney General, Directors, Department Heads, Division/Sector Chiefs, and analysts/residents.
          * Instant search by employee, title, or building with cyclic navigation (X of N), amber highlight glow, auto-expansion of parent nodes, and screen centering.
          * Detailed user sheet upon clicking a card, mirroring the Teams profile experience.
        - **Test Suite 100% Green (75 tests passing):**
          * Unit test `test_ad_offices_and_orgchart_data` integrated into the unified `tests/run_all.py` suite.

---

## 📋 5. Next Steps and Planned Improvements

### 🎯 5.1 Definitive Migration from SQLite to PostgreSQL in Docker (MPMS Deploy Readiness) [COMPLETED ✅]
1. **Production Database Transition Completed:**
   - The project now runs by default with `DB_TYPE="postgres"` managed via `docker-compose.yml`.
   - Created and executed the unified migration script [`util/migracoes/migrar_sqlite_para_postgres.py`](../../util/migracoes/migrar_sqlite_para_postgres.py), transferring **75,779 records across 42 tables** with full integrity from SQLite to PostgreSQL.
   - Implemented `PostgreSQLCompatibleCursor` and `PooledPostgresConnection` in [`src/database/connection.py`](../../src/database/connection.py) with `ThreadedConnectionPool` (1 to 20 concurrent connections) and transparent translation of placeholders (`?` -> `%s`), auto-increments (`SERIAL`), `ON CONFLICT`, and schema introspection.
   - All modules (Tickets, Active Directory, SCCM, On-Call, Warranty, Donations, Password Vault, Printers, Notifications, Telephony, and Cron) were tested and validated with 100% success on PostgreSQL.

### 🎯 5.2 Pagination and Modal Stability in Streamlit (Logged Issue)
1. **Residual Row Selection Behavior When Switching Pages:**
   - **Problem Description:** When opening a details modal (e.g., ticket, AD user, or machine) via row selection in `st.dataframe`, closing the modal, and advancing/reversing pages in pagination controls, the `st.dataframe` component occasionally retains the previous selection index in Streamlit's internal state (`selection["selection"]["rows"]`), re-triggering the last item's modal.
   - **Partial Solution Applied:** Implemented a reset counter with dynamic keys based on page number (`key=f"grid_p{current_page}_v{reset_counter}"`) and an explicit close button clearing identifiers (`st.session_state["ad_selected_user_id"] = None`).
   - **Planned Improvement:** Unify the decoupling pattern for `on_select="rerun"` across all paginated tables via a reactive grid helper or transition to dedicated per-row action buttons or an isolated dialog to eliminate any unwanted reopening.

### 🎯 5.3 Location Accuracy Metrics
1. **Ticket Location Accuracy:**
   - Dashboard tracking the match rate of tickets routed by IP vs. textual NLP.
