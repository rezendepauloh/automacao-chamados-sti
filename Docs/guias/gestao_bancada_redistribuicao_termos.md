🌐 **Language / Idioma:** **English** | [Português (PT-BR)](gestao_bancada_redistribuicao_termos.pt-BR.md)

# Workbench Management, Redistribution, and Handover Terms Guide

> **Module:** [`src/tabs/redistribuicao.py`](../../src/tabs/redistribuicao.py)  
> **DMP / Asset Report:** [`src/components/dmp_patrimonio_report.py`](../../src/components/dmp_patrimonio_report.py)  
> **DAO:** [`src/database/donations_db.py`](../../src/database/donations_db.py)

<!-- doc-ref: src/components/dmp_patrimonio_report.py::parse_patrimonios_input -->
<!-- doc-ref: src/components/dmp_patrimonio_report.py::format_brazilian_datetime -->
<!-- doc-ref: src/components/dmp_patrimonio_report.py::query_dmp_patrimonio_report -->
<!-- doc-ref: src/components/dmp_patrimonio_report.py::build_dmp_report_html -->

---

## 🎯 1. Module Overview

The **Redistribuição & Bancada** (Redistribution & Workbench) module manages the physical lifecycle of MPMS desktop computers, laptops, and peripherals after replacement or decommissioning:

1. **Workbench Equipment:** Machines received from regional districts or headquarters for testing, formatting, or parts replacement.
2. **Donation Preparation:** Inspected and sanitized machines allocated to charitable institutions, schools, or partner municipalities.
3. **Asset Write-Off Preparation:** Obsolete or unrecoverable equipment scheduled for ecological disposal or auction.
4. **DMP Handovers & Consolidated Asset Report:** Structured logging in the `entregas_dmp` table and multi-source cross-referencing (`query_dmp_patrimonio_report` / `build_dmp_report_html` in `src/components/dmp_patrimonio_report.py`) combining SCCM, Active Directory, and the donations spreadsheet.
5. **Logistical Route Calculation:** Itinerary optimization for transport and delivery to interior judicial districts.

---

## 📋 2. Preparation Modal & HTML Generation for DMP (OTRS)

Upon finishing the preparation of a batch of machines, the analyst clicks **"📝 Gerar Texto do Chamado"** (Generate Ticket Text). The system provides advanced filters (preparation date, movement type, equipment, unit) and automatically generates a standardized subject line and a styled HTML block ready to paste into the ticket:

### Report Fields and Columns:
- **`#`**: Sequential ordinal numbering.
- **`Patrimônio`**: Asset tag number of the registered equipment.
- **`Modelo`**: Equipment model (e.g., HP EliteDesk 800 G5, Dell OptiPlex 7050).
- **`Serial Number PC`**: Chassis/computer serial number.
- **`Equipamento`**: Equipment type (Desktop, Laptop, etc.).
- **`Memória RAM`**: Dynamically displayed when filled in the official spreadsheet (e.g., `16 GB (2x 8GB)`, `8 GB (1x 8GB)`), addressing inquiries from senior administration and DMP regarding the quantity and capacity of delivered modules.
- **`SSD / HD`**: Installed storage capacity and type (e.g., `256 GB SSD`, `500 GB HD`).
- **`Motivo/Obs`**: Technical notes or reason for asset write-off.

### Universal Institutional Safeguard (Donation, Write-Off, Redistribution, and Warranty):
For all batches involving computers/laptops, the report automatically inserts individual notes per movement type and the **Nota de Conferência e Entrega (DMP)** (Verification and Handover Note) in the footer:
> *"📌 **Nota de Conferência e Entrega:** Registramos que todas as máquinas destinadas a [movimentações] relacionadas neste chamado saíram da bancada técnica e foram entregues completas ao setor responsável, devidamente montadas com seus respectivos discos de armazenamento (HD/SSD) e memórias RAM."*

### How to Use:
1. In the **Redistribuição** (Redistribution) tab, open the **Gerador de Texto (Preparo)** (Text Generator - Preparation) panel in the sidebar.
2. Select the **Data de Preparo** (Preparation Date) and any advanced batch filters.
3. Click **"📝 Gerar Texto do Chamado"**.
4. The modal displays the ticket subject, rendered text, and HTML source code.
5. In the corresponding **OTRS** ticket:
   - Open the reply or internal note box.
   - Click the HTML source view icon in the OTRS editor (`<>` or HTML button).
   - Paste the copied code and save.

---

## 🚚 3. Delivery Route Optimization

The system calculates distances between headquarters (Campo Grande) and registered interior judicial districts:
- Uses a shortest-path algorithm to group regional hubs (e.g., Polo Dourados, Polo Três Lagoas, Polo Corumbá).
- Minimizes travel costs for the technical team during trips to deliver new IT equipment.

---

## 📊 4. Incremental Synchronization of the Donations and Write-Offs Spreadsheet

The donations spreadsheet can be synchronized via an official SharePoint link or a local/OneDrive file:
- **Priority 1:** SharePoint link or path configured under **Configurações > 📂 SharePoint & Planilhas** (`DONATIONS_EXCEL_RELATIVE_PATH`).
- **Priority 2 (Fallback):** `DONATIONS_EXCEL_RELATIVE_PATH` variable in the `.env` file.
- **Download & Incremental Sync:** When a SharePoint URL (`https://...`) is provided, the worker (`src/syncs/sync_donations.py`) downloads it to `uploads/doacoes_redistribuicao.xlsx` and performs an incremental database synchronization (`donations_db.py`), preserving existing records and avoiding destructive overwrites.
