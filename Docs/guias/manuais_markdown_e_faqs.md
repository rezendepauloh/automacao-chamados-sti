🌐 **Language / Idioma:** **English** | [Português (PT-BR)](manuais_markdown_e_faqs.pt-BR.md)

# Markdown Manuals, FAQ Base, and HTML Export Guide

> **Main Service:** [`src/services/faq_markdown.py`](../../src/services/faq_markdown.py)  
> **Scraper / SharePoint Collection:** [`src/scrapers/faq_scraper.py`](../../src/scrapers/faq_scraper.py) | [`src/syncs/sync_sharepoint_catalog.py`](../../src/syncs/sync_sharepoint_catalog.py)  
> **Streamlit Interface:** [`src/tabs/links_faqs.py`](../../src/tabs/links_faqs.py)  
> **Unit Tests:** [`tests/unit/test_faq_markdown.py`](../../tests/unit/test_faq_markdown.py)

<!-- doc-ref: src/services/faq_markdown.py::deduplicate_markdown_faqs -->
<!-- doc-ref: src/services/faq_markdown.py::render_markdown_for_streamlit -->
<!-- doc-ref: src/services/faq_markdown.py::persist_markdown_faqs_to_db -->
<!-- doc-ref: src/services/faq_markdown.py::export_markdown_to_standalone_html -->
<!-- doc-ref: src/services/faq_markdown.py::scan_local_markdown_faqs -->

---

## 🎯 1. Overview

The **Links & FAQs** module consolidates the Standard Operating Procedures (SOPs) and technical manuals of Bancada STI as **Markdown (`.md`)** files hosted in the `Manuais Markdown` SharePoint Online library, with local mirroring in `uploads/faq/manuais_markdown/` and persistence in the relational `faqs` table.

### Key Capabilities
- **SharePoint Integration with Automatic Renewal:** Automatic extraction of `ServerRelativeUrl` (`extract_sharepoint_folder_rel_path`) and the site base URL (`extract_sharepoint_site_url`), detection of expired sessions (401/403 or HTML redirect to `login.microsoftonline.com`) with automatic cookie renewal via Playwright (`sharepoint_downloader.py`), and explicit error logging if the REST API fails to return `.md` files.
- **Smart Deduplication (`deduplicate_markdown_faqs`):** Removes duplicates among files sharing the same slug/title (prioritizing thematic folders over `geral/`), preserving the most complete revision.
- **Media Resolution & Callouts (`render_markdown_for_streamlit`):** Resolves relative references to images (`uploads/faq/imagens/`) and videos (`uploads/faq/videos/`) with parallel pre-downloading (`prefetch_markdown_images_parallel`), and styles GitHub-style alert blocks (`> [!TIP]`, `> [!IMPORTANT]`, `> [!WARNING]`, `> [!CAUTION]`, `> [!NOTE]`).
- **Enhanced Reader & Standalone HTML Export (`export_markdown_to_standalone_html`):** Modal header with font size controls (`A-` / `100%` / `A+`), direct link to the original SharePoint page (`extract_sharepoint_origin_url`), and self-contained `.html` export featuring a sidebar table of contents (TOC + ScrollSpy), `↑ Topo` (Back to Top) button, image lightbox, copy button on code blocks, and inline (Base64) images.

---

## ⚙️ 2. Environment Variables and Directories

| Variable (`.env` / `system_settings`) | Local Cache Directory | Purpose |
| :--- | :--- | :--- |
| `MARKDOWN_FAQ_PATH` | `uploads/faq/manuais_markdown/` | URL of the `Manuais Markdown` SharePoint folder or OneDrive relative path |
| `IMAGE_FAQ_PATH` | `uploads/faq/imagens/` | Folder for images referenced in manuals |
| `VIDEO_FAQ_PATH` | `uploads/faq/videos/` | Folder for tutorial videos referenced in manuals |

Resolution follows the official [`get_spreadsheet_setting`](../../src/config.py) cascade (`system_settings` in database ➔ `.env` ➔ safe default).

---

## 🔄 3. Synchronization and Rendering Flow

```mermaid
flowchart LR
    A["SharePoint Online<br/>(Manuais Markdown)"] --> B["faq_scraper.py /<br/>sync_sharepoint_catalog.py"]
    B --> C["mirror_markdown_faqs_to_disk()<br/>(uploads/faq/manuais_markdown)"]
    C --> D["deduplicate_markdown_faqs()"]
    D --> E["persist_markdown_faqs_to_db()<br/>(faqs Table)"]
    E --> F["src/tabs/links_faqs.py<br/>render_markdown_for_streamlit()"]
    F --> G["export_markdown_to_standalone_html()<br/>(Self-contained .html download)"]
```

---

## 🧪 4. Automated Validation

```bash
docker exec bancada_streamlit_app python -m unittest tests/unit/test_faq_markdown.py
```
