🌐 **Idioma / Language:** [English](manuais_markdown_e_faqs.md) | **Português (PT-BR)**

# Guia de Manuais em Markdown, Base de FAQs e Exportação HTML

> **Serviço Principal:** [`src/services/faq_markdown.py`](../../src/services/faq_markdown.py)  
> **Scraper / Coleta SharePoint:** [`src/scrapers/faq_scraper.py`](../../src/scrapers/faq_scraper.py) | [`src/syncs/sync_sharepoint_catalog.py`](../../src/syncs/sync_sharepoint_catalog.py)  
> **Interface Streamlit:** [`src/tabs/links_faqs.py`](../../src/tabs/links_faqs.py)  
> **Testes Unitários:** [`tests/unit/test_faq_markdown.py`](../../tests/unit/test_faq_markdown.py)

<!-- doc-ref: src/services/faq_markdown.py::deduplicate_markdown_faqs -->
<!-- doc-ref: src/services/faq_markdown.py::render_markdown_for_streamlit -->
<!-- doc-ref: src/services/faq_markdown.py::persist_markdown_faqs_to_db -->
<!-- doc-ref: src/services/faq_markdown.py::export_markdown_to_standalone_html -->
<!-- doc-ref: src/services/faq_markdown.py::scan_local_markdown_faqs -->

---

## 🎯 1. Visão Geral

O módulo de **Links & FAQs** consolida os procedimentos operacionais padrão (POPs) e manuais técnicos da Bancada STI em arquivos **Markdown (`.md`)** hospedados na biblioteca `Manuais Markdown` do SharePoint Online, com espelhamento local em `uploads/faq/manuais_markdown/` e persistência na tabela relacional `faqs`.

### Principais Capacidades
- **Integração SharePoint com Renovação Automática:** Extração automática do `ServerRelativeUrl` (`extract_sharepoint_folder_rel_path`) e da URL base do site (`extract_sharepoint_site_url`), detecção de sessão expirada (401/403 ou redirecionamento HTML para `login.microsoftonline.com`) com renovação automática de cookies via Playwright (`sharepoint_downloader.py`) e falha explícita no log caso a API REST não retorne os `.md`.
- **Deduplicação Inteligente (`deduplicate_markdown_faqs`):** Remove duplicidades entre arquivos com mesmo slug/título (priorizando pastas temáticas sobre `geral/`), preservando a revisão mais completa.
- **Resolução de Mídias & Callouts (`render_markdown_for_streamlit`):** Resolve referências relativas de imagens (`uploads/faq/imagens/`) e vídeos (`uploads/faq/videos/`) com pré-download paralelo (`prefetch_markdown_images_parallel`), além de estilizar blocos de alerta estilo GitHub (`> [!TIP]`, `> [!IMPORTANT]`, `> [!WARNING]`, `> [!CAUTION]`, `> [!NOTE]`).
- **Leitor Enriquecido & Exportação HTML Standalone (`export_markdown_to_standalone_html`):** Cabeçalho do modal com controle de fonte (`A-` / `100%` / `A+`), link direto para a página original do SharePoint (`extract_sharepoint_origin_url`) e exportação em `.html` autocontido com índice lateral (TOC + ScrollSpy), botão `↑ Topo`, lightbox para imagens, botão copiar em blocos de código e imagens inline (Base64).

---

## ⚙️ 2. Variáveis de Ambiente e Diretórios

| Variável (`.env` / `system_settings`) | Diretório de Cache Local | Finalidade |
| :--- | :--- | :--- |
| `MARKDOWN_FAQ_PATH` | `uploads/faq/manuais_markdown/` | URL da pasta `Manuais Markdown` no SharePoint ou caminho relativo ao OneDrive |
| `IMAGE_FAQ_PATH` | `uploads/faq/imagens/` | Pasta de imagens referenciadas nos manuais |
| `VIDEO_FAQ_PATH` | `uploads/faq/videos/` | Pasta de vídeos tutoriais referenciados nos manuais |

A resolução segue a cascata oficial de [`get_spreadsheet_setting`](../../src/config.py) (`system_settings` no banco ➔ `.env` ➔ padrão seguro).

---

## 🔄 3. Fluxo de Sincronização e Renderização

```mermaid
flowchart LR
    A["SharePoint Online<br/>(Manuais Markdown)"] --> B["faq_scraper.py /<br/>sync_sharepoint_catalog.py"]
    B --> C["mirror_markdown_faqs_to_disk()<br/>(uploads/faq/manuais_markdown)"]
    C --> D["deduplicate_markdown_faqs()"]
    D --> E["persist_markdown_faqs_to_db()<br/>(Tabela faqs)"]
    E --> F["src/tabs/links_faqs.py<br/>render_markdown_for_streamlit()"]
    F --> G["export_markdown_to_standalone_html()<br/>(Download .html autocontido)"]
```

---

## 🧪 4. Validação Automatizada

```bash
docker exec bancada_streamlit_app python -m unittest tests/unit/test_faq_markdown.py
```
