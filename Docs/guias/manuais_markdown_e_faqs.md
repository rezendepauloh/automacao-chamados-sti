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
- **Integração SharePoint & Fallback Local:** Extração automática do `ServerRelativeUrl` (`extract_sharepoint_folder_rel_path`) e da URL base do site (`extract_sharepoint_site_url`), com varredura local (`scan_local_markdown_faqs`) caso o portal corporativo esteja indisponível.
- **Deduplicação Inteligente (`deduplicate_markdown_faqs`):** Remove duplicidades entre arquivos com mesmo slug/título, preservando a revisão mais recente ou com maior conteúdo útil.
- **Resolução de Mídias & Callouts (`render_markdown_for_streamlit`):** Resolve referências relativas de imagens (`uploads/faq/imagens/`) e vídeos (`uploads/faq/videos/`), além de estilizar blocos de alerta estilo GitHub (`> [!TIP]`, `> [!IMPORTANT]`, `> [!WARNING]`, `> [!CAUTION]`, `> [!NOTE]`).
- **Exportação HTML Standalone (`export_markdown_to_standalone_html`):** Converte qualquer manual Markdown em um único arquivo `.html` autocontido com CSS embutido e imagens inline (Base64) pronto para envio por e-mail, anexação em chamados do OTRS ou distribuição offline.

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
