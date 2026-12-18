🌐 **Idioma / Language:** [English](esteira_chamados_e_scrapers.md) | **Português (PT-BR)**

# Guia da Esteira de Chamados e Motores de Scraping

> **Pipeline:** [`orquestrador.py`](../../orquestrador.py) | [`src/preprocess_chamados.py`](../../src/preprocess_chamados.py)  
> **Scraper OTRS Veloz:** [`src/scrapers/otrs_scraper_fast.py`](../../src/scrapers/otrs_scraper_fast.py)  
> **Scraper CitSmart:** [`src/scrapers/citsmart_scraper.py`](../../src/scrapers/citsmart_scraper.py)  
> **Downloader SharePoint:** [`src/scrapers/sharepoint_downloader.py`](../../src/scrapers/sharepoint_downloader.py)

<!-- doc-ref: orquestrador.py::acquire_lock -->
<!-- doc-ref: orquestrador.py::release_lock -->
<!-- doc-ref: orquestrador.py::format_duration -->
<!-- doc-ref: src/scrapers/otrs_scraper_fast.py::OTRSClient -->
<!-- doc-ref: src/scrapers/otrs_scraper_fast.py::scrape_otrs_fast -->
<!-- doc-ref: src/scrapers/citsmart_scraper.py::scrape_citsmart -->
<!-- doc-ref: src/scrapers/sharepoint_downloader.py::download_sharepoint_file -->

---

## 🎯 1. Funcionamento do Orquestrador Mestre (`orquestrador.py`)

O orquestrador é o script central de coleta e sincronização contínua dos chamados de suporte técnico do MPMS, protegido por trava de PID (`acquire_lock` / `release_lock`) contra colisões de execução simultânea.

```mermaid
flowchart TD
    A["Início do Orquestrador"] --> B["1. Coleta OTRS (otrs_scraper_fast.py)"]
    B --> C["2. Coleta CitSmart (citsmart_scraper.py)"]
    C --> D["3. Consolidação & Limpeza (src/preprocess_chamados.py)"]
    D --> E["4. Classificação por IA Campeã (src/tag_classifier.py)"]
    E --> F["5. Sincronização Relacional (PostgreSQL) & Resumo"]
    F --> G["Fim do Ciclo (~1 min + contador de novos chamados)"]
```

### Como Executar o Orquestrador:
```bash
docker exec bancada_streamlit_app python orquestrador.py
```

---

## ⚡ 2. Scraper OTRS Rápido vs Legado (Benchmark)

Historicamente, o scraper do OTRS utilizava automação pesada (`src/scrapers/otrs_scraper.py`), sujeita a travamentos de renderização, alto consumo de memória e lentidão (mais de 4 minutos por ciclo).

A implementação atual [`src/scrapers/otrs_scraper_fast.py`](../../src/scrapers/otrs_scraper_fast.py):
- Conecta-se via sessão HTTP nativa (`requests.Session`) com **política de retry automático de conexão** (`urllib3.util.retry.Retry` / `HTTPAdapter`), enviando credenciais autenticadas diretamente ao endpoint `/otrs/index.pl`.
- Faz o parsing das tabelas de chamados com `BeautifulSoup`.
- Abre os chamados não fechados em paralelo via `ThreadPoolExecutor` para capturar os artigos/comentários e notas mais recentes.
- Grava logs persistentes consultáveis em tempo real pelo expander de logs na interface Streamlit (`src/components/status_banner.py`).

### Benchmark Comparativo (`util/comparar_scrapers.py`):
```text
======================================================================
MÉTRICA                    OTRS RÁPIDO (HTTP)    OTRS LEGADO
======================================================================
Tempo Total (5 chamados)   8.95 segundos         40.29 segundos
Aceleração Relativa        4.5x mais rápido no teste (24x em volume)
Consumo de Recursos        Zero instâncias Chrome / 15MB RAM
Falhas de Sessão / Timeout 0% falhas             Frequentes no Chrome
======================================================================
```

---

## 🤖 3. Scraper CitSmart via Playwright

A plataforma CitSmart possui renderização dinâmica pesada baseada em Single Page Application (SPA).
- O módulo [`src/scrapers/citsmart_scraper.py`](../../src/scrapers/citsmart_scraper.py) utiliza Playwright com navegador Chromium headless otimizado para extração das tabelas de chamados e **raspagem dos comentários/históricos de atendimento** (`clean_html_comment`).
- Os dados brutos são salvos em `data/01 - Dados Brutos` antes de passarem pela higienização (`src/preprocess_chamados.py`).

---

## 📦 4. Ecossistema Completo de Scrapers (`src/scrapers/`)

| Módulo | Tecnologia | Finalidade |
| :--- | :--- | :--- |
| `otrs_scraper_fast.py` | `requests` + `BeautifulSoup` | Coleta HTTP ultrarrápida de chamados e notas OTRS com retry automático |
| `otrs_scraper.py` | Legado (referência) | Implementação histórica preservada para referência/benchmark |
| `citsmart_scraper.py` | Playwright Chromium | Extração da fila e comentários do CitSmart |
| `sharepoint_downloader.py` | HTTP Cache + Playwright | Download híbrido autenticado de planilhas corporativas (benchmark em `util/comparar_sharepoint_downloaders.py`) |
| `oxe_scraper.py` | Playwright + REST API | Extração de ramais e dispositivos da Central Alcatel-Lucent OXE |
| `papercut_scraper.py` | Playwright Chromium | Exportação CSV de filas e MFDs do PaperCut MF |
| `plantoes_scraper.py` | Playwright + `requests` | Raspagem das escalas de sobreaviso SIMP e plantão matutino |
| `ramais_scraper.py` | `requests` + `pdfplumber` | Extração tabular dos PDFs oficiais de ramais da Intranet |
| `unidades_scraper.py` | `requests` + `BeautifulSoup` | Coleta de endereços e comarcas do portal institucional do MPMS |
| `faq_scraper.py` | Playwright / SharePoint | Sincronização da base de manuais e FAQs corporativos |

