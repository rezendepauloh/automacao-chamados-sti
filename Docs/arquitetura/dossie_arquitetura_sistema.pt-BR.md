🌐 **Idioma / Language:** [English](dossie_arquitetura_sistema.md) | **Português (PT-BR)**

# Sistema Bancada STI — Dossiê de Contexto Global da Arquitetura

> **Data de Atualização:** Dezembro de 2026  
> **Objetivo:** Ponto de restauração, alinhamento técnico e entendimento global do ecossistema do Sistema Bancada STI (MPMS). Concentra a arquitetura da esteira ETR, containerização, API REST, banco de dados híbrido, motor de Machine Learning, segurança e automações remotas.
>
> 📌 *O mapa de navegação e índice mestre de documentação encontra-se em [Docs/README.md](../README.pt-BR.md).*

<!-- doc-ref: init.py::setup_environment -->
<!-- doc-ref: orquestrador.py::main -->
<!-- doc-ref: src/config.py::ensure_project_directories -->
<!-- doc-ref: src/config.py::get_spreadsheet_setting -->
<!-- doc-ref: src/config.py::resolve_spreadsheet_path -->

---

## 1. Visão Geral do Sistema

O **Sistema Bancada STI** é uma plataforma integrada de engenharia de software desenvolvida para o setor de Tecnologia da Informação do **Ministério Público do Estado de Mato Grosso do Sul (MPMS)**.

- **Missão:** Centralizar, automatizar e acelerar o ciclo operacional do suporte de TI, eliminando retrabalho manual na triagem de chamados, controle físico de equipamentos em manutenção/doação, escalas corporativas e diagnósticos remotos de estações de trabalho.
- **Princípios Arquiteturais:**
  1. **Velocidade e Eficiência:** Processamento em lote (batch), conexões HTTP diretas sem sobrecarga de navegadores desnecessários e paralelismo em CPU.
  2. **Resiliência e Tolerância a Falhas:** Fallbacks transparentes de banco de dados (PostgreSQL com contingência SQLite) e criptografia com suporte a troca de ambiente.
  3. **Isolamento e Reprodutibilidade:** Execução 100% conteinerizada via Docker Compose em 4 serviços isolados com gestão determinística de dependências via **`uv`** (`pyproject.toml` + `uv.lock`, sem exigência de `venv` manual na máquina host).

---

## 2. Topologia de Infraestrutura & Contêineres

O ecossistema opera através do **Docker Compose** orquestrando quatro serviços dedicados em rede interna isolada:

```mermaid
flowchart LR
    subgraph Host ["Máquina Host (WSL2 / Linux / Windows)"]
        Browser["Navegador / Usuário"]
        Clients["Clientes Externos (AmbientesHub)"]
        Script["00-iniciar.sh / 00-iniciar.cmd"]
    end

    subgraph DockerNet ["Rede Docker Interna (bridge)"]
        subgraph AppContainer ["Contêiner: bancada_streamlit_app"]
            Streamlit["Streamlit UI (Porta 8501)"]
            Orquestrador["Orquestrador ETR"]
            CronDaemon["BancadaCronDaemon (Thread Worker)"]
            TagIA["Classificador LinearSVC"]
        end

        subgraph ApiContainer ["Contêiner: bancada_api_server"]
            RestApi["API REST FastAPI/Uvicorn (Porta 8510)"]
        end

        subgraph DBContainer ["Contêiner: bancada_postgres_db"]
            Postgres["PostgreSQL 15 (Porta 5432)"]
            PGData[("Volume: postgres_data")]
        end

        subgraph EvoContainer ["Contêiner: bancada_evolution_api"]
            Evolution["Evolution API WhatsApp (Porta 8080)"]
        end
    end

    Browser -->|HTTP :8501| Streamlit
    Clients -->|HTTP :8510 / X-API-Key| RestApi
    Script -->|docker compose up| AppContainer
    AppContainer -->|TCP :5432 / psycopg2 pool| Postgres
    ApiContainer -->|TCP :5432 / psycopg2 pool| Postgres
    AppContainer -->|HTTP :8080| Evolution
    Evolution -->|TCP :5432| Postgres
    Postgres --- PGData
```

### Portas e Serviços:

| Serviço | Contêiner Docker | Porta Host | Porta Interna | Descrição |
| :--- | :--- | :--- | :--- | :--- |
| **Bancada App (`web`)** | `bancada_streamlit_app` | `8501` | `8501` | Dashboard interativo Streamlit, pipeline ETR e Cron Daemon |
| **API REST (`api`)** | `bancada_api_server` | `127.0.0.1:8510` | `8510` | API ASGI isolada (FastAPI + Uvicorn + Pydantic v2) com OpenAPI `/docs` e shell PWA (`web/`) |
| **PostgreSQL (`db`)** | `bancada_postgres_db` | `127.0.0.1:5432` | `5432` | Banco relacional corporativo oficial com dados de chamados, inventário e escalas |
| **Evolution API (`evolution-api`)** | `bancada_evolution_api` | `127.0.0.1:8080` | `8080` | Gateway WhatsApp para alertas D-1 de plantões, viagens e portarias |

---

## 3. Principais Subsistemas e Fluxos de Dados

### 3.1 Esteira de Chamados de TI (ETR / Orquestrador)
O script [`orquestrador.py`](../../orquestrador.py) executa o pipeline de Extração, Transformação e Carga:
1. **Coleta OTRS Rápida (`src/scrapers/otrs_scraper_fast.py`):** Autenticação por sessão HTTP nativa via `requests.Session` com retry automático, parsing do HTML das filas com `BeautifulSoup` e extração paralela dos artigos/notas live com `ThreadPoolExecutor`.
2. **Coleta CitSmart (`src/scrapers/citsmart_scraper.py`):** Navegação headless automatizada via Playwright/Chromium para extração de tickets e comentários da plataforma corporativa.
3. **Pré-processamento (`src/preprocess_chamados.py` e `src/tag_classifier.py`):** Tratamento de texto, remoção de caracteres de controle, enriquecimento de metadados e lematização em lote via spaCy (`clean_texts_batch`).
4. **Classificação Inteligente:** Atribuição instantânea da TAG técnica via modelo campeão `LinearSVC` treinado e inferido em milissegundos.
5. **Persistência Relacional e Enriquecimento:** Inserção e atualização cirúrgica no PostgreSQL via `src/database/tickets_db.py`, complementada em tempo real na UI por `src/services/ticket_enrichment.py` (sAMAccountName, IP, Hostname e datas BR).

### 3.2 Gestão de Bancada & Patrimônio (`src/tabs/redistribuicao.py`)
- Controle de equipamentos em preparação, diagnóstico ou triagem técnica, incluindo entregas DMP (`entregas_dmp`) e relatório consolidado de patrimônios (`src/components/dmp_patrimonio_report.py`).
- Gestão de baixas patrimoniais e termos formais de doação para prefeituras e órgãos públicos.
- Cálculo de rotas e agrupamento logístico para entrega de equipamentos nas comarcas do interior.
- Geração de HTML estruturado para registro e colagem direta nos chamados do OTRS.

### 3.3 Motor de Agendamento em Segundo Plano (BancadaCronDaemon)
- Gerenciado por `src/services/cron_scheduler.py` com 18 agendamentos padrão configuráveis persistidos na tabela `cron_schedules`.
- Executa tarefas em background como atualização de inventário SCCM/AD, sincronização de ramais/OXE/PaperCut/plantões, publicação `.ics`, alertas WhatsApp e retreinamento profundo mensal da IA via `GridSearchCV`.

### 3.4 Cofre de Segurança & Criptografia (`src/crypto_utils.py`)
- Criptografia simétrica com `cryptography.fernet.Fernet`.
- Chave mestra persistida em `.secret.key` com permissão restrita `600`.
- Fallback seguro para o keyring do sistema operacional ou variáveis de ambiente em caso de troca de máquina ou chave não decifrável.

### 3.5 Componentes de UI (`src/components/`) & Abas (`src/tabs/`)
- **Componentes reutilizáveis:** `calendar.py`, `dmp_patrimonio_report.py`, `header.py`, `metric_cards.py`, `pagination.py`, `status_banner.py`, `subtabs.py`.
- **Abas modulares (20 módulos):** `active_directory.py`, `calendario_geral.py`, `central_telefonica.py`, `chamados.py`, `configuracoes.py`, `ferias.py`, `fiscalizacao.py`, `garantia.py`, `impressoras.py`, `links_faqs.py`, `mapas.py`, `notificacoes.py`, `plantoes.py`, `portarias.py`, `redistribuicao.py`, `sccm.py`, `scripts_automacao.py`, `senhas.py`, `unidades.py`, `viagens.py`.

---

## 4. Stack Tecnológica Consolidada

- **Linguagem:** Python 3.11+
- **Interface Web:** Streamlit com componentes HTML customizados (`st.components.v1.html`) e logs sem buffer (`PYTHONUNBUFFERED=1`), mais protótipo coexistente PWA Offline-First em Vanilla JS (`web/`)
- **API REST:** FastAPI + Uvicorn + Pydantic v2 (`src/api/`)
- **Processamento de Linguagem Natural (NLP):** spaCy (`pt_core_news_sm`) otimizado em lote sem pipes de parser/ner
- **Machine Learning:** Scikit-Learn (`LinearSVC`, `TfidfVectorizer`, `GridSearchCV`, `joblib`)
- **Banco de Dados:** PostgreSQL 15 (com pool `psycopg2` em `connection.py`) e SQLite 3 (contingência local)
- **Automação Web:** Requests + BeautifulSoup (OTRS Fast / SharePoint), Playwright / Chromium Headless (CitSmart / OXE / PaperCut / SIMP / FAQs)
- **Engenharia de Dados:** Pandas, OpenPyXL, XlsxWriter, pdfplumber, PyMuPDF (`fitz`)
- **Automação Remota:** PowerShell 5.1 / 7 (scripts com UTF-8 BOM) e protocolo URI customizado (`bancada://`)
- **Infraestrutura:** Docker, Docker Compose, Linux (WSL2 / Debian Slim)

