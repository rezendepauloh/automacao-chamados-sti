🌐 **Idioma / Language:** [English](suite_de_testes_automatizados.md) | **Português (PT-BR)**

# Guia da Suíte de Testes Automatizados e Integridade

> **Runner Mestre:** [`tests/run_all.py`](../../tests/run_all.py)  
> **Helper Universal de Mocks:** [`tests/test_helpers.py`](../../tests/test_helpers.py)  
> **Barreira Docs as Code:** [`tests/integration/test_docs_as_code.py`](../../tests/integration/test_docs_as_code.py)

<!-- doc-ref: tests/run_all.py::run_suite -->
<!-- doc-ref: tests/run_all.py::main -->
<!-- doc-ref: tests/integration/test_docs_as_code.py::TestDocsAsCodeGovernance -->

---

## 🎯 1. Filosofia de Testes e Portabilidade

Para garantir estabilidade contínua e evitar regressões nas operações críticas da TI do MPMS:
- **Critério de Aceite Estrito:** 100% de sucesso (**0 falhas e 0 erros**).
- **Ambiente Canônico (Docker):** Em desenvolvimento/produção, a suíte completa roda dentro do contêiner `bancada_streamlit_app` com todas as dependências pesadas (`pandas`, `scikit-learn`, `spacy` + modelo `pt_core_news_sm`, `openpyxl`).
- **Portabilidade em CI / Sandbox (`tests/test_helpers.py`):** Quando executada fora do Docker ou sem `.env`, `tests/test_helpers.py` fornece mocks seguros para bibliotecas de interface/rede (`streamlit`, `requests`, `pandas`, `dotenv`, `keyring`, `ldap3`, `bs4`, `psycopg2`, etc.) e expõe flags de disponibilidade real (`HAS_REAL_PANDAS`, `HAS_REAL_SKLEARN`, `HAS_REAL_SPACY_PT_MODEL`, `HAS_REAL_OPENPYXL`), permitindo `skipTest` limpo quando dependências offline (como o modelo `pt_core_news_sm` do spaCy ou motores Excel/ML) não estiverem em cache.

---

## 🚀 2. Como Executar a Suíte Completa

### Dentro do Contêiner Docker (Ambiente Completo):
```bash
docker exec bancada_streamlit_app python tests/run_all.py
```

### Em CI / Sandbox / Host Local (via `uv` ou Modo Portátil):
```bash
# Ambiente completo e determinístico via uv (recomendado fora do Docker):
uv run --frozen python tests/run_all.py

# Modo portátil usando apenas a stdlib + mocks universais:
python3 tests/run_all.py
```

---

## 📂 3. Organização dos Módulos de Teste

A suíte está dividida em 5 categorias funcionais descobertas automaticamente por `tests/run_all.py`:

### 1. `tests/unit/` (Testes Unitários de Regras de Negócio, IA, Segurança e DAOs)
- `test_api.py`: Endpoints FastAPI `/health`, `/openapi.json`, `/docs`, `/api/v1/*` (incluindo escalas, FAQs, operações e metadados/reveal Fail-Closed do cofre), shell estático PWA (`/`, `/sw.js`, `/manifest.webmanifest`, assets JS/CSS), autenticação *fail-closed* (`X-API-Key`/Bearer), validação Pydantic v2 e rate limiting por IP.
- `test_auth.py`: Validação de tokens assinados, expiração, RBAC (`is_admin`, `can_edit`) e carregamento de `ADMIN_USERS_JSON`.
- `test_bootstrap.py`: Inicialização automática e idempotente do schema, seeds e índices via `src/database/bootstrap.py`.
- `test_central_telefonica_missing.py`: Detecção de ramais ausentes/lacunas na OXE, faixa personalizada, mesclagem ordenada e tabela **Ranges Oficiais por Unidade**.
- `test_citsmart_scraper.py`: Validação do filtro de grupo atual (`assignments_groupname`) e extração/mesclagem de comentários (`ticket_ocorrencia`) no JSON do CitSmart.
- `test_crypto.py`: Criptografia simétrica Fernet, decriptografia com fallback gracioso para chaves incompatíveis e mascaramento seguro (`mask_secret`).
- `test_data_paths.py`: Centralização de diretórios em `data/`, `uploads/`, `models/` e `ensure_project_directories()`.
- `test_database.py`: Operações CRUD em chamados, AD, entregas DMP (`entregas_dmp`), índices, sanitização de `NaN` e parsers de plantão.
- `test_donations_ram.py`: Leitura da coluna `Memória RAM` e sincronização de doações a partir de Excel (`skipTest` portátil se `pandas`/`openpyxl` reais estiverem ausentes).
- `test_faq_markdown.py`: Serviço `src/services/faq_markdown.py` (SharePoint URLs, deduplicação, resolução de mídias, callouts e exportação HTML standalone).
- `test_ferias.py`: Parser de períodos de férias, detecção de sobreposição de datas e regras de escala.
- `test_firewall_auth.py`: Detecção de portal cativo FortiGate (`fgtauth`), parsing dinâmico de campos ocultos (`magic`, `4Tredir`), múltiplas tentativas e fallback reativo integrado ao `OTRSClient.login()`.
- `test_ml_champion_pipeline.py`: Hiperparâmetros do modelo campeão (`LinearSVC` + `TfidfVectorizer`), spaCy em lote, enriquecimento de features (`compose_ticket_text`) e tarefa `retrain_ia_gridsearch` (`skipTest` portátil sem `sklearn`/`pt_core_news_sm`).
- `test_no_selenium_dependency.py`: Garante que os scrapers e syncs operam sem dependência obrigatória de Selenium.
- `test_orchestrator_and_utils.py`: Locks/duração do `orquestrador.py`, paginação (`pagination.py`), helpers de `dmp_patrimonio_report.py`, retry HTTP do `OTRSClient`, `central_db.py`, `fiscalizacao_db.py`, `preprocess_oxe.py` e `terminal.py`.
- `test_postgres_compatibility.py`: Compatibilidade cruzada de SQL, upserts `ON CONFLICT DO UPDATE` e notificações entre SQLite e PostgreSQL.
- `test_security_hardening.py`: Validações SecOps (*fail-closed*, anti-injeção Command/LDAP/Path Traversal, permissões `0600`, proteção Zip-Bomb/100 MB, rate limiting).
- `test_senhas.py`: CRUD do cofre corporativo de senhas cifradas e auditoria.
- `test_sharepoint_downloader.py`: Download híbrido autenticado via `requests`, cache de cookies e rejeição de telas de login HTML.
- `test_spreadsheet_config.py`: Cascata de prioridade `system_settings` ➔ `.env` ➔ default e proteção contra corrupção de URLs SharePoint.
- `test_tag_classifier.py`: Pré-limpeza de texto, preservação de termos de TI e utilitários do classificador.
- `test_ticket_enrichment.py`: Enriquecimento em cascata de `sAMAccountName`, IP, Hostname e formatação de datas brasileiras (`src/services/ticket_enrichment.py`).

### 2. `tests/services/` (Serviços de Background e Integrações)
- `test_services.py`: Ciclo de vida e isolamento de concorrência do `BancadaCronDaemon`, registro/despacho das tarefas `sync_ad_catalog` e `sync_sccm`, purga de temporários e cliente WhatsApp/Evolution API.

### 3. `tests/components/` (Componentes Streamlit, Caches e UI)
- `test_components.py`: Geração de relatórios HTML para OTRS e DMP, cálculo de rotas, formatação de portarias, banners de status, modal de chamados enriquecido e logging bufferless de botões.
- `test_cache_suites.py`: Validação de decoradores `@st.cache_data` e invalidação segura de cache nas abas.

### 4. `tests/scripts/` (Scripts do Sistema, PowerShell e Deploy)
- `test_scripts.py`: Existência dos scripts `.ps1`, conformidade obrigatória com **UTF-8 com BOM (`utf-8-sig`)**, protocolo `bancada://`, queries SCCM e segurança dos scripts de deploy (`00-iniciar.sh`, `migrar_para_producao.sh`).

### 5. `tests/integration/` (Integração, Ambiente e Barreira Docs as Code)
- `test_integration.py`: Geração de calendário `.ics` RFC 5545, chaves críticas do `.env.example` e hardening do `docker-compose.yml`.
- `test_docs_as_code.py`: **Barreira automática "Docs as Code"** — valida ausência de arquivos órfãos em `Docs/`, títulos `# H1`, integridade de links Markdown relativos, listagem de módulos/daemons/utilitários/testes, cobertura de variáveis no `.env.example`, flags CLI no `README.md` e símbolos em `<!-- doc-ref: caminho::simbolo -->` via AST (Python) e regex (outras linguagens).
- `test_uv_packaging.py`: Validação dos manifestos `uv` (`pyproject.toml`, `.python-version`, `uv.lock`), sincronia via `uv lock --check`, configuração TLS corporativa no `Dockerfile` (`/etc/uv/uv.toml`, `UV_INSECURE_HOST`, `/opt/venv`) e integração no `00-iniciar.sh`.
- `test_versioning.py`: Validação de versionamento SemVer (`VERSION`), sincronia de manifestos (`pyproject.toml`), labels OCI no `Dockerfile`/`docker-compose.yml` e exigência de atualização de `VERSION` para alterações funcionais no working tree.

---

## 🧪 4. Como Executar um Teste Específico

```bash
# Barreira Docs as Code:
docker exec bancada_streamlit_app python -m unittest tests/integration/test_docs_as_code.py

# Teste unitário específico:
docker exec bancada_streamlit_app python -m unittest tests/unit/test_ml_champion_pipeline.py
docker exec bancada_streamlit_app python -m unittest tests/unit/test_orchestrator_and_utils.py
```
