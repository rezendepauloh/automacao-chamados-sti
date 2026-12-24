🌐 **Language / Idioma:** **English** | [Português (PT-BR)](api_rest_integracao.pt-BR.md)

# 🔌 Integration REST API (`src/api/`)

> **Modules:** [`src/api/app.py`](../../src/api/app.py) | [`src/api/security.py`](../../src/api/security.py) | [`src/api/schemas.py`](../../src/api/schemas.py) | [`src/api/service.py`](../../src/api/service.py) | [`src/api/openapi.py`](../../src/api/openapi.py)  
> **Unit Tests:** [`tests/unit/test_api.py`](../../tests/unit/test_api.py)

<!-- doc-ref: src/api/app.py::SecurityAndRateLimitMiddleware -->
<!-- doc-ref: src/api/app.py::health_endpoint -->
<!-- doc-ref: src/api/security.py::verify_api_key_headers -->
<!-- doc-ref: src/api/security.py::SlidingWindowRateLimiter -->
<!-- doc-ref: src/api/service.py::query_chamados -->
<!-- doc-ref: src/api/service.py::update_chamado -->
<!-- doc-ref: src/api/service.py::trigger_cron_task -->

The **Bancada STI REST API** was designed to enable open, standardized, and secure communication between the containerized ecosystem (WSL / RedHat) and external clients such as **AmbientesHub** (`C:\AmbientesVirtuais`).

---

## 🏗️ 1. Architecture and Isolation

- **Dedicated container (`bancada_api_server`):** Runs in a separate process and container from `bancada_streamlit_app`, ensuring that failures or load spikes in Streamlit do not bring down the API and vice versa.
- **Stack:** FastAPI (ASGI) + Uvicorn + Pydantic v2 (automatic OpenAPI 3.0.3; `src/api/openapi.py` kept as legacy until final cleanup).
- **Database Hardening:** PostgreSQL operates with `max_connections=100`, `statement_timeout=15000` (15s), `idle_in_transaction_session_timeout=30000` (30s), and `lock_timeout=5000` (5s).

---

## 🔐 2. Security and Environment Variables

| Variable | Default | Description |
| :--- | :--- | :--- |
| `BANCADA_API_PORT` | `8510` | Internal/external port of the Uvicorn server |
| `BANCADA_API_BIND` | `127.0.0.1` | Host bind address (restricted to localhost by default) |
| `BANCADA_API_KEY` | `""` | Required key (>= 16 chars) for `/api/v1/*` (**Fail-Closed**) |
| `BANCADA_API_RATE_LIMIT` | `180` | Request limit per minute per IP |
| `BANCADA_API_DOCS_ENABLED` | `"true"` | Enables `/openapi.json` and `/docs` (Swagger UI) |
| `BANCADA_API_CORS_ORIGINS` | `""` | Comma-separated list of allowed CORS origins |

- All `/api/v1/*` routes require `X-API-Key` or `Authorization: Bearer <token>` validated with `hmac.compare_digest`.
- If `BANCADA_API_KEY` is missing or shorter than 16 characters, the API rejects all protected calls with HTTP `503`.

---

## 📡 3. Main Endpoints

- **Health and OpenAPI:** `GET /health`, `GET /openapi.json`, `GET /docs`, `GET /api/v1/info`
- **Tickets (Read + Edit):**
  - `GET /api/v1/chamados` (filters: `search`, `base`, `status`, `tag`, `localidades`, `limit`, `offset`)
  - `GET /api/v1/chamados/localidades` and `GET /api/v1/chamados/filters`
  - `GET /api/v1/chamados/{chamado_id}`
  - `PATCH` / `PUT /api/v1/chamados/{chamado_id}` (updates fields and marks `tag_manual` / `dados_manuais`)
  - `GET` / `POST /api/v1/chamados/{chamado_id}/comentarios` and `POST /api/v1/chamados/comentarios/batch`
- **Cron Daemon:**
  - `GET /api/v1/cron`
  - `POST /api/v1/cron/{task_id}/trigger` (sets `run_requested = 1`)
  - `PATCH /api/v1/cron/{task_id}` (enables/disables or adjusts schedule)
- **Infrastructure and Catalogs:** `GET /api/v1/oxe`, `GET /api/v1/impressoras`, `GET /api/v1/ramais`, `GET /api/v1/unidades`, `GET /api/v1/sccm`.
- **Schedules, Knowledge Base, and Operations:** `GET /api/v1/plantoes`, `GET /api/v1/ferias`, `GET /api/v1/viagens`, `GET /api/v1/eventos`, `GET /api/v1/faqs`, `GET /api/v1/doacoes`, `GET /api/v1/garantia`, `GET /api/v1/notificacoes`.
- **Encrypted Vault (Fail-Closed, never cached):**
  - `GET /api/v1/senhas` (metadata only — never returns `senha_cifrada` or plaintext)
  - `POST /api/v1/senhas/{item_id}/reveal` (on-demand Fernet decrypt with `Cache-Control: no-store`)
- **Offline-First PWA Shell (`web/`):** `GET /` (`StaticFiles`), `GET /sw.js` (`Service-Worker-Allowed: /`, `Cache-Control: no-cache`), `GET /manifest.webmanifest`.
