🌐 **Idioma / Language:** [English](api_rest_integracao.md) | **Português (PT-BR)**

# 🔌 API REST de Integração (`src/api/`)

> **Módulos:** [`src/api/app.py`](../../src/api/app.py) | [`src/api/security.py`](../../src/api/security.py) | [`src/api/schemas.py`](../../src/api/schemas.py) | [`src/api/service.py`](../../src/api/service.py) | [`src/api/openapi.py`](../../src/api/openapi.py)  
> **Testes Unitários:** [`tests/unit/test_api.py`](../../tests/unit/test_api.py)

<!-- doc-ref: src/api/app.py::SecurityAndRateLimitMiddleware -->
<!-- doc-ref: src/api/app.py::health_endpoint -->
<!-- doc-ref: src/api/security.py::verify_api_key_headers -->
<!-- doc-ref: src/api/security.py::SlidingWindowRateLimiter -->
<!-- doc-ref: src/api/service.py::query_chamados -->
<!-- doc-ref: src/api/service.py::update_chamado -->
<!-- doc-ref: src/api/service.py::trigger_cron_task -->

A **API REST da Bancada STI** foi projetada para permitir comunicação aberta, padronizada e segura entre o ecossistema conteinerizado (WSL / RedHat) e clientes externos como o **AmbientesHub** (`C:\AmbientesVirtuais`).

---

## 🏗️ 1. Arquitetura e Isolamento

- **Container dedicado (`bancada_api_server`):** Executa em processo e container separados do `bancada_streamlit_app`, garantindo que falhas ou picos de carga no Streamlit não derrubem a API e vice-versa.
- **Stack:** FastAPI (ASGI) + Uvicorn + Pydantic v2 (OpenAPI 3.0.3 automático; `src/api/openapi.py` mantido como legado até limpeza final).
- **Hardening de Banco:** O PostgreSQL opera com `max_connections=100`, `statement_timeout=15000` (15s), `idle_in_transaction_session_timeout=30000` (30s) e `lock_timeout=5000` (5s).

---

## 🔐 2. Segurança e Variáveis de Ambiente

| Variável | Padrão | Descrição |
| :--- | :--- | :--- |
| `BANCADA_API_PORT` | `8510` | Porta interna/externa do servidor Uvicorn |
| `BANCADA_API_BIND` | `127.0.0.1` | Endereço de bind no host (restrito a localhost por padrão) |
| `BANCADA_API_KEY` | `""` | Chave obrigatória (>= 16 chars) para `/api/v1/*` (**Fail-Closed**) |
| `BANCADA_API_RATE_LIMIT` | `180` | Limite de requisições por minuto por IP |
| `BANCADA_API_DOCS_ENABLED` | `"true"` | Habilita `/openapi.json` e `/docs` (Swagger UI) |
| `BANCADA_API_CORS_ORIGINS` | `""` | Lista separada por vírgula de origens CORS permitidas |

- Todas as rotas `/api/v1/*` exigem `X-API-Key` ou `Authorization: Bearer <token>` validados com `hmac.compare_digest`.
- Se `BANCADA_API_KEY` estiver ausente ou tiver menos de 16 caracteres, a API recusa todas as chamadas protegidas com HTTP `503`.

---

## 📡 3. Principais Endpoints

- **Saúde e OpenAPI:** `GET /health`, `GET /openapi.json`, `GET /docs`, `GET /api/v1/info`
- **Chamados (Leitura + Edição):**
  - `GET /api/v1/chamados` (filtros: `search`, `base`, `status`, `tag`, `localidades`, `limit`, `offset`)
  - `GET /api/v1/chamados/localidades` e `GET /api/v1/chamados/filters`
  - `GET /api/v1/chamados/{chamado_id}`
  - `PATCH` / `PUT /api/v1/chamados/{chamado_id}` (atualiza campos e marca `tag_manual` / `dados_manuais`)
  - `GET` / `POST /api/v1/chamados/{chamado_id}/comentarios` e `POST /api/v1/chamados/comentarios/batch`
- **Cron Daemon:**
  - `GET /api/v1/cron`
  - `POST /api/v1/cron/{task_id}/trigger` (define `run_requested = 1`)
  - `PATCH /api/v1/cron/{task_id}` (ativa/desativa ou ajusta agendamento)
- **Infraestrutura e Catálogos:** `GET /api/v1/oxe`, `GET /api/v1/impressoras`, `GET /api/v1/ramais`, `GET /api/v1/unidades`, `GET /api/v1/sccm`.
- **Escalas, Conhecimento e Operações:** `GET /api/v1/plantoes`, `GET /api/v1/ferias`, `GET /api/v1/viagens`, `GET /api/v1/eventos`, `GET /api/v1/faqs`, `GET /api/v1/doacoes`, `GET /api/v1/garantia`, `GET /api/v1/notificacoes`.
- **Cofre Criptografado (Fail-Closed, sem cache):**
  - `GET /api/v1/senhas` (apenas metadados — nunca retorna `senha_cifrada` nem texto puro)
  - `POST /api/v1/senhas/{item_id}/reveal` (descriptografia Fernet sob demanda com `Cache-Control: no-store`)
- **Shell PWA Offline-First (`web/`):** `GET /` (`StaticFiles`), `GET /sw.js` (`Service-Worker-Allowed: /`, `Cache-Control: no-cache`), `GET /manifest.webmanifest`.
