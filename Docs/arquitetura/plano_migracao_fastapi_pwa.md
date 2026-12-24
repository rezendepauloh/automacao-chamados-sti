🌐 **Language / Idioma:** **English** | [Português (PT-BR)](plano_migracao_fastapi_pwa.pt-BR.md)

# 🚀 Feasibility Analysis & Migration Plan — FastAPI + Vanilla JS Offline PWA

> **Status:** Phases 0–4 Implemented on branch `feat/fastapi-pwa-migration` (Streamlit preserved; Phase 5 pending)  
> **Reference Architectures:** [`verifica-nomes-diarios-oficiais`](https://github.com/rezendepauloh/verifica-nomes-diarios-oficiais) and [`paulo-investimentos-pessoais`](https://github.com/rezendepauloh/paulo-investimentos-pessoais)  
> **Scope:** Migrate the REST API layer (`src/api/`) from Starlette to **FastAPI + Uvicorn** and gradually replace the **Streamlit** UI (`dashboard.py` + `src/tabs/` — 20 modules, ~864 KB) with a **Vanilla JS Offline-First PWA** (`web/`) backed by **Service Worker + IndexedDB**.

---

## 1. Executive Summary & Feasibility Verdict

**Verdict: Highly feasible and strongly recommended** — provided it is executed incrementally using the **Strangler Fig** pattern (coexisting with Streamlit during migration) rather than a big-bang rewrite.

Because **Bancada STI** already separates:
- the data access layer (`src/database/`, 22 DAO modules),
- the business services and background workers (`src/services/`, `src/syncs/`),
- the ML pipeline (`src/tag_classifier.py`), and
- an isolated ASGI API server (`src/api/` running on Uvicorn at port `8510`),

the migration effort is concentrated in two well-bounded areas:
1. **Backend API (`src/api/`):** Upgrading from raw Starlette routing + manual OpenAPI (`openapi.py`) to **FastAPI** (automatic Pydantic v2 request/response validation, dependency injection, automatic OpenAPI 3.1/Swagger generation).
2. **Frontend (`web/`):** Rebuilding the 20 Streamlit tabs (`src/tabs/`) into modular Vanilla JS views consuming `/api/v1/*`, following the exact layout already proven in `verifica-nomes-diarios-oficiais` and `paulo-investimentos-pessoais`.

---

## 2. Current State vs. Target Architecture

| Layer | Current State | Target State |
| :--- | :--- | :--- |
| **API Framework** | Starlette (`src/api/app.py`, ~358 lines) + manual `openapi.py` | **FastAPI** on Uvicorn (automatic Pydantic v2 + OpenAPI) |
| **Frontend Runtime** | Streamlit (`dashboard.py` + 20 files in `src/tabs/`, ~864 KB) | **Vanilla JS SPA / PWA** (`web/index.html`, `web/js/views/*.js`) |
| **State & Reactivity** | Full Python script rerun on server via WebSocket per interaction | Client-side DOM updates + REST JSON calls |
| **Offline Support** | None (requires live server + WebSocket) | **Service Worker (`sw.js`) + IndexedDB (`offline-db.js`)** |
| **Static Assets / Install** | Browser tab only | `manifest.webmanifest` + installable desktop/mobile PWA |
| **Background Tasks & DB** | `src/database/`, `src/services/`, `src/syncs/`, `orquestrador.py` | **Unchanged** (reused as-is) |

### Reference `web/` Structure (Proven in Sister Repos)

```text
web/
├── index.html
├── icon.svg
├── manifest.webmanifest
├── sw.js                 # Service Worker (App Shell + stale-while-revalidate)
├── css/                  # Modular stylesheets (dark/light tokens)
└── js/
    ├── api.js            # Fetch wrapper, auth headers, offline queue
    ├── app.js            # Client-side router & shell
    ├── charts.js         # Lightweight charts (Canvas/SVG or Chart.js)
    ├── format.js         # BR dates, numbers, sanitization helpers
    ├── grid.js           # Fast client-side table sorting/filtering/pagination
    ├── offline-db.js     # IndexedDB cache & pending mutations queue
    └── views/            # One ES module per domain tab
```

---

## 3. Expected Performance & UX Gains

| Metric / Aspect | Streamlit (Current) | FastAPI + Vanilla JS PWA (Target) | Expected Gain |
| :--- | :--- | :--- | :--- |
| **Interaction Latency (filter/sort/tab)** | 300–1,500 ms (server rerun + WebSocket diff) | **5–30 ms** (local DOM / IndexedDB) | **~10x–50x faster** |
| **Initial Load (Cold / Repeat)** | Heavy JS/WS bundle + Python session boot | Lightweight HTML/CSS/JS cached by SW | **~3x–5x faster** |
| **RAM per Concurrent User** | High (dedicated Python session state per tab) | Negligible (stateless HTTP JSON + shared DB pool) | **~5x–10x lower RAM** |
| **Network Resilience** | Disconnects immediately on drop | Reads cached tickets, extensions, FAQs, schedules offline | **100% read availability offline** |
| **API Boilerplate & Docs** | Manual JSON parsing + `src/api/openapi.py` | Native FastAPI typed routes + auto OpenAPI | Less maintenance & fewer bugs |

---

## 4. Offline-First Strategy (PostgreSQL + IndexedDB + Service Worker)

**PostgreSQL remains the single source of truth** when online. The PWA downloads snapshots into **IndexedDB** and serves reads from cache (*cache-first / stale-while-revalidate*), refreshing the cache whenever a **cron job**, manual **scraper/sync**, or user refresh triggers new data. When offline, the app seamlessly reads from IndexedDB.

- **Tier 1 — Full Offline Read Cache (IndexedDB):**
  - `ramais` / `unidades` (phone directory and MPMS locations)
  - `links_faqs` (Markdown FAQs and technical guides)
  - `plantoes`, `ferias`, `viagens`, `calendario_geral` (schedules)
  - `chamados` (recent snapshot of tickets + comments for consultation)
  - `central_telefonica` (OXE ranges and availability snapshot)
  - `active_directory` & `sccm` (cached snapshots from `ad_db.py` / `sccm_db.py` for **read-only** viewing; live LDAP/WMI queries and manual syncs only run when online)
- **Tier 2 — Encrypted Vault (`senhas`) (On-Demand Decrypt):**
  - Vault entries may be cached in IndexedDB **only in encrypted form** (never plaintext).
  - Clicking "reveal" decrypts on demand — either via an authenticated backend endpoint when online, or client-side via Web Crypto API (`AES-GCM`) using a passphrase-derived key kept strictly in volatile memory (never persisted in IndexedDB/`localStorage`).
- **Tier 3 — Strictly Online Actions:**
  - Triggering scrapers/syncs, live LDAP/WMI refreshes, remote PowerShell execution (`scripts_automacao`), and administrative mutations requiring live backend connectivity.

### Layout & JS Libraries Convention (Matching Sister Repos)
- Reuse the same visual layout, design tokens, and `web/` structure used in `verifica-nomes-diarios-oficiais` and `paulo-investimentos-pessoais`.
- If external JS libraries are needed, follow the `paulo-investimentos-pessoais` pattern: download them via a dedicated command in `00-iniciar.sh` and list them in `.gitignore` instead of committing vendored bundles.

> **Security Note:** Never store plaintext credentials, API keys, session tokens, or decryption keys in IndexedDB or `localStorage`. Keep authentication session-based (HttpOnly cookie or short-lived token) and Fail-Closed.

---

## 5. Phased Migration Roadmap (Strangler Fig Pattern)

```mermaid
flowchart LR
    P0["Phase 0: FastAPI Core<br/>(Migrate src/api/ + keep Streamlit)"] --> P1["Phase 1: PWA Shell<br/>(web/ + Auth + IndexedDB)"]
    P1 --> P2["Phase 2: Read-Heavy Tabs<br/>(Chamados, Ramais, FAQs, Calendario)"]
    P2 --> P3["Phase 3: Operational Tabs<br/>(Bancada, Garantia, OXE, Impressoras)"]
    P3 --> P4["Phase 4: Admin/Live Tabs<br/>(AD, SCCM, Scripts, Config)"]
    P4 --> P5["Phase 5: Decommission Streamlit<br/>(Remove streamlit dep & dashboard.py)"]
```

1. **[x] Phase 0 — Migrate `src/api/` from Starlette to FastAPI:**
   - Added `fastapi>=0.115.0,<1.0.0` to `pyproject.toml` (`uv.lock`).
   - Replaced manual Starlette `Route` handlers with typed FastAPI `APIRouter` modules (`Chamados`, `Cron Daemon`, `Infraestrutura e Catálogos`).
   - Kept `SecurityAndRateLimitMiddleware` (Fail-Closed `X-API-Key`/Bearer + Rate Limiting) and all API tests green.
   - Automatic OpenAPI `3.0.3` + Swagger UI (`/docs`); legacy `src/api/openapi.py` retained until Phase 5 cleanup.
2. **[x] Phase 1 — Bootstrap `web/` PWA Shell & Auth Gate:**
   - Created `web/` (`index.html`, `manifest.webmanifest`, `icon.svg`, `sw.js`, `css/app.css`, `js/api.js`, `js/offline-db.js`, `js/format.js`, `js/app.js`, `js/views/visao_geral.js`).
   - Aligned dark theme and `#ff4b4b` accent/dialog borders with `dashboard.py` / `assets/css/styles.css`.
   - Served `web/` directly from FastAPI (`StaticFiles`) and added `/sw.js` with `Service-Worker-Allowed: /` and `Cache-Control: no-cache`.
   - Added `scripts/run_pwa_mock.py` for zero-Postgres local preview with mocked data and an ephemeral API key.
3. **[x] Phase 2 — Read-Heavy & Highest-ROI Tabs:**
   - Implemented `GET /api/v1/plantoes`, `/ferias`, `/viagens`, `/eventos`, and `/faqs`.
   - Built `web/js/views/chamados.js`, `ramais.js`, `faqs.js`, `escalas.js`, and read-only `infra_cache.js`.
4. **[x] Phase 3 — Operational Tabs:**
   - Implemented `GET /api/v1/doacoes`, `/garantia`, and `/notificacoes`.
   - Built `web/js/views/operacoes.js` covering Doações & DMP, Garantia, and Notificações.
5. **[x] Phase 4 — Encrypted Vault & Online Admin Controls:**
   - Built `web/js/crypto-vault.js` (`PBKDF2-HMAC-SHA256` 250k + `AES-GCM 256-bit` via Web Crypto API).
   - Added `GET /api/v1/senhas` (metadata only) and `POST /api/v1/senhas/{item_id}/reveal` (`Cache-Control: no-store`, Fail-Closed).
   - Built `web/js/views/cofre.js` (offline encrypted vault, online server reveal with 30s auto-hide, and online Cron controls).
   - Explicitly excluded `/api/v1/senhas` and `/reveal` from Service Worker and `api.js` caches.
6. **[ ] Phase 5 — Feature Parity & Decommission Streamlit:**
   - Add remaining interactive forms/write flows (e.g., `mapas`, `portarias`, `fiscalizacao`, live `active_directory`/PowerShell triggers) and `00-iniciar.sh` vendor lib downloads if external JS libs are introduced.
   - Validate parity and remove `streamlit`, `streamlit-aggrid`, `dashboard.py`, `src/tabs/`, and legacy `src/api/openapi.py`.

---

## 6. Key Risks & Mitigations

| Risk | Impact | Mitigation |
| :--- | :--- | :--- |
| **Large migration surface (20 tabs / ~864 KB)** | Medium–High effort | Use Strangler Fig; ship module-by-module while Streamlit stays operational |
| **Stale offline data** | Users acting on outdated tickets | Display "Last synced" badge + TTL expiration + manual refresh button |
| **Sensitive data in browser cache** | Security exposure | Never store plaintext secrets; IndexedDB `vault_encrypted` holds AES-GCM ciphertext only, and `/api/v1/senhas` + `/reveal` bypass SW/API caches |
| **Feature regressions during rewrite** | Operational friction | Keep 100% test coverage on `src/api/` and `src/database/`; add API contract tests per migrated tab |

---

## 7. Next Steps

1. Validate the preview locally on branch `feat/fastapi-pwa-migration` with `python scripts/run_pwa_mock.py` (no `.env` or PostgreSQL required).
2. Track remaining **Phase 5** parity items via [Issue #3](https://github.com/rezendepauloh/automacao-chamados-sti/issues/3) before decommissioning Streamlit.
