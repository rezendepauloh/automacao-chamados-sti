🌐 **Idioma / Language:** [English](plano_migracao_fastapi_pwa.md) | **Português (PT-BR)**

# 🚀 Análise de Viabilidade e Plano de Migração — FastAPI + PWA Offline (Vanilla JS)

> **Status:** Fases 0–4 Implementadas na branch `feat/fastapi-pwa-migration` (Streamlit preservado; Fase 5 pendente)  
> **Arquiteturas de Referência:** [`verifica-nomes-diarios-oficiais`](https://github.com/rezendepauloh/verifica-nomes-diarios-oficiais) e [`paulo-investimentos-pessoais`](https://github.com/rezendepauloh/paulo-investimentos-pessoais)  
> **Escopo:** Migrar a camada de API REST (`src/api/`) de Starlette para **FastAPI + Uvicorn** e substituir gradualmente a interface **Streamlit** (`dashboard.py` + `src/tabs/` — 20 módulos, ~864 KB) por um **PWA Offline-First em Vanilla JS** (`web/`) apoiado em **Service Worker + IndexedDB**.

---

## 1. Resumo Executivo e Veredito de Viabilidade

**Veredito: Altamente viável e fortemente recomendado** — desde que executado de forma incremental usando o padrão **Strangler Fig** (coexistindo com o Streamlit durante a migração), em vez de uma reescrita total de uma só vez (*big-bang*).

Como o **Bancada STI** já separa:
- a camada de acesso a dados (`src/database/`, 22 módulos DAO),
- os serviços de negócio e workers em background (`src/services/`, `src/syncs/`),
- o pipeline de ML (`src/tag_classifier.py`), e
- um servidor ASGI de API isolado (`src/api/` rodando em Uvicorn na porta `8510`),

o esforço de migração concentra-se em duas frentes bem delimitadas:
1. **API Backend (`src/api/`):** Evoluir do roteamento Starlette manual + OpenAPI manual (`openapi.py`) para **FastAPI** (validação automática de entrada/saída via Pydantic v2, injeção de dependências e geração automática de OpenAPI 3.1/Swagger).
2. **Frontend (`web/`):** Reconstruir as 20 abas Streamlit (`src/tabs/`) como views modulares em Vanilla JS consumindo `/api/v1/*`, seguindo exatamente o layout já comprovado em `verifica-nomes-diarios-oficiais` e `paulo-investimentos-pessoais`.

---

## 2. Estado Atual vs. Arquitetura Alvo

| Camada | Estado Atual | Arquitetura Alvo |
| :--- | :--- | :--- |
| **Framework de API** | Starlette (`src/api/app.py`, ~358 linhas) + `openapi.py` manual | **FastAPI** no Uvicorn (Pydantic v2 + OpenAPI automático) |
| **Runtime de Frontend** | Streamlit (`dashboard.py` + 20 arquivos em `src/tabs/`, ~864 KB) | **SPA / PWA em Vanilla JS** (`web/index.html`, `web/js/views/*.js`) |
| **Estado e Reatividade** | Rerun completo do script Python no servidor via WebSocket a cada interação | Atualização direta no DOM do cliente + chamadas REST JSON |
| **Suporte Offline** | Nenhum (depende do servidor ativo + WebSocket) | **Service Worker (`sw.js`) + IndexedDB (`offline-db.js`)** |
| **Assets Estáticos / Instalação** | Apenas aba do navegador | `manifest.webmanifest` + PWA instalável (desktop/mobile) |
| **Tarefas em Background e BD** | `src/database/`, `src/services/`, `src/syncs/`, `orquestrador.py` | **Inalterados** (reaproveitados integralmente) |

### Estrutura `web/` de Referência (Comprovada nos Repositórios Irmãos)

```text
web/
├── index.html
├── icon.svg
├── manifest.webmanifest
├── sw.js                 # Service Worker (App Shell + stale-while-revalidate)
├── css/                  # Folhas de estilo modulares (tokens claro/escuro)
└── js/
    ├── api.js            # Wrapper de fetch, headers de auth, fila offline
    ├── app.js            # Roteador client-side e shell da aplicação
    ├── charts.js         # Gráficos leves (Canvas/SVG ou Chart.js)
    ├── format.js         # Helpers de datas BR, números e sanitização
    ├── grid.js           # Ordenação, filtro e paginação rápidos no cliente
    ├── offline-db.js     # Cache IndexedDB e fila de mutações pendentes
    └── views/            # Um módulo ES por aba de domínio
```

---

## 3. Ganhos Esperados de Performance e UX

| Métrica / Aspecto | Streamlit (Atual) | FastAPI + PWA Vanilla JS (Alvo) | Ganho Esperado |
| :--- | :--- | :--- | :--- |
| **Latência de Interação (filtro/ordem/aba)** | 300–1.500 ms (rerun no servidor + diff via WebSocket) | **5–30 ms** (DOM local / IndexedDB) | **~10x–50x mais rápido** |
| **Carga Inicial (Cold / Repetida)** | Bundle JS/WS pesado + inicialização de sessão Python | HTML/CSS/JS leves em cache no Service Worker | **~3x–5x mais rápido** |
| **RAM por Usuário Simultâneo** | Alta (estado de sessão Python dedicado por aba) | Desprezível (HTTP JSON stateless + pool de BD compartilhado) | **~5x–10x menos RAM** |
| **Resiliência de Rede** | Desconecta imediatamente se a rede/servidor cair | Lê chamados, ramais, FAQs e escalas em cache offline | **100% de leitura disponível offline** |
| **Boilerplate de API e Docs** | Parsing JSON manual + `src/api/openapi.py` | Rotas tipadas nativas no FastAPI + OpenAPI automático | Menos manutenção e menos bugs |

---

## 4. Estratégia Offline-First (PostgreSQL + IndexedDB + Service Worker)

O **PostgreSQL continua sendo a fonte da verdade** quando online. O PWA baixa os snapshots para o **IndexedDB** e atende leituras direto do cache (*cache-first / stale-while-revalidate*), atualizando os dados sempre que um **agendamento do Cron**, **scraper/sync manual** ou refresh do usuário trouxer novidades. Quando offline, o sistema lê normalmente direto do IndexedDB.

- **Tier 1 — Cache Completo de Leitura Offline (IndexedDB):**
  - `ramais` / `unidades` (lista telefônica e unidades do MPMS)
  - `links_faqs` (FAQs em Markdown e guias técnicos)
  - `plantoes`, `ferias`, `viagens`, `calendario_geral` (escalas e agendas)
  - `chamados` (snapshot recente de chamados + comentários para consulta)
  - `central_telefonica` (ranges e disponibilidade da OXE)
  - `active_directory` e `sccm` (snapshots em cache de `ad_db.py` / `sccm_db.py` para visualização **somente leitura**; consultas LDAP/WMI ao vivo e syncs manuais só executam quando online)
- **Tier 2 — Cofre de Senhas (`senhas`) Criptografado (Descriptografia Sob Demanda):**
  - As entradas do cofre podem ser armazenadas no IndexedDB **apenas de forma criptografada** (nunca em texto puro).
  - Ao clicar no botão para visualizar, a senha é descriptografada sob demanda — via endpoint autenticado do backend quando online, ou no cliente via Web Crypto API (`AES-GCM`) com chave derivada de senha mantida apenas em memória volátil (nunca persistida no IndexedDB/`localStorage`).
- **Tier 3 — Ações Estritamente Online:**
  - Disparar scrapers/syncs, atualizações LDAP/WMI ao vivo, execução remota de scripts PowerShell (`scripts_automacao`) e mutações administrativas que exijam o backend ativo.

### Convenção de Layouts e Bibliotecas JS (Padrão dos Repositórios Irmãos)
- Manter ao máximo os mesmos layouts, tokens visuais e estrutura `web/` usados em `verifica-nomes-diarios-oficiais` e `paulo-investimentos-pessoais`.
- Caso seja necessário baixar alguma biblioteca JS externa, seguir o padrão do `paulo-investimentos-pessoais`: adicionar um comando específico em `00-iniciar.sh` para fazer o download e incluir os arquivos baixados no `.gitignore`.

> **Nota de Segurança:** Nunca armazenar credenciais em texto puro, API keys, tokens de sessão ou chaves de descriptografia no IndexedDB ou `localStorage`. Manter autenticação baseada em sessão (cookie HttpOnly ou token de curta duração) e política Fail-Closed.

---

## 5. Roadmap de Migração em Fases (Padrão Strangler Fig)

```mermaid
flowchart LR
    P0["Fase 0: Core FastAPI<br/>(Migrar src/api/ + manter Streamlit)"] --> P1["Fase 1: Shell PWA<br/>(web/ + Auth + IndexedDB)"]
    P1 --> P2["Fase 2: Abas de Leitura<br/>(Chamados, Ramais, FAQs, Calendário)"]
    P2 --> P3["Fase 3: Abas Operacionais<br/>(Bancada, Garantia, OXE, Impressoras)"]
    P3 --> P4["Fase 4: Abas Admin/Online<br/>(AD, SCCM, Scripts, Config)"]
    P4 --> P5["Fase 5: Descomissionar Streamlit<br/>(Remover dep streamlit e dashboard.py)"]
```

1. **[x] Fase 0 — Migrar `src/api/` de Starlette para FastAPI:**
   - Adicionado `fastapi>=0.115.0,<1.0.0` ao `pyproject.toml` (`uv.lock`).
   - Substituídos handlers Starlette `Route` por `APIRouter` tipados do FastAPI (`Chamados`, `Cron Daemon`, `Infraestrutura e Catálogos`).
   - Mantidos `SecurityAndRateLimitMiddleware` (Fail-Closed `X-API-Key`/Bearer + Rate Limiting) e todos os testes de API verdes.
   - OpenAPI `3.0.3` + Swagger UI (`/docs`) gerados automaticamente; `src/api/openapi.py` mantido como legado até a Fase 5.
2. **[x] Fase 1 — Bootstrap do Shell PWA `web/` e Auth Gate:**
   - Criado `web/` (`index.html`, `manifest.webmanifest`, `icon.svg`, `sw.js`, `css/app.css`, `js/api.js`, `js/offline-db.js`, `js/format.js`, `js/app.js`, `js/views/visao_geral.js`).
   - Tema escuro e destaque/bordas `#ff4b4b` alinhados ao `dashboard.py` / `assets/css/styles.css`.
   - `web/` servido diretamente pelo FastAPI (`StaticFiles`) e `/sw.js` com `Service-Worker-Allowed: /` e `Cache-Control: no-cache`.
   - Criado `scripts/run_pwa_mock.py` para preview local sem PostgreSQL, com dados mockados e API Key efêmera.
3. **[x] Fase 2 — Abas de Leitura / Maior ROI:**
   - Implementados `GET /api/v1/plantoes`, `/ferias`, `/viagens`, `/eventos` e `/faqs`.
   - Criadas `web/js/views/chamados.js`, `ramais.js`, `faqs.js`, `escalas.js` e `infra_cache.js` (somente leitura).
4. **[x] Fase 3 — Abas Operacionais:**
   - Implementados `GET /api/v1/doacoes`, `/garantia` e `/notificacoes`.
   - Criada `web/js/views/operacoes.js` cobrindo Doações & DMP, Garantia e Notificações.
5. **[x] Fase 4 — Cofre Criptografado e Ações Online:**
   - Criado `web/js/crypto-vault.js` (`PBKDF2-HMAC-SHA256` 250k + `AES-GCM 256-bit` via Web Crypto API).
   - Adicionados `GET /api/v1/senhas` (apenas metadados) e `POST /api/v1/senhas/{item_id}/reveal` (`Cache-Control: no-store`, Fail-Closed).
   - Criada `web/js/views/cofre.js` (cofre offline criptografado, revelação online com auto-ocultação em 30s e controles online do Cron).
   - `/api/v1/senhas` e `/reveal` excluídos explicitamente do cache do Service Worker e de `api.js`.
6. **[ ] Fase 5 — Paridade Funcional e Descomissionamento do Streamlit:**
   - Adicionar formulários/escritas restantes (`mapas`, `portarias`, `fiscalizacao`, ações ao vivo de `active_directory`/PowerShell) e download de libs externas em `00-iniciar.sh` caso necessário.
   - Validar paridade completa e remover `streamlit`, `streamlit-aggrid`, `dashboard.py`, `src/tabs/` e o legado `src/api/openapi.py`.

---

## 6. Principais Riscos e Mitigações

| Risco | Impacto | Mitigação |
| :--- | :--- | :--- |
| **Superfície grande de migração (20 abas / ~864 KB)** | Esforço médio–alto | Usar Strangler Fig; entregar módulo por módulo mantendo o Streamlit operacional |
| **Dados desatualizados no modo offline** | Usuário agir sobre chamado antigo | Exibir indicador de "Última sincronização" + TTL de expiração + botão de atualizar |
| **Dados sensíveis em cache do navegador** | Exposição de segurança | Nunca armazenar texto puro; `vault_encrypted` guarda apenas ciphertext AES-GCM, e `/api/v1/senhas` + `/reveal` ignoram os caches do SW/API |
| **Regressões funcionais durante a reescrita** | Atrito operacional | Manter 100% de cobertura de testes em `src/api/` e `src/database/`; criar testes de contrato por aba migrada |

---

## 7. Próximos Passos

1. Validar o preview localmente na branch `feat/fastapi-pwa-migration` com `python scripts/run_pwa_mock.py` (sem precisar de `.env` nem PostgreSQL).
2. Acompanhar os itens restantes da **Fase 5** na [Issue #3](https://github.com/rezendepauloh/automacao-chamados-sti/issues/3) antes de descomissionar o Streamlit.
