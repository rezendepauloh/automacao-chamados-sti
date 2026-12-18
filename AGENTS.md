# AGENTS.md — Guia do Sistema Bancada STI

Este documento centraliza as diretrizes arquiteturais, o ciclo de desenvolvimento de engenharia de software e as instruções operacionais para agentes autônomos de programação que colaboram no repositório **automacao-chamados-sti**.

---

## 🎯 1. Visão Geral e Missão

O **Sistema Bancada STI** é uma plataforma integrada desenvolvida para o setor de Tecnologia da Informação do **Ministério Público do Estado de Mato Grosso do Sul (MPMS)**. 

### Principais Capacidades:
- **Esteira de Chamados (ETR/Orquestrador):** Extração, consolidação e triagem automatizada de chamados de TI originados nos sistemas **OTRS** e **CitSmart**.
- **Classificação Inteligente por IA:** Motor de Machine Learning com pré-processamento em lote (spaCy), enriquecimento de texto com metadados e modelo campeão (*LinearSVC*) para atribuição instantânea de TAGs técnicas, além de rotinas mensais agendadas para recalibração via *GridSearchCV*.
- **Gestão de Bancada & Patrimônio:** Controle de equipamentos em manutenção, preparação de computadores para doação/baixa, redistribuição regional e cálculo de rotas de entrega.
- **Módulos Corporativos:** Gestão de plantões de TI, lista de ramais e unidades administrativas do MPMS, controle de garantias de hardware, chamados de fiscalização e links/FAQs técnicos.
- **Automação Remota:** Execução segura de scripts de auditoria e manutenção de estações de trabalho via PowerShell.

---

## 🔄 2. Ciclo de Engenharia Obrigatório por Prompt / Tarefa

Todos os agentes autônomos devem **obrigatoriamente** seguir o seguinte fluxo de 4 etapas para qualquer requisição ou melhoria solicitada:

```mermaid
flowchart TD
    A["1. Avaliar o que foi dito<br/>(Análise & Diagnóstico)"] --> B["2. Criar Plano de Implementação<br/>(Planejamento Estruturado)"]
    B --> C["3. Criar e Executar Testes<br/>(Unitários, Integração & Docker)"]
    C --> D["4. Atualizar as Documentações<br/>(AGENTS.md, README, Docstrings)"]
```

### 1️⃣ Avaliar o que foi dito (Análise & Diagnóstico)
- Ler atentamente os arquivos envolvidos antes de aplicar qualquer modificação.
- Analisar dependências cruzadas, impactos em tabelas do banco de dados (PostgreSQL/SQLite) e contratos de interface.
- Verificar se a funcionalidade já possui testes existentes em `tests/` ou se exige novas validações.

### 2️⃣ Criar Plano de Implementação (Planejamento Estruturado)
- Estruturar em tópicos objetivos as etapas que serão realizadas.
- Preservar a compatibilidade reversa com o banco de dados híbrido e os serviços de background.
- Garantir que comentários técnicos e docstrings pré-existentes não relacionados à alteração sejam mantidos íntegros.

### 3️⃣ Criar e Executar Testes Unitários e de Integridade (Validação Rigorosa)
- Toda nova funcionalidade, refatoração ou correção de bug **deve vir acompanhada de testes automatizados** em `tests/unit/`, `tests/integration/` ou `tests/components/`.
- **Ambiente de Execução:** Os testes DEVEM ser executados prioritariamente dentro do contêiner Docker ativo:
  ```bash
  docker exec bancada_streamlit_app python tests/run_all.py
  # Ou para uma suíte específica:
  docker exec bancada_streamlit_app python -m unittest tests/unit/test_ml_champion_pipeline.py
  ```
- **Critério de Aceite:** 100% de sucesso na suíte de testes (0 falhas, 0 erros).

### 4️⃣ Atualizar as Documentações e Versionamento (Sincronização Bilíngue & SemVer)
- **Documentação Bilíngue Obrigatória (EN padrão + PT-BR `.pt-BR.md`):** Toda nova documentação ou alteração em arquivos `.md` (`README.md`, `Docs/**/*.md` e `util/**/README.md`) **DEVE** ser mantida rigorosamente sincronizada nos dois idiomas — **inglês** como arquivo padrão (`*.md`) e **português** com o sufixo `.pt-BR.md` (`*.pt-BR.md`) — preservando o seletor de idioma no topo de cada par, tradução integral (sem resumos ou omissões), tabelas, fórmulas TeX, diagramas Mermaid, blocos de código e links relativos.
- Refletir imediatamente nos arquivos de documentação (`AGENTS.md`, `README.md`/`README.pt-BR.md`, `Docs/`, docstrings de módulos e `.env.example`) quaisquer adições de variáveis de ambiente, novas tabelas, parâmetros de algoritmos, flags CLI ou rotas.
- Manter o resumo de contexto, árvores de diretórios e referências `<!-- doc-ref: caminho/arquivo::simbolo -->` sincronizados.
- **Incrementar `VERSION` seguindo SemVer (`X.Y.Z`):** (mantendo `pyproject.toml` sincronizado)
  - **Patch (`0.0.X`):** correções de bug, ajustes de texto, documentação ou refatorações internas sem novos recursos.
  - **Minor (`0.X.0`):** nova funcionalidade compatível.
  - **Major (`X.0.0`):** mudança incompatível (*breaking change*) ou alteração estrutural grande.
- **Tags e GitHub Releases (após autorização de commit/push):** Sempre que houver alteração em `VERSION` e o usuário solicitar `git commit` e `git push`, criar também a tag anotada `v<X.Y.Z>` apontando para o commit, enviá-la ao remoto (`git push origin v<X.Y.Z>`) e publicar a respectiva GitHub Release via `gh release create v<X.Y.Z>` (quando `gh` estiver autenticado).

### ✅ Definition of Done (DoD)
Antes de encerrar qualquer tarefa, o agente **DEVE** cumprir todos os critérios abaixo:
- **Permissões de Scripts:** Garantir permissão executável (`chmod +x`) em novos scripts shell/CLI, quando aplicável.
- **Suíte de Testes Verde & Validação Bilíngue (`i18n`):** Executar `./scripts/check-docs-i18n.sh` e a suíte completa (`docker exec bancada_streamlit_app python tests/run_all.py` ou `python3 tests/run_all.py` em CI/sandbox) com **0 falhas e 0 erros** (incluindo a barreira automática *Docs as Code* + *i18n* em `tests/integration/test_docs_as_code.py`).
- **Sincronia de Guias (`doc-ref`):** Se o `git diff` alterou comportamento visível, assinaturas ou flags, executar `rg 'doc-ref:' Docs/` e atualizar os guias impactados.
- **Auditoria de Workspace:** Conferir `git status -sb` e `git diff --stat` antes de responder ao usuário.
- **Versionamento SemVer (`VERSION`):** Sempre incrementar o arquivo `VERSION` (e sincronizar `pyproject.toml`) seguindo SemVer (**Patch `0.0.X`** para bugfixes/docs/refatorações internas; **Minor `0.X.0`** para nova funcionalidade compatível; **Major `X.0.0`** para *breaking change* ou alteração estrutural grande).
- **Política de Git & Releases Estrita:** **Nunca executar `git commit`, `git push`, `git tag` nem `gh release create` automaticamente** — sempre aguardar solicitação explícita do usuário. Quando o usuário autorizar o commit/push de uma entrega que alterou `VERSION`, criar e enviar a tag anotada `v<X.Y.Z>` e publicar a GitHub Release correspondente.

---

## 🏛️ 3. Arquitetura do Sistema e Estrutura de Diretórios

```
automacao-chamados-sti/
├── 00-iniciar.cmd              # Inicializador rápido para ambiente Windows
├── 00-iniciar.sh               # Inicializador CLI Linux / WSL (Docker Compose, testes e --deploy)
├── AGENTS.md                   # Diretrizes universais e Definition of Done (este arquivo)
├── Dockerfile                  # Container Python 3.11-slim com uv (Rust), /opt/venv, Playwright e spaCy
├── docker-compose.yml          # Orquestração: web (8501), api (8510), db (5432) e evolution-api (8080)
├── dashboard.py                # Ponto de entrada do dashboard web Streamlit
├── init.py                     # Inicializador Python com banner, QR code, bootstrap BD e Cron Daemon
├── orquestrador.py             # Pipeline ETL de chamados (Scraper OTRS/CitSmart -> IA -> BD)
├── .python-version             # Versão Python padrão do projeto (3.11) lida pelo uv
├── pyproject.toml              # Manifesto principal de dependências diretas e configuração [tool.uv]
├── uv.lock                     # Lockfile determinístico com hashes SHA-256 gerado pelo uv
│
├── Docs/                       # 📚 Central Unificada de Documentação Técnica (governada por Docs as Code)
│   ├── README.md               # Índice mestre navegável com hyperlinks
│   ├── arquitetura/            # Dossiê, DB híbrido, IA, segurança, PowerShell, API REST e enriquecimento
│   ├── guias/                  # Deploy Docker/WSL, esteira, bancada/DMP, cron, OXE, FAQs Markdown e utilitários
│   ├── testes/                 # Manual da suíte de testes, mocks portáteis e barreira Docs as Code
│   └── issues/                 # Backlog oficial, marcos entregues, roadmap e histórico de sprints
│
├── data/                       # 📦 Diretório centralizado de dados (volume Docker ./data:/app/data)
│   ├── 01 - Dados Brutos/      # Coletas brutas (OTRS, CitSmart, OXE, SCCM, Unidades)
│   ├── 02 - Dados tratados/    # Bases intermediárias higienizadas e normalizadas
│   ├── 03 - Dados prontos/     # Bases consolidadas e classificadas pela IA
│   ├── calendario.ics          # Calendário consolidado gerado automaticamente
│   └── chamados.db             # Opcional: criado sob demanda apenas em fallback SQLite (DB_TYPE=sqlite)
│
├── src/
│   ├── auth.py                 # Autenticação RBAC, lockout anti-brute-force e tokens assinados
│   ├── config.py               # Configurações, logging, resolução de planilhas e ensure_project_directories()
│   ├── crypto_utils.py         # Criptografia simétrica Fernet com fallback transparente
│   ├── preprocess_chamados.py  # Higienização e consolidação de chamados OTRS/CitSmart
│   ├── preprocess_oxe.py       # Normalização dos dados brutos da Central Telefônica OXE
│   ├── salvar_senha.py         # Assistente CLI do cofre de credenciais
│   ├── tag_classifier.py       # Pipeline de IA: spaCy batch, modelo campeão LinearSVC e --tune (GridSearchCV)
│   ├── terminal.py             # Cores ANSI e impressão bufferless no terminal
│   │
│   ├── api/                    # API REST ASGI (Starlette + Uvicorn + Pydantic v2) em container isolado
│   │   ├── app.py              # Rotas /health, /openapi.json, /docs e /api/v1/*
│   │   ├── security.py         # Autenticação Fail-Closed (X-API-Key/Bearer) e Rate Limiter
│   │   ├── schemas.py          # Validação Pydantic v2 para leitura e edição
│   │   ├── service.py          # Consultas e mutações parametrizadas (PostgreSQL/SQLite)
│   │   └── openapi.py          # Especificação OpenAPI 3.0.3 e Swagger UI
│   │
│   ├── components/             # Componentes visuais reutilizáveis Streamlit (7 módulos)
│   │   ├── calendar.py         # FullCalendar v6 unificado
│   │   ├── dmp_patrimonio_report.py # Cruzamento multi-origem e relatório consolidado DMP
│   │   ├── header.py           # Cabeçalho e sessão autenticada
│   │   ├── metric_cards.py     # Cards de indicadores
│   │   ├── pagination.py       # Paginação de listas e DataFrames
│   │   ├── status_banner.py    # Banners de status e expander de logs persistentes
│   │   └── subtabs.py          # Navegação por subabas
│   │
│   ├── database/               # Camada DAO híbrida (PostgreSQL padrão / SQLite fallback — 22 módulos)
│   │   ├── bootstrap.py        # Inicialização automática e idempotente de todas as tabelas/índices/seeds
│   │   ├── connection.py       # Gerenciador de conexão com pool (get_connection)
│   │   ├── tickets_db.py       # Persistência e consultas de chamados
│   │   ├── cron_db.py          # Gestão de 18 agendamentos padrão e logs do Cron Daemon
│   │   ├── ad_db.py            # Cache de dados do Active Directory
│   │   ├── central_db.py       # Dados da Central Telefônica OXE
│   │   ├── donations_db.py     # Doações incrementais, baixas e entregas_dmp
│   │   ├── garantia_db.py      # Gestão de garantias de hardware
│   │   ├── ramais_db.py        # Cadastro e busca rápida de ramais
│   │   ├── sccm_db.py          # Dados integrados de inventário SCCM/MECM
│   │   └── ...                 # Demais módulos DAO por domínio
│   │
│   ├── scrapers/               # Motores de coleta web unificados (Requests + Playwright)
│   │   ├── otrs_scraper_fast.py# Coletor HTTP veloz via requests + BeautifulSoup com retry automático
│   │   ├── citsmart_scraper.py # Coletor automatizado via Playwright Chromium (fila + comentários)
│   │   ├── sharepoint_downloader.py # Downloader híbrido ultrarrápido (requests em cache + Playwright)
│   │   └── ...                 # Scrapers de plantões, ramais, unidades, OXE, PaperCut e FAQs
│   │
│   ├── services/               # Serviços corporativos e workers em segundo plano
│   │   ├── cron_scheduler.py   # Daemon de agendamento em segundo plano (tarefas periódicas)
│   │   ├── faq_markdown.py     # Leitura, deduplicação, mídias e exportação HTML standalone de FAQs (.md)
│   │   ├── firewall_auth.py    # Autenticação reativa no portal cativo FortiGate (fgtauth)
│   │   ├── ticket_enrichment.py# Enriquecimento em cascata (sAMAccountName, IP, Hostname, datas BR)
│   │   ├── ad_ldap_service.py  # Integração Active Directory via LDAPv3
│   │   ├── sccm_service.py     # Integração WMI/CIM e importação de inventário SCCM
│   │   ├── ics_export.py       # Exportação e publicação de calendário .ics RFC 5545
│   │   ├── evolution_client.py # Cliente fail-closed Evolution API (WhatsApp)
│   │   └── member_matcher.py   # Matching determinístico de membros da equipe
│   │
│   ├── syncs/                  # Workers desacoplados de sincronização (11 módulos)
│   ├── tabs/                   # 20 abas modulares da interface Streamlit
│   ├── protocol_handler/       # Disparador Windows bancada:// (bancada-launcher.ps1 + .reg/.cmd)
│   └── scripts_powershell/     # Automações remotas (Analisador, Manutenção, Perfis, AD/SCCM, sccm_sync)
│
├── tests/                      # Suíte de testes automatizados (portátil Docker + CI/sandbox)
│   ├── run_all.py              # Runner mestre de validação de 100% dos testes
│   ├── test_helpers.py         # Mocks universais e flags HAS_REAL_* para portabilidade
│   ├── unit/                   # Testes unitários (banco, IA, criptografia, API, OXE, FAQ, orquestrador)
│   ├── integration/            # Testes de integração (ICS, Docker, .env e barreira Docs as Code)
│   ├── components/             # Testes de componentes e caches Streamlit
│   ├── scripts/                # Testes de integridade de scripts PowerShell e deploy
│   └── services/               # Testes dos workers de serviço (Cron Daemon)
│
└── util/
    ├── arquivos/               # Conversor PDF -> PNG (converter_pdf.py)
    ├── deploy/                 # Migração inicial WSL -> WSL (migrar_para_producao.sh)
    ├── diagnosticos/           # Inspeção de datas e validação JSON FullCalendar
    ├── limpeza_banco/          # Limpeza de chamados, impressoras, plantões e localidades NaN
    ├── migracoes/              # Scripts de migração de schema e dados (SQLite -> PostgreSQL)
    ├── rede_firewall/          # Configuração portproxy/firewall Windows para WSL2
    ├── comparar_scrapers.py    # Benchmark comparativo OTRS Fast vs legado
    ├── comparar_sharepoint_downloaders.py # Benchmark do downloader híbrido SharePoint
    └── schema_sqlite.sql       # Schema SQLite de referência
```

---

## ⚙️ 4. Diretrizes Técnicas e Padrões de Código

### 🐳 Execução em Contêiner Docker
- **Isolamento de Ambiente:** O ambiente de produção e desenvolvimento roda 100% em containers Docker separados (`bancada_streamlit_app`, `bancada_api_server`, `bancada_postgres_db` e `bancada_evolution_api`), garantindo que falhas ou picos de carga no Streamlit não derrubem a API REST e vice-versa.
- Toda execução de comandos de teste, scripts ou migrações deve ser executada prioritariamente via:
  ```bash
  docker exec bancada_streamlit_app python <caminho_do_script>
  ```

### 📚 Barreira Automática de Documentação ("Docs as Code" & Bilíngue `i18n`) (`tests/integration/test_docs_as_code.py` + `scripts/check-docs-i18n.sh`)
A suíte de testes integra automaticamente a barreira `TestDocsAsCodeGovernance` e o validador `./scripts/check-docs-i18n.sh`, que **falham imediatamente** se detectarem qualquer desvio entre código e documentação ou dessincronização entre idiomas:
- **Sincronização Bilíngue Estrita (EN + PT-BR):** `README.md` ↔ `README.pt-BR.md`, todos os arquivos em `Docs/**/*.md` ↔ `Docs/**/*.pt-BR.md` e `util/**/README.md` ↔ `util/**/README.pt-BR.md` devem existir em pares completos, com seletor de idioma no topo de cada arquivo.
- **Zero arquivos órfãos em `Docs/`:** Todo `.md` (EN) em `Docs/` deve estar linkado em `Docs/README.md` **e** em `README.md`; todo `.pt-BR.md` (PT-BR) em `Docs/` deve estar linkado em `Docs/README.pt-BR.md` **e** em `README.pt-BR.md`.
- **Cobertura de inventário:** Todos os arquivos `tests/**/test_*.py` devem constar em `Docs/testes/suite_de_testes_automatizados.md` (e `.pt-BR.md`), e novos módulos de `src/` ou utilitários em `util/` devem constar na documentação principal (`README.md`, `AGENTS.md` ou guias em `Docs/`).
- **Links relativos e imagens válidos nos dois idiomas:** Nenhum link Markdown relativo ou referência a imagem quebrada em `README.md`, `README.pt-BR.md`, `AGENTS.md`, `Docs/**/*.md`, `Docs/**/*.pt-BR.md` ou `util/**/README*.md` (blocos de código e caminhos gitignored/runtime são ignorados).
- **Título `# H1` obrigatório:** Todo `.md` e `.pt-BR.md` dentro de `Docs/` deve possuir um título `# H1` válido.
- **Sincronia de `.env.example`:** Toda variável de ambiente de configuração lida no código deve estar documentada no `.env.example` (com placeholder vazio ou genérico — jamais segredos reais).
- **Rastreabilidade por `<!-- doc-ref: caminho/arquivo::simbolo -->`:** Toda referência em Markdown é validada contra o código via **AST** (em Python) e **regex** (em Bash/PowerShell/Rust/JS e outras linguagens). Ao alterar código coberto, consulte `rg 'doc-ref:' Docs/` para atualizar os guias vinculados.
- **Flags CLI sincronizadas:** Toda flag `--flag` de `00-iniciar.sh`, `src/tag_classifier.py` ou `orquestrador.py`/`init.py` deve estar documentada no `README.md`.

### 🧠 Inteligência Artificial & Pipeline de Classificação (`src/tag_classifier.py`)
- **Pré-processamento spaCy em Lote:** Utilizar `clean_texts_batch` com `nlp.pipe(batch_size=256, n_process=1)` e pipes de parser/ner desativados (`disable=["parser", "ner"]`) para máxima velocidade.
- **Enriquecimento de Features:** A função `compose_ticket_text` deve unificar Título, Unidade, Descrição e Comentários para garantir assertividade na predição.
- **Modelo Campeão:** O classificador de rotina deve instanciar diretamente a arquitetura vencedora do GridSearchCV:
  ```python
  Pipeline([
      ('tfidf', TfidfVectorizer(ngram_range=(1, 2), max_df=0.7, min_df=1)),
      ('clf', LinearSVC(C=1.0, class_weight='balanced', random_state=42, dual=False))
  ])
  ```
- **Recalibração Profunda:** O `GridSearchCV` exaustivo deve ser acionado apenas via tarefa periódica mensal (`retrain_ia_gridsearch`) no Cron Daemon ou pelo botão manual de sintonia na aba de Configurações (`--tune`).

### 📊 Resolução Unificada de Planilhas e URLs do SharePoint (`src/config.py`)
- **Cascata de Prioridade Obrigatória:** Toda consulta a caminhos ou links de planilhas (Doações, Fiscalização, Garantias, Férias, Viagens, Escala Matutina e Chamados) DEVE utilizar o helper `get_spreadsheet_setting(key, default)`:
  1. **Prioridade 1:** Configurações salvas no Banco de Dados (`system_settings`).
  2. **Prioridade 2 (Fallback):** Arquivo `.env` (montado em tempo real no Docker via volume).
  3. **Prioridade 3:** Valor padrão (*default*) especificado no código.
- **Tratamento Seguro de URLs vs Caminhos Locais:** NUNCA concatenar `USER_HOME / valor` diretamente caso o valor seja uma URL remota (`http://` ou `https://`). Utilize sempre `resolve_spreadsheet_path(key, default_cache_name)` para evitar caminhos corrompidos (`/root/https:/...`), direcionando URLs remotas para o cache local padronizado em `uploads/`.

### 🔒 Segurança, Hardening & Cofre de Credenciais (`src/crypto_utils.py`, `src/auth.py`)
- **Nenhum Segredo Rastreável:** Nenhum token, senha ou chave privada deve ser commitado no repositório. O `.gitignore` bloqueia `.env`, `.secret.key`, `*.key`, `*.pem`, `cred_admin*.xml` e `sccm_inventory.json`.
- **Proibição Absoluta de Fallbacks com Dados Sensíveis:** NUNCA colocar dados reais, nomes de membros/servidores, contas de usuário (ex: `usuario_admin`, `usuario`), domínios internos ou credenciais como valores de fallback padrão em chamadas `os.getenv("VAR", "valor_secreto")` ou `_cfg(...)`. O valor do fallback padrão DEVE ser estritamente vazio (`""`), `None`, ou genérico/mock quando em ambiente de testes. Fornecer o valor sensível como fallback anula todo o isolamento de segurança.
- **Arquitetura Fail-Closed:** Serviços externos, conexões de banco e APIs (Evolution API, SCCM, PostgreSQL) NUNCA devem iniciar com senhas fracas padrão ou chaves vazias. Na ausência de variáveis obrigatórias, o sistema deve abortar ou recusar a operação imediatamente.
- **Isolamento de Portas:** Portas internas, da API e de banco no `docker-compose.yml` (PostgreSQL 5432, Evolution API 8080, API REST 8510) devem ser mantidas restritas a `127.0.0.1` por padrão (acessíveis no WSL localmente e no RedHat via túnel SSH ou reverse proxy TLS).
- **API REST Fail-Closed (`src/api/`):** Todos os endpoints `/api/v1/*` exigem `X-API-Key` ou `Authorization: Bearer` comparados via `hmac.compare_digest` contra `BANCADA_API_KEY` (>= 16 chars; retorna 503 se ausente), com Rate Limiting por IP e validação Pydantic v2. O PostgreSQL opera com `statement_timeout=15000`, `lock_timeout=5000` e `idle_in_transaction_session_timeout=30000`.
- **Sanitização de Inputs & Whitelist Regex:** Hostnames, IPs e parâmetros passados a scripts remotos devem ser validados via regex (`^[a-zA-Z0-9][a-zA-Z0-9.\-_]{0,252}$`). Credenciais nunca são passadas na linha de comando, e sim via `env`. Filtros LDAP devem utilizar `escape_filter_chars` e caminhos de arquivos devem barrar Path Traversal (`..`).
- **Rate Limiting & Anti-Brute-Force:** O módulo de autenticação implementa bloqueio temporário (lockout) automático após 5 tentativas consecutivas incorretas (5 minutos de espera).
- **Permissões 0600:** Arquivos sensíveis (`.env`, `.secret.key`, XMLs de credenciais) recebem permissão restrita `0600` (`-rw-------`).
- Em caso de troca de ambiente ou chave mestra ausente, a função `decrypt_value()` nunca deve lançar exceção fatal nem retornar o token corrompido como senha válida: deve registrar aviso nos logs e retornar string vazia `""`, permitindo o fallback transparente para o keyring do SO ou variáveis de ambiente.

### 💻 Interface Streamlit
- Para elementos de layout que ocupam a largura completa da tela, utilize o parâmetro moderno `width='stretch'` (evitando o parâmetro obsoleto `use_container_width=True` em componentes mais novos).
- Renderização de componentes HTML personalizados deve ser feita através de `st.components.v1.html(...)`.
- **Logs e Cliques em Tempo Real (Bufferless Output):** Tanto o Dockerfile quanto o docker-compose.yml operam com `PYTHONUNBUFFERED=1`. Cliques e submissões do Streamlit são interceptados automaticamente em `setup_streamlit_button_logging()` emitindo mensagens imediatas via `logging` configurado para `sys.stdout` e `print(..., flush=True)` para visibilidade instantânea no terminal. Funções visuais em `src/terminal.py` também forçam `flush=True`.

### 🪟 Scripts PowerShell (`src/scripts_powershell/`)
- Todos os arquivos `.ps1` DEVEM ser salvos com **UTF-8 com BOM** (`utf-8-sig`). A ausência de BOM pode causar falhas de interpretação de acentos pelo console do Windows PowerShell legados (versões 5.1).
- Todos os arquivos Python e de configuração devem usar quebra de linha no padrão Unix (`LF`).

---

## 🚀 5. Comandos de Referência Rápida

| Objetivo | Comando |
| :--- | :--- |
| **Rodar Toda a Suíte de Testes** | `docker exec bancada_streamlit_app python tests/run_all.py` |
| **Validar Documentação Bilíngue (i18n)** | `./scripts/check-docs-i18n.sh` |
| **Rodar Barreira Docs as Code** | `docker exec bancada_streamlit_app python -m unittest tests/integration/test_docs_as_code.py` |
| **Rastrear Guias por `doc-ref`** | `rg 'doc-ref:' Docs/` |
| **Rodar Testes de Segurança & Hardening** | `docker exec bancada_streamlit_app python -m unittest tests/unit/test_security_hardening.py` |
| **Rodar Testes da IA Campeã** | `docker exec bancada_streamlit_app python -m unittest tests/unit/test_ml_champion_pipeline.py` |
| **Rodar o Orquestrador de Chamados** | `docker exec bancada_streamlit_app python orquestrador.py` |
| **Recalibrar IA (GridSearchCV Completo)** | `docker exec bancada_streamlit_app python src/tag_classifier.py --tune` |
| **Migrar SQLite para PostgreSQL** | `docker exec -e POSTGRES_HOST=db bancada_streamlit_app python util/migracoes/migrar_sqlite_para_postgres.py` |
| **Verificar Status dos Contêineres** | `docker compose ps` |
| **Rodar Testes da API REST** | `docker exec bancada_streamlit_app python -m unittest tests/unit/test_api.py` |
| **Visualizar Logs do Streamlit** | `docker compose logs -f web` |
| **Visualizar Logs da API REST** | `docker compose logs -f api` |
| **Deploy Contínuo (WSL Dev → WSL Prod)** | `./00-iniciar.sh --deploy` (ou `-dp`) |
| **Migração Inicial Completa (WSL → WSL)** | `./util/deploy/migrar_para_producao.sh` |
| **Sincronizar Ambiente Local (`uv`)** | `uv sync --frozen` |
| **Rodar Suíte de Testes Local (`uv`)** | `uv run --frozen python tests/run_all.py` |
| **Atualizar Lockfile (`uv.lock`)** | `uv lock` |

