🌐 **Idioma / Language:** [English](backlog_e_historico_de_issues.md) | **Português (PT-BR)**

# Backlog, Histórico de Entregas e Roadmap

> **Data de Atualização:** Dezembro de 2026  
> **Sistema:** Bancada STI — Ministério Público do Estado de Mato Grosso do Sul (MPMS)  
> 📜 *Para consultar o histórico detalhado dos ciclos de desenvolvimento anteriores (#1 a #12), consulte [historico_sprints_legadas.md](historico_sprints_legadas.pt-BR.md).*

---

## 🏆 1. Histórico de Melhorias e Entregas Recentes

### 🚀 Marco: Governança Docs-as-Code, API REST, FAQs Markdown & OXE (Dez/2026)
- [x] **API REST Isolada (`src/api/`):** Serviço ASGI FastAPI + Uvicorn + Pydantic v2 em container dedicado (`bancada_api_server:8510`) com autenticação *fail-closed*, rate limiting por IP, OpenAPI 3.0.3/Swagger (`/docs`) automático e protótipo coexistente PWA Offline-First em Vanilla JS (`web/` — Fases 0–4 na branch `feat/fastapi-pwa-migration`, acompanhado na [Issue #3](https://github.com/rezendepauloh/automacao-chamados-sti/issues/3)).
- [x] **Migração Inicial & Deploy Contínuo WSL → WSL:** Scripts [`util/deploy/migrar_para_producao.sh`](../../util/deploy/migrar_para_producao.sh), `./00-iniciar.sh --deploy` e [`util/rede_firewall/configurar_portproxy_firewall.ps1`](../../util/rede_firewall/configurar_portproxy_firewall.ps1).
- [x] **Manuais em Markdown & Exportação HTML Standalone (`src/services/faq_markdown.py`):** Integração com a biblioteca SharePoint `Manuais Markdown`, deduplicação, resolução de mídias/callouts e exportação autocontida em `.html`.
- [x] **Central Telefônica OXE — Ramais Disponíveis & Ranges Oficiais (`src/tabs/central_telefonica.py`):** Detecção automática de lacunas numéricas, faixa personalizada e subaba **Ranges Oficiais por Unidade** cruzada em tempo real.
- [x] **Doações Incrementais, Entregas DMP & Retry OTRS:** Sincronização incremental de doações, tabela `entregas_dmp`, filtros avançados nos relatórios HTML, retry automático no `otrs_scraper_fast.py` e expander de logs persistente na UI.
- [x] **Barreira Automática "Docs as Code" (`tests/integration/test_docs_as_code.py`):** Validação contínua de links relativos, arquivos órfãos em `Docs/`, títulos H1, variáveis `.env.example`, flags CLI e referências `<!-- doc-ref: ... -->` via AST/regex.

### 🚀 Marco: Modernização de Arquitetura e Engenharia de IA (Nov/2026)
- [x] **Scraper HTTP Rápido do OTRS (`src/scrapers/otrs_scraper_fast.py`):**
  - Substituição da automação pesada por sessão HTTP nativa multithreaded (`requests` + `BeautifulSoup`).
  - Redução de tempo de extração de chamados de minutos para menos de 10 segundos (~24x mais veloz).
  - Captura live de notas e comentários para chamados em andamento via paralelismo (`ThreadPoolExecutor`).
- [x] **Aceleração do Pipeline de IA e Modelo Campeão (`src/tag_classifier.py`):**
  - Otimização do spaCy em lote (`clean_texts_batch`) com desativação de componentes lentos.
  - Fixação do modelo campeão `LinearSVC` com `TfidfVectorizer` (F1 ~ 0.8423) para rotinas ordinárias, baixando o tempo de treino para frações de segundo.
  - Implementação de tarefa agendada mensal (`retrain_ia_gridsearch`) no Cron Daemon para recalibração profunda via `GridSearchCV`.
  - Enriquecimento de features combinando Título, Unidade, Descrição e Comentários (`compose_ticket_text`).
- [x] **Transição para Banco de Dados Híbrido PostgreSQL & SQLite:**
  - Migração com sucesso de mais de 16.000 registros para contêiner PostgreSQL 15 (`bancada_postgres_db`).
  - Gerenciador de conexão com pool resiliente e fallback automático em `src/database/connection.py`.
- [x] **Cofre de Segurança Resiliente (`src/crypto_utils.py`):**
  - Proteção contra falhas em trocas de ambiente: tokens incompatíveis não travam a autenticação e caem graciosamente para keyring e variáveis de ambiente.
- [x] **Padronização para Agentes Autônomos (`AGENTS.md`):**
  - Definição do Ciclo de Engenharia Obrigatório de 4 etapas: Avaliar -> Planejar -> Testar -> Documentar + Definition of Done.
  - Estruturação completa da documentação no padrão unificado `Docs/`.
- [x] **Upgrade do Modal de Chamados & Enriquecimento em Cascata (`src/tabs/chamados.py`, `src/services/ticket_enrichment.py`):**
  - Exibição automática do `sAMAccountName` entre parênteses após o nome do usuário (via `id_cliente`, `ad_cache_users`, `sccm_cache_users` e fallback LDAP).
  - Descoberta em cascata de IP de Origem e Hostname (texto/comentários, patrimônio, `sccm_cache_devices`, `ad_cache_computers`, histórico de chamados, DNS/rDNS e SCCM ao vivo) com fallback final garantido para `N/A`.
  - Exibição das datas de criação e atualização no padrão brasileiro `dd/mm/aaaa hh:mm:ss` e reposicionamento equilibrado dos accordions no modal.

---

## 📌 2. Backlog e Próximos Passos (Roadmap)

### Curto Prazo (Operacional & Performance):
- [ ] Implementar exportação direta de termos de doação em PDF vetorial via Playwright no módulo de redistribuição.
- [ ] Adicionar filtros de data relativa dinâmicos ("Últimos 7 dias", "Mês atual") nos gráficos analíticos do dashboard.
- [ ] Criar alerta visual na interface quando houver chamados VIP ou com mais de 48h sem movimentação.

### Médio Prazo (Infraestrutura & Integrações):
- [ ] Integração com webhook do Microsoft Teams para envio de relatórios de plantão de TI nos finais de semana.
- [ ] Automatizar auditoria remota periódica de estações de trabalho via WMI/SCCM para detecção proativa de discos com falhas iminentes.
- [ ] Expansão do catálogo de FAQs técnicos com busca semântica vetorial.

