🌐 **Idioma / Language:** [English](README.md) | **Português (PT-BR)**

# 🏛️ Sistema Bancada STI — Ministério Público do Estado de Mato Grosso do Sul (MPMS)

<div align="center">

![Python](https://img.shields.io/badge/Python-3.11-3776AB?style=for-the-badge&logo=python&logoColor=white)
![FastAPI](https://img.shields.io/badge/FastAPI-0.115+-009688?style=for-the-badge&logo=fastapi&logoColor=white)
![Vanilla JS](https://img.shields.io/badge/Vanilla%20JS-ES%20Modules-F7DF1E?style=for-the-badge&logo=javascript&logoColor=black)
![PWA Offline](https://img.shields.io/badge/PWA-Offline--First-5A0FC8?style=for-the-badge&logo=pwa&logoColor=white)
![PostgreSQL](https://img.shields.io/badge/PostgreSQL-15-4169E1?style=for-the-badge&logo=postgresql&logoColor=white)
![Docker](https://img.shields.io/badge/Docker-Compose-2496ED?style=for-the-badge&logo=docker&logoColor=white)
![Playwright](https://img.shields.io/badge/Playwright-Chromium-2EAD33?style=for-the-badge&logo=playwright&logoColor=white)
![spaCy](https://img.shields.io/badge/spaCy-NLP-09A3D5?style=for-the-badge&logo=spacy&logoColor=white)
![Scikit-Learn](https://img.shields.io/badge/Scikit--Learn-LinearSVC-F7931E?style=for-the-badge&logo=scikit-learn&logoColor=white)
![Tests](https://img.shields.io/badge/Testes-100%25%20Passing-brightgreen?style=for-the-badge)
![Security](https://img.shields.io/badge/SecOps-Hardened%20%26%20Audited-blue?style=for-the-badge&logo=shield)

**Plataforma Integrada de Gestão de Suporte Técnico, Esteira de Chamados de TI, Automação Corporativa e Inteligência Artificial.**

[Central de Documentação (Docs)](Docs/README.pt-BR.md) • [Diretrizes de Engenharia (AGENTS.md)](AGENTS.md) • [Guia de Deploy Docker](Docs/guias/instalacao_e_deploy_docker.pt-BR.md)

</div>

---

## 📋 Sumário Executivo

- [1. Visão Geral](#-1-visão-geral)
- [2. Arquitetura do Sistema](#-2-arquitetura-do-sistema)
- [3. Módulos & Funcionalidades](#-3-módulos--funcionalidades)
  - [3.1 Esteira de Chamados & Extração Híbrida (OTRS / CitSmart)](#31-esteira-de-chamados--extração-híbrida-otrs--citsmart)
  - [3.2 Inteligência Artificial & Pipeline Campeão (spaCy + LinearSVC)](#32-inteligência-artificial--pipeline-campeão-spacy--linearsvc)
  - [3.3 Central Telefônica Alcatel-Lucent OXE](#33-central-telefônica-alcatel-lucent-oxe)
  - [3.4 Gestão de Bancada, Doações & Redistribuição](#34-gestão-de-bancada-doações--redistribuição)
  - [3.5 Controle de Garantias & Fiscalização de Contratos SAJ](#35-controle-de-garantias--fiscalização-de-contratos-saj)
  - [3.6 Escala de Plantões, Férias, Viagens & Calendário Geral Outlook](#36-escala-de-plantões-férias-viagens--calendário-geral-outlook)
  - [3.7 Parque de Impressoras & Multifuncionais PaperCut](#37-parque-de-impressoras--multifuncionais-papercut)
  - [3.8 Catálogo de Unidades & Ramais Institucionais](#38-catálogo-de-unidades--ramais-institucionais)
  - [3.9 Active Directory (LDAP) & Organograma Interativo GoJS](#39-active-directory-ldap--organograma-interativo-gojs)
  - [3.10 Inventário SCCM / MECM & Ações Rápidas Remotas](#310-inventário-sccm--mecm--ações-rápidas-remotas)
  - [3.11 Automação Remota PowerShell & Disparador Local `bancada://`](#311-automação-remota-powershell--disparador-local-bancada)
  - [3.12 Notificações Inteligentes WhatsApp (Evolution API)](#312-notificações-inteligentes-whatsapp-evolution-api)
  - [3.13 Motor de Agendamentos Daemon (Cron Scheduler)](#313-motor-de-agendamentos-daemon-cron-scheduler)
  - [3.14 Cofre de Credenciais Criptografado & Configurações](#314-cofre-de-credenciais-criptografado--configurações)
- [4. Estrutura de Diretórios](#-4-estrutura-de-diretórios)
- [5. Como Executar (Docker Compose)](#-5-como-executar-docker-compose)
- [6. Suíte de Testes Automatizados](#-6-suíte-de-testes-automatizados)
- [7. Central de Documentação Técnica](#-7-central-de-documentação-técnica)

---

## 🎯 1. Visão Geral

O **Sistema Bancada STI** foi concebido e arquitetado para atender integralmente às demandas de suporte técnico de primeiro, segundo e terceiro níveis do setor de Tecnologia da Informação do **Ministério Público do Estado de Mato Grosso do Sul (MPMS)**.

A plataforma unifica fontes heterogêneas de dados corporativos (sistemas de chamados legados e modernos, inventários de rede WMI/CIM, centrais telefônicas, servidores de impressão, controladores de domínio Active Directory e planilhas dinâmicas no Microsoft SharePoint/OneDrive) em uma interface unificada, reativa e moderna desenvolvida em **Streamlit**.

---

## 🏛️ 2. Arquitetura do Sistema

O ecossistema opera de forma 100% containerizada via **Docker Compose**, desacoplando aplicação, persistência e mensageria:

```mermaid
graph TD
    subgraph Host_Windows_Linux["Host (Windows / WSL / Linux)"]
        UI["Usuário / Navegador Web<br/>(Porta 8501)"]
        PH["Protocol Handler bancada://<br/>(CmRcViewer, MSTSC, C$, Ping)"]
    end

    subgraph Docker_Compose["Docker Compose Stack"]
        subgraph Web_App["bancada_streamlit_app (Python 3.11)"]
            ST["Interface Streamlit (dashboard.py)"]
            ETR["Orquestrador de Chamados (orquestrador.py)"]
            IA["Motor IA Campeão (LinearSVC + spaCy)"]
            CRON["BancadaCronDaemon (cron_scheduler.py)"]
            SCRAPERS["Scrapers Unificados<br/>(Requests HTTP + Playwright Chromium)"]
        end

        subgraph Database["bancada_postgres_db (PostgreSQL 15)"]
            PG[("PostgreSQL 15 Alpine<br/>(tickets, sccm, cron, ad, cache)")]
        end

        subgraph Evolution["bancada_evolution_api"]
            EVO["Evolution API v1.8+<br/>(WhatsApp Bot & Notificações D-1)"]
        end
    end

    UI --> ST
    ST --> PG
    ETR --> PG
    CRON --> PG
    CRON --> EVO
    SCRAPERS --> ST
    ST -.-> PH
```

### Características Fundamentais:
1. **Camada DAO Híbrida (`src/database/`):** Conexão primária em **PostgreSQL 15** com pool de conexões otimizado, mantendo compatibilidade transparente com **SQLite** local para desenvolvimento isolado ou contingência.
2. **Motor Web Desacoplado & Leve:** Substituição completa do legado Selenium pelo ecossistema moderno **HTTP Requests** (para varreduras ultrarrápidas de OTRS, portarias e SharePoint) e **Playwright Chromium** (para portais dinâmicos com autenticação por sessão e XHR).
3. **Persistência Segura & Live Reload:** Volumes mapeados no Docker para código-fonte (`src/`, `assets/`, `dashboard.py`), banco relacional (`postgres_data`), dados brutos/tratados e cofre criptografado.

---

## 🚀 3. Módulos & Funcionalidades

### 3.1 Esteira de Chamados & Extração Híbrida (OTRS / CitSmart)
- **OTRS Scraper Rápido (`otrs_scraper_fast.py`):** Motor baseado em requisições multithreaded nativas via `requests.Session` e parsing com `BeautifulSoup`. O tempo de coleta dos chamados foi reduzido de **~4 minutos para menos de 10 segundos**.
- **CitSmart Scraper Moderno (`citsmart_scraper.py`):** Automação com Playwright Chromium que realiza a autenticação corporativa, interceptação de rede assíncrona da rota interna `/tb_ticket_queue/list` e fallback via DOM/iframe em milissegundos.
- **Deduplicação & Fechamento Automático:** O sistema detecta chamados encerrados nos portais e atualiza automaticamente o status no banco relacional para `Fechado`, garantindo visibilidade precisa da fila de atendimento ativa.

### 3.2 Inteligência Artificial & Pipeline Campeão (spaCy + LinearSVC)
- **Pré-processamento em Lote com spaCy:** Higienização de texto via `nlp.pipe(batch_size=256, n_process=1, disable=["parser", "ner"])`, normalizando pontuação, stop words e preservando termos técnicos essenciais (como *ssd*, *memoriaram*, *enderecoip*).
- **Enriquecimento Multivariável de Features:** A função `compose_ticket_text` consolida Título, Unidade, Descrição e Comentários para compor o vetor semântico preditivo.
- **Classificador Campeão LinearSVC:**
  ```python
  Pipeline([
      ('tfidf', TfidfVectorizer(ngram_range=(1, 2), max_df=0.7, min_df=1)),
      ('clf', LinearSVC(C=1.0, class_weight='balanced', random_state=42, dual=False))
  ])
  ```
- **Recalibração Mensal via GridSearchCV:** Rotina agendada no Cron Daemon que reavalia múltiplos classificadores (`LinearSVC`, `RandomForest`, `MultinomialNB`, `ComplementNB`) e reajusta hiperparâmetros automaticamente sem intervenção manual.

### 3.3 Central Telefônica Alcatel-Lucent OXE
- **Extração Acelerada via API REST (`oxe_scraper.py`):** Execução via Playwright com chamadas assíncronas `page.evaluate()` diretamente na API interna da central OXE, baixando 1.800+ ramais em menos de 10 segundos.
- **Normalização e Ficha Técnica:** Classificação em tempo real de dispositivos (*Telefone IP Físico*, *Softphone*, *Analógico*, *Virtual*), extração de MAC Addresses, IPs e centro de custos com modal interativo.
- **Detecção de Números Disponíveis & Ranges Oficiais por Unidade:** Identificação automática de ramais não cadastrados dentro das faixas de centena ativas (ex.: `2000–2099`), filtros rápidos na barra lateral, consulta de intervalos personalizados e subaba **Ranges Oficiais por Unidade** cruzada em tempo real com a OXE (ocupação, cadastrados, primeiro número livre e exportação em Excel).

### 3.4 Gestão de Bancada, Doações & Redistribuição
- **Inventário de Movimentações:** Controle de ativos de hardware destinados a baixa, descarte sustentável, doação a entidades parceiras ou redistribuição entre promotorias.
- **Gerador de Relatórios e Termos:** Geração com 1 clique de despachos técnicos e tabelas estilizadas em HTML (Zebra Striping) prontas para inserção em processos administrativos do SEI/SAJ.

### 3.5 Controle de Garantias & Fiscalização de Contratos SAJ
- **Downloader Híbrido SharePoint (`sharepoint_downloader.py`):** Download HTTP autenticado ultrarrápido com reaproveitamento de cookies da sessão do Office 365 e contingência automática via Playwright Chromium.
- **Resolução Inteligente de Caminhos:** Cascata de prioridade unificada (`system_settings` no BD ➔ `.env` ➔ padrão seguro), evitando corrupção de URLs e garantindo cache local em `uploads/`.

### 3.6 Escala de Plantões, Férias, Viagens & Calendário Geral Outlook
- **Calendário Geral Unificado (FullCalendar v6):** Visão corporativa unificada agregando plantões matutinos (PGJ), plantões semanais (SIMP), viagens técnicas, portarias de férias/fiscais e garantias.
- **Assinatura Universal Outlook (RFC 5545 iCalendar):**
  - Exportação direta de arquivo `.ics` com 1 clique.
  - Publicação de rota estática para inscrição na web (`https://.../app/static/calendario.ics`), permitindo sincronização automática no Outlook Desktop, Web e Mobile sem duplicidade de eventos (UIDs persistentes).

### 3.7 Parque de Impressoras & Multifuncionais PaperCut
- **Coleta Automatizada (`papercut_scraper.py`):** Playwright Chromium headless que efetua login seguro no PaperCut MF e exporta relatórios CSV via eventos nativos de download (`page.expect_download`).
- **Unificação 360° & Diagnóstico de Rede:** Fusão inteligente de filas de impressão e dispositivos físicos, com botão de teste de conectividade ICMP (Ping) em tempo real integrado no modal do equipamento.

### 3.8 Catálogo de Unidades & Ramais Institucionais
- **Extrator de Ramais em PDF (`ramais_scraper.py` + `pdfplumber`):** Download dos PDFs de telefonia da Intranet e extração tabular de setores, membros e ramais da Capital e do Interior.
- **Web Scraping de Unidades (`unidades_scraper.py`):** Varredura leve em ~280 páginas institucionais com `requests` e `BeautifulSoup`, identificando endereços físicos e comarcas.

### 3.9 Active Directory (LDAP) & Organograma Interativo GoJS
- **Integração Nativa Python (`ldap3`):** Conexão LDAPv3 sobre portas 389/636 (LDAPS) com suporte completo a Linux, WSL e Docker (livre de dependências COM/pywin32).
- **Organograma Dinâmico GoJS:** Visualização em árvore hierárquica das Unidades Organizacionais (OUs), detalhando quantitativo de servidores, computadores e fichas cadastrais completas com crachá RFID PaperCut (`pager`).

### 3.10 Inventário SCCM / MECM & Ações Rápidas Remotas
- **Conformidade de Hardware & Software:** Catálogo de 2.800+ estações e servidores com fabricante, modelo, versão do Windows, último logon, IPs e versões de agentes SCCM.
- **Atalhos Operacionais com 1 Clique (`bancada://`):**
  - 🎮 **CmRcViewer:** Inicia a assistência remota oficial do SCCM.
  - 🖥️ **RDP (MSTSC):** Conexão por Área de Trabalho Remota.
  - 📂 **Explorer C$:** Abertura direta do compartilhamento de rede `\\hostname\c$`.
  - ⚡ **Ping ICMP:** Diagnóstico de rede em janela de console.

### 3.11 Automação Remota PowerShell & Disparador Local `bancada://`
- **Scripts de Manutenção (`src/scripts_powershell/`):**
  - *Analisador de Dispositivos*: Coleta profunda de hardware, BIOS, discos, drivers e software via CIM/WSMan, gerando relatórios ricos em HTML interativo, PDF e Excel.
  - *Limpeza & Manutenção Remota*: Purga de temporários, Prefetch, Lixeira, Windows.old e otimização de disco.
  - *Purga de Perfis Inativos*: Remoção remota de contas órfãs em `C:\Users`.
- **Compatibilidade Rigorosa:** Todos os scripts `.ps1` utilizam codificação **UTF-8 com BOM** (`utf-8-sig`) e suporte a PowerShell 7+ (`pwsh`) e Windows PowerShell 5.1 legado.

### 3.12 Notificações Inteligentes WhatsApp (Evolution API)
- **Container Dedicado Evolution API:** Conectado ao PostgreSQL com pareamento via QR Code diretamente na interface web do Streamlit.
- **Disparos Automáticos D-1 às 12:00:** Lembretes proativos em dias úteis para plantonistas, itinerários de viagens técnicas e novas portarias de membros da equipe.

### 3.13 Motor de Agendamentos Daemon (Cron Scheduler)
- **Thread Daemon Nativa (`BancadaCronDaemon`):** Opera em segundo plano no contêiner web independente de sessões abertas no navegador.
- **14 Rotinas Desacopladas:** Sincronização periódica de chamados, planilhas do SharePoint, plantões SIMP/PGJ, WhatsApp, portarias e inventários com travas atômicas (`.lock`) e log de auditoria.

### 3.14 Cofre de Credenciais Criptografado & Hardening SecOps
- **Criptografia Simétrica Fernet (AES-128-CBC + HMAC-SHA256):** Senhas corporativas salvas no banco com derivação de chave de máquina via PBKDF2HMAC.
- **Arquitetura Fail-Closed & Isolamento 127.0.0.1:** Binds estritamente restritos a localhost para PostgreSQL e Evolution API; bloqueio mandatório caso credenciais essenciais estejam omitidas.
- **Proteção Anti-Brute-Force & Rate Limiting:** Cooldown e bloqueio temporário (lockout de 5 min) automático após 5 tentativas incorretas consecutivas no login e no cofre.
- **Mitigação Rigorosa de Injeções (Command/LDAP/WQL/Path Traversal):** Whitelist regex em hostnames e argumentos subprocess, sanitização RFC 4515 no LDAP e streaming seguro de arquivos com teto de 100 MB contra DoS/Zip-Bomb.
- **Fallback Transparente e Seguro:** Na ausência de chave ou troca de ambiente, o sistema evita falhas fatais e recorre automaticamente ao Keyring do sistema ou variáveis `.env` com permissão estrita `0600`.

---

## 📂 4. Estrutura de Diretórios

```text
automacao-chamados-sti/
├── 00-iniciar.cmd                    # Lançador rápido Windows para Docker
├── 00-iniciar.sh                     # Lançador principal Linux / WSL (Docker Compose + Menu)
├── AGENTS.md                         # Diretrizes universais de engenharia e ciclo de desenvolvimento
├── Dockerfile                        # Imagem Python 3.11-slim com uv (Rust), Playwright Chromium e spaCy
├── docker-compose.yml                # Orquestração: Streamlit (8501), API (8510), PostgreSQL (5432) e Evolution API (8080)
├── dashboard.py                      # Ponto de entrada do dashboard web Streamlit
├── init.py                           # Entrypoint do contêiner (inicia Cron Daemon e Streamlit)
├── orquestrador.py                   # Pipeline ETL de chamados (Scrapers -> NLP -> IA -> BD)
├── .python-version                   # Versão Python travada (3.11) para o uv
├── pyproject.toml                    # Manifesto PEP 621 de dependências diretas e configuração [tool.uv]
├── uv.lock                           # Lockfile determinístico gerado pelo uv
├── sistema-bancada.desktop           # Atalho para o menu de aplicativos desktop do Linux
│
├── Docs/                             # 📚 Central Unificada de Documentação Técnica
│   ├── README.md                     # Índice mestre de documentação com hyperlinks
│   ├── arquitetura/                  # Decisões de arquitetura, banco híbrido, segurança e IA
│   ├── guias/                        # Manuais operacionais (Docker, esteira, bancada, utilitários)
│   ├── testes/                       # Estrutura de testes, runner mestre e mocks universais
│   └── issues/                       # Backlog oficial, marcos entregues e roadmap do projeto
│
├── assets/                           # Identidade visual, favicons e estilos CSS customizados
├── data/                             # Diretório centralizado de dados (volume Docker ./data:/app/data)
│   ├── 01 - Dados Brutos/            # Arquivos brutos baixados pelos robôs e scrapers
│   ├── 02 - Dados tratados/          # Dados intermediários normalizados
│   ├── 03 - Dados prontos/           # Bases prontas e consolidadas
│   ├── calendario.ics                # Calendário consolidado gerado automaticamente
│   └── chamados.db                   # Opcional: criado sob demanda apenas se DB_TYPE=sqlite
├── debug_logs/                       # Logs segmentados por módulo e rotação periódica
├── models/                           # Modelos de Machine Learning e classificadores (.joblib)
├── uploads/                          # Diretório de cache local seguro de planilhas e mídias
│
├── src/
│   ├── auth.py                       # Autenticação RBAC, rate limiting e tokens assinados
│   ├── config.py                     # Configurações centralizadas, logging e resolução de planilhas
│   ├── crypto_utils.py               # Criptografia Fernet (AES-128) com fallback transparente
│   ├── preprocess_chamados.py        # Higienização e consolidação dos chamados OTRS/CitSmart
│   ├── preprocess_oxe.py             # Normalização dos dados brutos da Central OXE
│   ├── salvar_senha.py               # Assistente CLI de armazenamento de credenciais no cofre
│   ├── tag_classifier.py             # Pipeline de IA: spaCy batch, LinearSVC campeão e --tune (GridSearchCV)
│   ├── terminal.py                   # Formatação ANSI e saída bufferless no console
│   │
│   ├── api/                          # API REST ASGI isolada (FastAPI + Uvicorn + Pydantic v2) + shell PWA (`web/`)
│   │   ├── app.py                    # Rotas /health, /openapi.json, /docs e /api/v1/*
│   │   ├── security.py               # Autenticação Fail-Closed (X-API-Key/Bearer) e Rate Limiter
│   │   ├── schemas.py                # Modelos Pydantic v2 para leitura e mutação
│   │   ├── service.py                # Consultas e mutações parametrizadas (PostgreSQL/SQLite)
│   │   └── openapi.py                # Especificação OpenAPI 3.0.3 e Swagger UI
│   │
│   ├── components/                   # Componentes visuais reutilizáveis Streamlit (7 módulos)
│   │   ├── calendar.py               # FullCalendar v6 interativo
│   │   ├── dmp_patrimonio_report.py  # Cruzamento multi-origem de patrimônios e relatório DMP
│   │   ├── header.py                 # Cabeçalho, autenticação e navegação global
│   │   ├── metric_cards.py           # Cards de KPIs estilizados
│   │   ├── pagination.py             # Paginação determinística de tabelas e listas
│   │   ├── status_banner.py          # Banners de status e expander persistente de logs
│   │   └── subtabs.py                # Navegação interna por subabas
│   │
│   ├── database/                     # Camada DAO relacional híbrida (PostgreSQL / SQLite — 22 módulos)
│   │   ├── bootstrap.py              # Inicialização automática e idempotente de tabelas/seeds/índices
│   │   ├── connection.py             # Gerenciador de conexão com pool (get_connection)
│   │   ├── tickets_db.py             # Persistência e consultas de chamados
│   │   ├── cron_db.py                # Gestão de 18 agendamentos padrão e logs do Cron Daemon
│   │   ├── sccm_db.py                # Dados de ativos e inventário do SCCM
│   │   ├── ad_db.py                  # Cache de Unidades Organizacionais e contas do Active Directory
│   │   ├── central_db.py             # Inventário técnico da Central Telefônica OXE
│   │   ├── donations_db.py           # Doações, baixas incrementais e entregas_dmp
│   │   ├── settings_db.py            # Configurações dinâmicas do sistema persistidas no banco
│   │   └── ...                       # Demais módulos DAO (plantoes, ramais, unidades, impressoras, garantia, fiscalizacao, ferias, viagens, events, map, notifications, senhas, whatsapp)
│   │
│   ├── scrapers/                     # Motores de coleta web unificados (Requests + Playwright)
│   │   ├── otrs_scraper_fast.py      # Coletor HTTP veloz via requests + BeautifulSoup com retry
│   │   ├── otrs_scraper.py           # Referência histórica do coletor OTRS
│   │   ├── citsmart_scraper.py       # Coletor automatizado via Playwright Chromium (fila + comentários)
│   │   ├── sharepoint_downloader.py  # Downloader híbrido ultrarrápido (HTTP cache + Playwright)
│   │   ├── papercut_scraper.py       # Coletor de impressoras via Playwright nativo
│   │   ├── oxe_scraper.py            # Coletor de ramais OXE via Playwright + API REST
│   │   ├── plantoes_scraper.py       # Raspador de plantões SIMP e matutino
│   │   ├── ramais_scraper.py         # Extrator de PDFs de ramais com pdfplumber
│   │   ├── unidades_scraper.py       # Coletor de promotorias do portal institucional
│   │   └── faq_scraper.py            # Coletor da base de FAQs/manuais do SharePoint
│   │
│   ├── services/                     # Serviços corporativos e daemons de segundo plano
│   │   ├── cron_scheduler.py         # BancadaCronDaemon com execução autônoma e locks por domínio
│   │   ├── ticket_enrichment.py      # Enriquecimento em cascata (sAMAccountName, IP, Hostname, datas BR)
│   │   ├── faq_markdown.py           # Leitura, deduplicação, mídias e exportação HTML standalone de FAQs .md
│   │   ├── ad_ldap_service.py        # Autenticação e sincronização Active Directory (LDAPv3)
│   │   ├── sccm_service.py           # Integração WMI/CIM e importação de inventário SCCM
│   │   ├── ics_export.py             # Exportação e publicação de calendário RFC 5545 (.ics)
│   │   ├── evolution_client.py       # Cliente fail-closed da Evolution API para WhatsApp
│   │   └── member_matcher.py         # Correspondência de membros da equipe da Bancada STI
│   │
│   ├── syncs/                        # Workers assíncronos das rotinas de sincronização (11 módulos)
│   ├── tabs/                         # 20 abas funcionais modulares da interface Streamlit
│   ├── protocol_handler/             # Disparador Windows bancada:// (bancada-launcher.ps1 + .reg/.cmd)
│   └── scripts_powershell/           # Automações remotas em PowerShell (UTF-8 com BOM)
│
├── tests/                            # Suíte unificada de testes automatizados
│   ├── run_all.py                    # Runner mestre de validação com relatório ANSI
│   ├── test_helpers.py               # Mocks universais para execução isolada/portátil
│   ├── unit/                         # Testes unitários (BD, IA campeã, crypto, API, OXE, FAQ Markdown, etc.)
│   ├── integration/                  # Testes de integração (ICS, Docker, .env e barreira Docs as Code)
│   ├── components/                   # Testes de abas, caches e componentes Streamlit
│   ├── scripts/                      # Testes de integridade de scripts PowerShell e deploy
│   └── services/                     # Testes dos workers de serviço (Cron Daemon, SCCM, WhatsApp)
│
└── util/
    ├── arquivos/                     # Conversor PDF -> PNG (converter_pdf.py)
    ├── deploy/                       # Migração inicial WSL -> WSL (migrar_para_producao.sh)
    ├── diagnosticos/                 # Diagnósticos de datas e JSON FullCalendar
    ├── limpeza_banco/                # Expurgo de chamados automáticos, impressoras, plantões e NaN
    ├── migracoes/                    # Migrações SQLite -> PostgreSQL, datas ISO e unidades manuais
    ├── rede_firewall/                # Automação de portproxy/firewall Windows para WSL2
    ├── comparar_scrapers.py          # Benchmark comparativo OTRS Fast vs legado
    ├── comparar_sharepoint_downloaders.py # Benchmark do downloader híbrido SharePoint
    └── schema_sqlite.sql             # Schema de referência SQLite
```

---

## 📦 5. Como Executar (Docker Compose)

O sistema foi desenhado para operação **100% conteinerizada**, com containers isolados para a interface (`bancada_streamlit_app`), API REST de integração (`bancada_api_server` na porta `8510`, com `/docs` OpenAPI e autenticação *fail-closed* via `X-API-Key`), banco (`bancada_postgres_db`) e mensageria (`bancada_evolution_api`).

> Consulte [Docs/arquitetura/api_rest_integracao.md](Docs/arquitetura/api_rest_integracao.pt-BR.md) para detalhes da API REST e integração com o **AmbientesHub** (`C:\AmbientesVirtuais`).

### 🐧 No Linux / WSL (Ubuntu):

1. **Clone o repositório:**
   ```bash
   git clone https://github.com/rezendepauloh/automacao-chamados-sti.git
   cd automacao-chamados-sti
   ```

2. **Configure o ambiente:**
   ```bash
   cp .env.example .env
   chmod +x 00-iniciar.sh
   ```

3. **Inicie o sistema com o assistente interativo:**
   ```bash
   ./00-iniciar.sh
   ```

4. **Atalhos e Flags CLI (`00-iniciar.sh` e `src/tag_classifier.py`):**
   - `./00-iniciar.sh --start` (ou `-s`) : Inicia o Sistema Bancada (Dashboard Streamlit + stack Docker).
   - `./00-iniciar.sh --build` (ou `-b`) : Reconstrói a imagem `web` e inicia o sistema.
   - `./00-iniciar.sh --config-senhas` (ou `--senhas`, `-p`) : Abre o configurador interativo de senhas no cofre.
   - `./00-iniciar.sh --orquestrador` (ou `-o`) : Executa a esteira de coleta e classificação de chamados (`orquestrador.py`).
   - `./00-iniciar.sh --rebuild` (ou `-r`) : Força a reconstrução limpa das imagens Docker (`--no-cache`).
   - `./00-iniciar.sh --down` (ou `--stop`, `-d`) : Encerra os contêineres preservando os volumes.
   - `./00-iniciar.sh --tests` (ou `--test`, `-t`) : Executa a suíte completa de testes automatizados (`tests/run_all.py`).
   - `./00-iniciar.sh --deploy` (ou `-dp`) : Sincroniza alterações de código via SSH/`rsync` para a máquina WSL de produção e atualiza os containers `web` e `api` sem sobrescrever `.env`, `.secret.key` ou dados.
   - `./00-iniciar.sh --help` (ou `-h`) : Exibe a ajuda completa das opções CLI.
   - `docker exec bancada_streamlit_app python src/tag_classifier.py --tune` : Executa a recalibração profunda da IA via `GridSearchCV`.
   - `./util/deploy/migrar_para_producao.sh` : Executa a migração inicial completa (código, segredos, dados e volumes Docker) para uma nova máquina WSL de produção.

---

### 🪟 No Windows:

Basta dar um duplo clique em **`00-iniciar.cmd`** na raiz do projeto. O script inicializa automaticamente os contêineres Docker através do WSL e exibe o painel de status no terminal.

---

### 🐳 Comandos Manuais Docker Compose:

```bash
# Subir toda a stack em segundo plano
docker compose up -d

# Visualizar logs em tempo real do Streamlit
docker compose logs -f web

# Visualizar logs em tempo real da API REST
docker compose logs -f api

# Recarregar apenas a aplicação após alterações
docker compose restart web

# Parar os serviços preservando os dados dos volumes
docker compose down
```

### ⚡ Gestão de Dependências e Execução Local com `uv` (Rust):

O projeto gerencia dependências de forma determinística com **`uv`** (`pyproject.toml` + `uv.lock` + `.python-version`), usado nativamente no `Dockerfile` (instalando em `/opt/venv` com cache BuildKit e suporte a TLS corporativo) e disponível para execução/testes fora do Docker:

```bash
# Sincronizar ambiente local Python 3.11 idêntico ao container
uv sync --frozen

# Adicionar ou atualizar dependências no pyproject.toml e uv.lock
uv add <pacote>
```

---

## 🧪 6. Suíte de Testes Automatizados

O repositório conta com uma política de integridade contínua (incluindo barreira automática **"Docs as Code"** em `tests/integration/test_docs_as_code.py`): **qualquer modificação exige 100% de sucesso na suíte de testes (0 falhas, 0 erros)**.

Para rodar todos os testes dentro do contêiner Docker (ou localmente via `uv` / modo portátil em CI/sandbox):

```bash
docker exec bancada_streamlit_app python tests/run_all.py
# Ou fora do Docker com ambiente completo via uv:
uv run --frozen python tests/run_all.py
# Ou modo portátil apenas com stdlib + mocks:
python3 tests/run_all.py
```

---

## 📚 7. Central de Documentação Técnica

Para guias detalhados, especificações de engenharia e manuais passo a passo, explore a documentação na pasta **[`Docs/`](Docs/README.pt-BR.md)**:

### 🏛️ Arquitetura (`Docs/arquitetura/`)
- [Dossiê de Contexto Global da Arquitetura](Docs/arquitetura/dossie_arquitetura_sistema.pt-BR.md)
- [Modelagem do Banco de Dados Híbrido (PostgreSQL & SQLite)](Docs/arquitetura/modelagem_banco_de_dados_hibrido.pt-BR.md)
- [Pipeline de Inteligência Artificial e Classificação de TAGs](Docs/arquitetura/pipeline_ia_classificacao_tags.pt-BR.md)
- [Enriquecimento de Chamados, Serviços Corporativos e Notificações](Docs/arquitetura/enriquecimento_chamados_e_notificacoes.pt-BR.md)
- [Segurança, Criptografia e Cofre de Credenciais](Docs/arquitetura/seguranca_criptografia_e_cofre.pt-BR.md)
- [Automação Remota, PowerShell e Integração SCCM/WMI](Docs/arquitetura/automacao_remota_powershell_e_wmi.pt-BR.md)
- [API REST de Integração (`src/api/`)](Docs/arquitetura/api_rest_integracao.pt-BR.md)
- [Plano de Migração: FastAPI + PWA Offline (Vanilla JS)](Docs/arquitetura/plano_migracao_fastapi_pwa.pt-BR.md)

### 📖 Guias Operacionais (`Docs/guias/`)
- [Instalação, Deploy Docker e WSL → WSL](Docs/guias/instalacao_e_deploy_docker.pt-BR.md)
- [Esteira de Chamados e Motores de Scraping](Docs/guias/esteira_chamados_e_scrapers.pt-BR.md)
- [Gestão de Bancada, Redistribuição, Entregas DMP e Termos](Docs/guias/gestao_bancada_redistribuicao_termos.pt-BR.md)
- [Agendador de Tarefas em Segundo Plano (BancadaCronDaemon)](Docs/guias/agendador_cron_daemon_e_tarefas.pt-BR.md)
- [Central Telefônica Alcatel-Lucent OXE e Catálogo de Ramais](Docs/guias/central_telefonica_oxe_e_ramais.pt-BR.md)
- [Manuais em Markdown, Base de FAQs e Exportação HTML](Docs/guias/manuais_markdown_e_faqs.pt-BR.md)
- [Manutenção e Limpeza do Banco de Dados](Docs/guias/manutencao_e_limpeza_banco.pt-BR.md)
- [Migração de Dados e Correção de Datas](Docs/guias/migracao_dados_e_correcao_datas.pt-BR.md)
- [Utilitários, Conversão de Arquivos, Validações e Benchmarks](Docs/guias/conversao_arquivos_e_validacao.pt-BR.md)

### 🧪 Testes, Governança & Roadmap (`Docs/testes/`, `Docs/issues/`)
- [Guia da Suíte de Testes Automatizados e Barreira Docs as Code](Docs/testes/suite_de_testes_automatizados.pt-BR.md)
- [Backlog, Histórico de Entregas e Roadmap](Docs/issues/backlog_e_historico_de_issues.pt-BR.md)
- [Histórico de Sprints Legadas (#1 a #12)](Docs/issues/historico_sprints_legadas.pt-BR.md)
- [Diretrizes de Engenharia e Definition of Done (`AGENTS.md`)](AGENTS.md)

---

<div align="center">
Desenvolvido para o <b>Setor de Tecnologia da Informação — MPMS</b>.<br/>
<i>Promovendo eficiência, estabilidade e inteligência nas rotinas de TI.</i>
</div>
