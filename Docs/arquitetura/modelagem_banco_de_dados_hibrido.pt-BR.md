🌐 **Idioma / Language:** [English](modelagem_banco_de_dados_hibrido.md) | **Português (PT-BR)**

# Modelagem do Banco de Dados Híbrido (PostgreSQL & SQLite)

> **Módulo:** `src/database/`  
> **Gerenciador de Conexão:** [`src/database/connection.py`](../../src/database/connection.py) | [`src/database/bootstrap.py`](../../src/database/bootstrap.py)

<!-- doc-ref: src/database/connection.py::get_connection -->
<!-- doc-ref: src/database/connection.py::ensure_database_indexes -->
<!-- doc-ref: src/database/connection.py::save_dataframe_to_db -->
<!-- doc-ref: src/database/bootstrap.py::initialize_database -->
<!-- doc-ref: src/database/tickets_db.py::save_tickets_to_db -->
<!-- doc-ref: src/database/cron_db.py::setup_cron_tables -->

---

## 🎯 1. Filosofia da Camada DAO Híbrida

O Sistema Bancada STI adota uma arquitetura de banco de dados híbrida para conciliar robustez de nível empresarial com facilidade de desenvolvimento local:

1. **PostgreSQL 15 (Padrão em Produção/Docker):**
   - Roda no contêiner dedicado `bancada_postgres_db`.
   - Utiliza pool de conexões gerenciado via `psycopg2.pool.SimpleConnectionPool` para alta concorrência sem estouro de conexões.
   - Suporta concorrência real entre o dashboard Streamlit, a API REST, o Cron Daemon e o Orquestrador.
2. **SQLite 3 (Fallback & Contingência Local):**
   - Arquivo `data/chamados.db`, criado automaticamente sob demanda apenas quando `DB_TYPE=sqlite`.
   - Utilizado de forma transparente caso o PostgreSQL esteja inacessível ou se `DB_TYPE=sqlite` for explicitamente configurado no `.env`.
   - O schema de referência SQLite encontra-se versionado em [`util/schema_sqlite.sql`](../../util/schema_sqlite.sql).

> **Bootstrap Automático em Novas Instalações:** Na inicialização do contêiner (`init.py`), a função `initialize_database()` (`src/database/bootstrap.py`) aguarda o PostgreSQL ficar saudável e cria de forma idempotente todas as tabelas do sistema, configurações padrão (`.env`), agendamentos de cron e índices de performance.

---

## 🏛️ 2. Gerenciamento de Conexão (`connection.py`)

A função mestre `get_connection()` encapsula o ciclo de vida da conexão híbrida (PostgreSQL via pool ou SQLite fallback):

```python
from src.database.connection import get_connection

conn = get_connection()
cur = conn.cursor()
cur.execute("SELECT count(*) FROM chamados")
total = cur.fetchone()[0]
conn.close()
```

### Configurações de Ambiente (`.env`):
- `DB_TYPE`: `postgres` (padrão) ou `sqlite`.
- `POSTGRES_HOST`: `db` (dentro da rede Docker Compose) ou `localhost`.
- `POSTGRES_PORT`: `5432`.
- `POSTGRES_DB`: `chamados`.
- `POSTGRES_USER`: `bancada_user`.
- `POSTGRES_PASSWORD`: Senha forte configurada no `.env` (*fail-closed*).

---

## 📊 3. Catálogo de Módulos DAO (`src/database/`) e Principais Tabelas

O banco gerencia mais de 35 tabelas relacionais organizadas por domínio de negócio em 22 módulos DAO:

| Módulo DAO | Tabelas / Responsabilidade |
| :--- | :--- |
| `connection.py` / `bootstrap.py` | Pool PostgreSQL, fallback SQLite, `ensure_database_indexes()` e bootstrap automático (`initialize_database`) |
| `tickets_db.py` | Tabela central `chamados`, comentários, fechamento automático e enriquecimento de dispositivos |
| `cron_db.py` | `cron_schedules` (18 tarefas padrão) e `cron_logs` (auditoria de execuções) |
| `ad_db.py` | Cache do Active Directory (`ad_cache_ous`, `ad_cache_users`, `ad_cache_computers`, `ad_cache_groups`) |
| `sccm_db.py` | Inventário SCCM/MECM (`sccm_cache_devices`, `sccm_cache_users`, `sccm_cache_collections`) |
| `donations_db.py` | Doações, baixas, redistribuição (`donations`, sincronização incremental) e `entregas_dmp` |
| `central_db.py` | Inventário técnico da Central Telefônica Alcatel-Lucent OXE (`central_telefonica`) |
| `ramais_db.py` | Catálogo institucional de ramais MPMS (`ramais_mpms`) e configurações de telefonia |
| `unidades_db.py` | Catálogo de comarcas, promotorias e `unidades_manuais` |
| `impressoras_db.py` | Parque unificado 360° de impressoras e MFDs PaperCut (`impressoras`) |
| `plantoes_db.py` | Escalas de plantão matutino (`plantoes_matutino`) e semanal SIMP (`plantoes_semanal`) |
| `ferias_db.py` / `viagens_db.py` | Previsão de férias/licenças (`ferias`) e viagens técnicas da equipe (`viagens`) |
| `garantia_db.py` | Controle de contratos e chamados de garantia de hardware (`garantias`) |
| `fiscalizacao_db.py` | Contratos e portarias de fiscalização SAJ/TI (`fiscalizacao`) |
| `events_db.py` | Eventos manuais do Calendário Geral (`eventos_manuais`) |
| `map_db.py` | Coordenadas geográficas e rotas intermunicipais (`mapa_comarcas`, `mapa_rotas`) |
| `notifications_db.py` | Central de notificações internas com deduplicação (`notifications`) |
| `whatsapp_db.py` | Logs e histórico de envios WhatsApp / Evolution API (`whatsapp_logs`) |
| `senhas_db.py` | Cofre corporativo de senhas cifradas via Fernet (`senhas_sistemas`) |
| `settings_db.py` | Chave/valor de parâmetros dinâmicos e URLs SharePoint (`system_settings`) |

---

## ⚡ 4. Índices de Otimização de Performance

A função `ensure_database_indexes()` em `src/database/connection.py` valida e garante índices essenciais em tempo de inicialização:

```sql
CREATE INDEX IF NOT EXISTS idx_chamados_tag ON chamados (tag);
CREATE INDEX IF NOT EXISTS idx_chamados_estado ON chamados (estado);
CREATE INDEX IF NOT EXISTS idx_chamados_data_criacao ON chamados (data_criacao);
CREATE INDEX IF NOT EXISTS idx_chamados_sistema_origem ON chamados (sistema_origem);
CREATE INDEX IF NOT EXISTS idx_chamados_cidade_predio ON chamados (cidade_predio);
```

---

## 🔄 5. Scripts de Migração (`util/migracoes/`)

Para mover bases e atualizar schemas com segurança:
- `util/migracoes/migrar_sqlite_para_postgres.py`: Migrador universal que lê todas as tabelas do `data/chamados.db` SQLite e insere em lote no PostgreSQL com reconstrução de sequências e índices.
- `util/migracoes/fix_db_dates.py` e `util/migracoes/fix_db_invert_dates.py`: Reparam datas legadas no formato brasileiro ou com dia/mês invertidos.
- `util/migracoes/migrate_manual_entries.py`: Migra dados estáticos de código para a tabela relacional `unidades_manuais`.

