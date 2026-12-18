🌐 **Language / Idioma:** **English** | [Português (PT-BR)](modelagem_banco_de_dados_hibrido.pt-BR.md)

# Hybrid Database Modeling (PostgreSQL & SQLite)

> **Module:** `src/database/`  
> **Connection Manager:** [`src/database/connection.py`](../../src/database/connection.py) | [`src/database/bootstrap.py`](../../src/database/bootstrap.py)

<!-- doc-ref: src/database/connection.py::get_connection -->
<!-- doc-ref: src/database/connection.py::ensure_database_indexes -->
<!-- doc-ref: src/database/connection.py::save_dataframe_to_db -->
<!-- doc-ref: src/database/bootstrap.py::initialize_database -->
<!-- doc-ref: src/database/tickets_db.py::save_tickets_to_db -->
<!-- doc-ref: src/database/cron_db.py::setup_cron_tables -->

---

## 🎯 1. Hybrid DAO Layer Philosophy

The Bancada STI System adopts a hybrid database architecture to combine enterprise-grade robustness with ease of local development:

1. **PostgreSQL 15 (Default in Production/Docker):**
   - Runs in the dedicated `bancada_postgres_db` container.
   - Uses a managed connection pool via `psycopg2.pool.SimpleConnectionPool` for high concurrency without connection exhaustion.
   - Supports true concurrency between the Streamlit dashboard, REST API, Cron Daemon, and Orchestrator.
2. **SQLite 3 (Fallback & Local Contingency):**
   - File `data/chamados.db`, automatically created on demand only when `DB_TYPE=sqlite`.
   - Used transparently if PostgreSQL is unreachable or if `DB_TYPE=sqlite` is explicitly configured in `.env`.
   - The SQLite reference schema is versioned in [`util/schema_sqlite.sql`](../../util/schema_sqlite.sql).

> **Automatic Bootstrap on Fresh Installations:** On container startup (`init.py`), the `initialize_database()` function (`src/database/bootstrap.py`) waits for PostgreSQL to become healthy and idempotently creates all system tables, default settings (`.env`), cron schedules, and performance indexes.

---

## 🏛️ 2. Connection Management (`connection.py`)

The master function `get_connection()` encapsulates the hybrid connection lifecycle (PostgreSQL via pool or SQLite fallback):

```python
from src.database.connection import get_connection

conn = get_connection()
cur = conn.cursor()
cur.execute("SELECT count(*) FROM chamados")
total = cur.fetchone()[0]
conn.close()
```

### Environment Settings (`.env`):
- `DB_TYPE`: `postgres` (default) or `sqlite`.
- `POSTGRES_HOST`: `db` (inside the Docker Compose network) or `localhost`.
- `POSTGRES_PORT`: `5432`.
- `POSTGRES_DB`: `chamados`.
- `POSTGRES_USER`: `bancada_user`.
- `POSTGRES_PASSWORD`: Strong password configured in `.env` (*fail-closed*).

---

## 📊 3. DAO Module Catalog (`src/database/`) and Main Tables

The database manages over 35 relational tables organized by business domain across 22 DAO modules:

| DAO Module | Tables / Responsibility |
| :--- | :--- |
| `connection.py` / `bootstrap.py` | PostgreSQL pool, SQLite fallback, `ensure_database_indexes()`, and automatic bootstrap (`initialize_database`) |
| `tickets_db.py` | Central `chamados` table, comments, automatic closing, and device enrichment |
| `cron_db.py` | `cron_schedules` (18 default tasks) and `cron_logs` (execution audit) |
| `ad_db.py` | Active Directory cache (`ad_cache_ous`, `ad_cache_users`, `ad_cache_computers`, `ad_cache_groups`) |
| `sccm_db.py` | SCCM/MECM inventory (`sccm_cache_devices`, `sccm_cache_users`, `sccm_cache_collections`) |
| `donations_db.py` | Donations, write-offs, redistribution (`donations`, incremental sync), and `entregas_dmp` |
| `central_db.py` | Technical inventory of the Alcatel-Lucent OXE PBX (`central_telefonica`) |
| `ramais_db.py` | Institutional MPMS extensions catalog (`ramais_mpms`) and telephony settings |
| `unidades_db.py` | Districts, prosecutor's offices catalog, and `unidades_manuais` |
| `impressoras_db.py` | Unified 360° fleet of printers and PaperCut MFDs (`impressoras`) |
| `plantoes_db.py` | Morning on-call (`plantoes_matutino`) and weekly SIMP on-call (`plantoes_semanal`) schedules |
| `ferias_db.py` / `viagens_db.py` | Vacation/leave forecasts (`ferias`) and team technical travel (`viagens`) |
| `garantia_db.py` | Hardware warranty contracts and tickets control (`garantias`) |
| `fiscalizacao_db.py` | SAJ/IT inspection contracts and ordinances (`fiscalizacao`) |
| `events_db.py` | Manual events for the General Calendar (`eventos_manuais`) |
| `map_db.py` | Geographic coordinates and inter-municipal routes (`mapa_comarcas`, `mapa_rotas`) |
| `notifications_db.py` | Internal notification center with deduplication (`notifications`) |
| `whatsapp_db.py` | WhatsApp / Evolution API dispatch logs and history (`whatsapp_logs`) |
| `senhas_db.py` | Corporate vault of Fernet-encrypted passwords (`senhas_sistemas`) |
| `settings_db.py` | Key/value store for dynamic parameters and SharePoint URLs (`system_settings`) |

---

## ⚡ 4. Performance Optimization Indexes

The `ensure_database_indexes()` function in `src/database/connection.py` validates and ensures essential indexes at startup:

```sql
CREATE INDEX IF NOT EXISTS idx_chamados_tag ON chamados (tag);
CREATE INDEX IF NOT EXISTS idx_chamados_estado ON chamados (estado);
CREATE INDEX IF NOT EXISTS idx_chamados_data_criacao ON chamados (data_criacao);
CREATE INDEX IF NOT EXISTS idx_chamados_sistema_origem ON chamados (sistema_origem);
CREATE INDEX IF NOT EXISTS idx_chamados_cidade_predio ON chamados (cidade_predio);
```

---

## 🔄 5. Migration Scripts (`util/migracoes/`)

To safely move databases and update schemas:
- `util/migracoes/migrar_sqlite_para_postgres.py`: Universal migrator that reads all tables from SQLite `data/chamados.db` and batch-inserts them into PostgreSQL while rebuilding sequences and indexes.
- `util/migracoes/fix_db_dates.py` and `util/migracoes/fix_db_invert_dates.py`: Repair legacy dates in Brazilian format or with inverted day/month values.
- `util/migracoes/migrate_manual_entries.py`: Migrates static hardcoded entries to the `unidades_manuais` relational table.
