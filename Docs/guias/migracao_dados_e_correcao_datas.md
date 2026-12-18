🌐 **Language / Idioma:** **English** | [Português (PT-BR)](migracao_dados_e_correcao_datas.pt-BR.md)

# Data Migration and Date Normalization Guide

> **Scripts in:** `util/migracoes/`  
> **Database:** PostgreSQL & SQLite

---

## 🎯 1. Overview

This guide covers running scripts for structural migration, ISO date normalization, and conversion between database engines.

---

## 🐘 2. Migrating from SQLite to PostgreSQL (`migrar_sqlite_para_postgres.py`)

To transfer all data from the legacy SQLite file (`data/chamados.db`) to PostgreSQL running in the `bancada_postgres_db` container:

### How to Run:
```bash
docker exec -e POSTGRES_HOST=db bancada_streamlit_app python util/migracoes/migrar_sqlite_para_postgres.py
```

### What the script does:
1. Connects to both SQLite and PostgreSQL.
2. Inspects and replicates the schema of more than 35 tables.
3. Transfers data row by row using batch commits.
4. Resets PostgreSQL primary sequences to prevent ID conflicts on subsequent inserts.

---

## 📅 3. Date Correction and Normalization (`fix_db_dates.py`)

Legacy tickets imported from old Excel spreadsheets may contain dates in the Brazilian format `DD/MM/YYYY HH:MM:SS` or with accidentally swapped days and months.

### Date Diagnostics (`inspect_db_dates.py`):
```bash
docker exec bancada_streamlit_app python util/diagnosticos/inspect_db_dates.py
```

### Automatic Correction (`fix_db_dates.py` and `fix_db_invert_dates.py`):
```bash
docker exec bancada_streamlit_app python util/migracoes/fix_db_dates.py
docker exec bancada_streamlit_app python util/migracoes/fix_db_invert_dates.py
```
- Converts any date in the Brazilian format to the international ISO standard (`YYYY-MM-DD HH:MM:SS`).
- Detects future dates and fixes inversions where the day was recorded in place of the month.

---

## 🏢 4. Migrating Manual Building Entries (`migrate_manual_entries.py`)

Transfers data that was statically defined in Python code to the relational `unidades_manuais` table, enabling editing via the web interface:

```bash
docker exec bancada_streamlit_app python util/migracoes/migrate_manual_entries.py
```

<!-- doc-ref: util/migracoes/migrar_sqlite_para_postgres.py -->
<!-- doc-ref: util/migracoes/fix_db_dates.py -->
<!-- doc-ref: util/migracoes/fix_db_invert_dates.py -->
<!-- doc-ref: util/migracoes/migrate_manual_entries.py -->
