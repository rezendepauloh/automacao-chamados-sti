🌐 **Language / Idioma:** **English** | [Português (PT-BR)](manutencao_e_limpeza_banco.pt-BR.md)

# Database Maintenance and Cleanup Guide

> **Scripts in:** `util/limpeza_banco/`  
> **Support:** PostgreSQL and SQLite

---

## 🎯 1. Overview

With continuous use of the system, certain tables may accumulate noise or automated records that affect reports and artificial intelligence training. This guide brings together the database cleanup and sanitization utilities.

---

## 🧹 2. Removing Automated Tickets (`limpar_chamados.py`)

In OTRS, certain emails and automated alerts generate spurious tickets from internal bots (e.g., *"Monitoramento Adm Mpms"*, *"Adm Ticket Por Email"*).

The `util/limpeza_banco/limpar_chamados.py` script purges these records from the database to prevent distortion in team metrics.

### How to Run:
```bash
docker exec bancada_streamlit_app python util/limpeza_banco/limpar_chamados.py
```

---

## 🖨️ 3. Cleaning Supporting Tables (Printers and On-Call Shifts)

In cases of corrupted PaperCut CSV imports or truncated on-call schedule synchronizations, it is recommended to reset the tables to allow a clean reload:

### Reset Printers Table (`limpar_impressoras.py`):
```bash
docker exec bancada_streamlit_app python util/limpeza_banco/limpar_impressoras.py
```

### Reset On-Call Shifts Table (`limpar_plantoes.py`):
```bash
docker exec bancada_streamlit_app python util/limpeza_banco/limpar_plantoes.py
```

### Reset via Direct SQL in PostgreSQL:
```bash
docker exec -i bancada_postgres_db psql -U bancada_user -d chamados -c "TRUNCATE impressoras CASCADE;"
```

---

## 🧼 4. Sanitizing `NaN` Values and Null Locations

If legacy records contain the string `"nan"` or `"não encontrado"` stored in the `unidade`, `cidade_predio`, or `localidade_fisica` columns, run the Python script [`util/limpeza_banco/limpar_localidades_nan.py`](../../util/limpeza_banco/limpar_localidades_nan.py) or the SQL script [`util/limpeza_banco/limpar_localidades_nan.sql`](../../util/limpeza_banco/limpar_localidades_nan.sql):

```bash
docker exec bancada_streamlit_app python util/limpeza_banco/limpar_localidades_nan.py
```

<!-- doc-ref: util/limpeza_banco/limpar_chamados.py -->
<!-- doc-ref: util/limpeza_banco/limpar_impressoras.py -->
<!-- doc-ref: util/limpeza_banco/limpar_plantoes.py -->
<!-- doc-ref: util/limpeza_banco/limpar_localidades_nan.py -->
