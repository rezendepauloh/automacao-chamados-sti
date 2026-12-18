🌐 **Idioma / Language:** [English](central_telefonica_oxe_e_ramais.md) | **Português (PT-BR)**

# Guia da Central Telefônica Alcatel-Lucent OXE e Catálogo de Ramais

> **Scrapers:** [`src/scrapers/oxe_scraper.py`](../../src/scrapers/oxe_scraper.py) | [`src/scrapers/ramais_scraper.py`](../../src/scrapers/ramais_scraper.py)  
> **Pré-processamento:** [`src/preprocess_oxe.py`](../../src/preprocess_oxe.py)  
> **DAOs:** [`src/database/central_db.py`](../../src/database/central_db.py) | [`src/database/ramais_db.py`](../../src/database/ramais_db.py)  
> **Interface Streamlit:** [`src/tabs/central_telefonica.py`](../../src/tabs/central_telefonica.py) | [`src/tabs/unidades.py`](../../src/tabs/unidades.py)  
> **Testes Unitários:** [`tests/unit/test_central_telefonica_missing.py`](../../tests/unit/test_central_telefonica_missing.py)

<!-- doc-ref: src/tabs/central_telefonica.py::OFFICIAL_EXTENSION_RANGES -->
<!-- doc-ref: src/tabs/central_telefonica.py::get_unit_for_extension -->
<!-- doc-ref: src/tabs/central_telefonica.py::build_official_ranges_status_df -->
<!-- doc-ref: src/tabs/central_telefonica.py::find_missing_extensions -->
<!-- doc-ref: src/tabs/central_telefonica.py::summarize_missing_by_range -->
<!-- doc-ref: src/tabs/central_telefonica.py::merge_registered_and_missing -->
<!-- doc-ref: src/preprocess_oxe.py::preprocess_oxe -->
<!-- doc-ref: src/database/central_db.py::get_central_telefonica_df -->

---

## 🎯 1. Visão Geral

O subsistema de telefonia do Sistema Bancada STI combina duas fontes complementares:
1. **Central Telefônica Alcatel-Lucent OXE (`central_telefonica`):** Inventário técnico extraído diretamente da API interna da central via Playwright (`src/scrapers/oxe_scraper.py`) e normalizado por `src/preprocess_oxe.py`, contendo tipo de estação (*Telefone IP*, *Softphone*, *Analógico*, *Virtual*), endereço IP, MAC Address, Rack/Placa/Terminal e centro de custos.
2. **Catálogo Institucional de Ramais (`ramais_mpms`):** Extraído automaticamente dos PDFs oficiais da Intranet pelo `src/scrapers/ramais_scraper.py` com `pdfplumber` e persistido em `src/database/ramais_db.py`.

---

## 🔢 2. Detecção de Ramais Disponíveis e Lacunas Numéricas

Para agilizar a criação de novos ramais sem colisões ou conferência manual no terminal da OXE, a aba [`src/tabs/central_telefonica.py`](../../src/tabs/central_telefonica.py) implementa:
- **Detecção automática por centena ativa (`find_missing_extensions`):** Identifica lacunas entre os ramais cadastrados em cada faixa ativa (ex.: `2001..2009` pulando para `2015` destaca `2010..2014` como `Disponível para Criação`).
- **Consulta por faixa personalizada:** Aceita limites início/fim arbitrários (incluindo pontas livres e tolerando inversão de limites, com proteção contra intervalos maiores que `MAX_CUSTOM_RANGE_SPAN = 10000`).
- **Mesclagem ordenada (`merge_registered_and_missing`):** Intercala ramais existentes e disponíveis em ordem numérica estrita para visualização contínua na tabela.
- **Resumo por faixa (`summarize_missing_by_range`):** Agrupa capacidade, cadastrados e lacunas resumidas por intervalo (`format_gap_ranges`).

---

## 🏢 3. Ranges Oficiais por Unidade

A constante `OFFICIAL_EXTENSION_RANGES` mapeia os blocos oficiais de numeração por prédio/comarca (PGJ 1 a 4, PJCHA, PJCGR, PJESP, Corumbá e Três Lagoas). A função `build_official_ranges_status_df()` cruza esses blocos com os ramais cadastrados na OXE para exibir na subaba **Ranges Oficiais por Unidade**:
- Capacidade total da faixa e quantidade cadastrada vs. disponível;
- Percentual de ocupação (`Ocupação (%)`);
- **Primeiro Livre** sugerido para alocação imediata;
- Lista consolidada de lacunas e exportação direta para Excel.

---

## ⚙️ 4. Variáveis de Ambiente e Agendamento

- `OXE_URL`, `OXE_USER` e `OXE_PASS` (opcionais no `.env` / cofre criptografado).
- Tarefas automáticas no `BancadaCronDaemon`: `sync_oxe` e `sync_ramais` (executadas periodicamente a cada 7 dias).

---

## 🧪 5. Validação Automatizada

```bash
docker exec bancada_streamlit_app python -m unittest tests/unit/test_central_telefonica_missing.py
```
