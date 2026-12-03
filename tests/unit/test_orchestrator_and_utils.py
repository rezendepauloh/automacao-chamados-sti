# -*- coding: utf-8 -*-
"""
Testes unitários para módulos anteriormente sem cobertura direta:
- orquestrador.py (locks de PID, formatação de duração)
- src/components/pagination.py (paginação de listas/DataFrames e limites)
- src/components/dmp_patrimonio_report.py (parsing de patrimônios, OUs, datas WMI/ISO/BR)
- src/scrapers/otrs_scraper_fast.py (OTRSClient retry/login HTTP)
- src/database/central_db.py e src/database/fiscalizacao_db.py (consultas SQLite isoladas)
- src/preprocess_oxe.py (normalização de colunas e persistência em banco)
- src/terminal.py (formatação ANSI e flush)
"""

import io
import os
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import MagicMock, patch

ROOT_DIR = Path(__file__).resolve().parent.parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import tests.test_helpers  # noqa: F401
import pandas as pd
import requests


class TestOrchestratorModule(unittest.TestCase):
    def test_format_duration(self):
        import orquestrador

        self.assertEqual(orquestrador.format_duration(0), "00:00:00")
        self.assertEqual(orquestrador.format_duration(65), "00:01:05")
        self.assertEqual(orquestrador.format_duration(3661.9), "01:01:01")

    def test_acquire_and_release_lock_cycle(self):
        import orquestrador

        with tempfile.TemporaryDirectory() as tmpdir:
            lock_path = Path(tmpdir) / "test_orch.lock"
            with patch.object(orquestrador, "LOCK_FILE", lock_path):
                acquired, pid = orquestrador.acquire_lock()
                self.assertTrue(acquired)
                self.assertEqual(pid, os.getpid())
                self.assertTrue(lock_path.exists())
                self.assertEqual(lock_path.read_text().strip(), str(os.getpid()))

                # Se is_pid_running acusar processo ativo, nova tentativa deve falhar
                with patch.object(orquestrador, "is_pid_running", return_value=True):
                    acquired_again, active_pid = orquestrador.acquire_lock()
                    self.assertFalse(acquired_again)
                    self.assertEqual(active_pid, os.getpid())

                # Se lock for órfão, deve sobrescrever com sucesso
                with patch.object(orquestrador, "is_pid_running", return_value=False):
                    reacquired, new_pid = orquestrador.acquire_lock()
                    self.assertTrue(reacquired)
                    self.assertEqual(new_pid, os.getpid())

                orquestrador.release_lock()
                self.assertFalse(lock_path.exists())


class TestPaginationComponent(unittest.TestCase):
    def test_paginate_list_and_clamping(self):
        import streamlit as st
        from src.components.pagination import paginate_items

        st.session_state.clear()
        items = list(range(1, 26))

        # Página inicial padrão (1)
        sl, cur, total_p, total_i = paginate_items(items, "test_list", items_per_page=10)
        self.assertEqual(sl, list(range(1, 11)))
        self.assertEqual((cur, total_p, total_i), (1, 3, 25))

        # Página fora do limite superior deve ser limitada à última página (3)
        st.session_state["test_list_current_page"] = 99
        sl, cur, total_p, total_i = paginate_items(items, "test_list", items_per_page=10)
        self.assertEqual(sl, [21, 22, 23, 24, 25])
        self.assertEqual(cur, 3)

        # Página <= 0 deve voltar para 1
        st.session_state["test_list_current_page"] = -2
        sl, cur, _, _ = paginate_items(items, "test_list", items_per_page=10)
        self.assertEqual(cur, 1)
        self.assertEqual(len(sl), 10)

        # Lista vazia
        sl, cur, total_p, total_i = paginate_items([], "test_empty", items_per_page=10)
        self.assertEqual(sl, [])
        self.assertEqual((cur, total_p, total_i), (1, 0, 0))

    def test_paginate_dataframe_slice(self):
        import streamlit as st
        from src.components.pagination import paginate_items

        st.session_state.clear()
        df = pd.DataFrame({"id": [1, 2, 3, 4, 5]})
        st.session_state["df_page_current_page"] = 2
        sl, cur, total_p, total_i = paginate_items(df, "df_page", items_per_page=2)
        self.assertEqual((cur, total_p, total_i), (2, 3, 5))
        self.assertEqual(len(sl), 2)
        self.assertEqual(sl["id"].tolist(), [3, 4])

    def test_items_per_page_selector_todos(self):
        import streamlit as st
        from src.components.pagination import render_items_per_page_selector

        with patch.object(st.sidebar, "selectbox", return_value="Todos"):
            self.assertEqual(render_items_per_page_selector("k"), 999999)
        with patch.object(st.sidebar, "selectbox", return_value=50):
            self.assertEqual(render_items_per_page_selector("k"), 50)


class TestDmpPatrimonioReportHelpers(unittest.TestCase):
    def test_parse_patrimonios_input_deduplicates_and_preserves_order(self):
        from src.components.dmp_patrimonio_report import parse_patrimonios_input

        raw = "043188, 043189;\n043188\tMP-1002\n  !!  \n043190"
        self.assertEqual(
            parse_patrimonios_input(raw),
            ["043188", "043189", "MP-1002", "043190"],
        )
        self.assertEqual(parse_patrimonios_input(""), [])

    def test_clean_ou_and_site_helpers(self):
        from src.components.dmp_patrimonio_report import _clean_ou_path, _clean_site_name

        self.assertEqual(
            _clean_ou_path("CN=PC01,OU=Notebooks,OU=PGJ,DC=mpms,DC=local"),
            "Notebooks > PGJ",
        )
        self.assertEqual(_clean_ou_path("nan"), "")
        self.assertEqual(_clean_site_name("-"), "")
        self.assertEqual(_clean_site_name("PGJ-Sede"), "PGJ-Sede")

    def test_format_brazilian_datetime_multiple_formats(self):
        from src.components.dmp_patrimonio_report import format_brazilian_datetime

        # WMI / CIM DateTime do SCCM
        self.assertEqual(
            format_brazilian_datetime("20260929080059.657000+***"),
            "29/09/2026 08:00:59",
        )
        # ISO-8601 completo e apenas data
        self.assertEqual(
            format_brazilian_datetime("2026-11-17T14:30:00"),
            "17/11/2026 14:30:00",
        )
        self.assertEqual(
            format_brazilian_datetime("2026-11-17"),
            "17/11/2026 00:00:00",
        )
        # Sentinelas nulos
        self.assertEqual(format_brazilian_datetime(None), "-")
        self.assertEqual(format_brazilian_datetime("NaT"), "-")


class TestOTRSClientRetryAndLogin(unittest.TestCase):
    def test_login_retries_transient_error_then_succeeds(self):
        from src.scrapers.otrs_scraper_fast import OTRSClient

        client = OTRSClient(base_url="https://otrs.exemplo.local", username="bot", password="secret")
        ok_resp = MagicMock(
            status_code=200,
            url="https://otrs.exemplo.local/otrs/index.pl?Action=AgentDashboard",
            text="<html><body>Dashboard</body></html>",
        )
        client.session.post = MagicMock(
            side_effect=[requests.exceptions.RequestException("reset"), ok_resp]
        )

        with patch("src.scrapers.otrs_scraper_fast.time.sleep"):
            self.assertTrue(client.login())
            self.assertTrue(client.authenticated)
            self.assertEqual(client.session.post.call_count, 2)

    def test_login_raises_after_three_connection_failures(self):
        from src.scrapers.otrs_scraper_fast import OTRSClient

        client = OTRSClient(base_url="https://otrs.exemplo.local", username="bot", password="secret")
        client.session.post = MagicMock(
            side_effect=requests.exceptions.RequestException("connection refused")
        )

        with patch("src.scrapers.otrs_scraper_fast.time.sleep"):
            with self.assertRaises(RuntimeError) as ctx:
                client.login()
            self.assertIn("após 3 tentativas", str(ctx.exception))
            self.assertEqual(client.session.post.call_count, 3)


class TestCentralFiscalizacaoAndOxeDb(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.temp_dir.name) / "test_extra_dbs.db"
        self.patcher_env = patch.dict(os.environ, {"DB_TYPE": "sqlite"})
        self.patcher_db = patch("src.database.connection.DB_PATH", self.db_path)
        self.patcher_db_type = patch("src.database.connection.DB_TYPE", "sqlite")
        self.patcher_central_type = patch("src.database.central_db.DB_TYPE", "sqlite")
        self.patcher_env.start()
        self.patcher_db.start()
        self.patcher_db_type.start()
        self.patcher_central_type.start()

    def tearDown(self):
        self.patcher_central_type.stop()
        self.patcher_db_type.stop()
        self.patcher_db.stop()
        self.patcher_env.stop()
        self.temp_dir.cleanup()

    def test_preprocess_oxe_salvar_and_central_db_query(self):
        from src.preprocess_oxe import salvar_banco_dados
        from src.database.central_db import get_central_telefonica_df

        df_in = pd.DataFrame({
            "Ramal": ["2010", "2002"],
            "Nome / Titular": ["Maria", "João"],
            "Endereço IP": ["10.0.0.10", "10.0.0.2"],
        })
        salvar_banco_dados(df_in)

        df_out = get_central_telefonica_df()
        self.assertEqual(len(df_out), 2)
        self.assertIn("nome_titular", df_out.columns)
        self.assertIn("endereco_ip", df_out.columns)
        # Ordenação numérica crescente por ramal
        self.assertEqual(df_out["ramal"].tolist(), ["2002", "2010"])

    def test_fiscalizacao_db_handles_missing_inputs_and_empty_tables(self):
        from src.database.fiscalizacao_db import (
            sync_fiscalizacao_from_excel,
            get_fiscalizacao_indicacoes_df,
            get_fiscalizacao_publicacoes_df,
            get_fiscalizacao_contador_df,
        )

        self.assertFalse(sync_fiscalizacao_from_excel(None))
        self.assertFalse(sync_fiscalizacao_from_excel(Path(self.temp_dir.name) / "nao_existe.xlsx"))
        self.assertTrue(get_fiscalizacao_indicacoes_df().empty)
        self.assertTrue(get_fiscalizacao_publicacoes_df().empty)
        self.assertTrue(get_fiscalizacao_contador_df().empty)


class TestTerminalFormatting(unittest.TestCase):
    def test_terminal_print_helpers_output_cleanly(self):
        from src.terminal import log, print_header, print_section

        buf = io.StringIO()
        with redirect_stdout(buf):
            print_header("TITULO TESTE")
            print_section("SECAO TESTE")
            log("Mensagem de teste", symbol="OK")
        output = buf.getvalue()
        self.assertIn("TITULO TESTE", output)
        self.assertIn("SECAO TESTE", output)
        self.assertIn("Mensagem de teste", output)


if __name__ == "__main__":
    unittest.main()
