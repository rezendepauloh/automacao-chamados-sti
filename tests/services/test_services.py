# -*- coding: utf-8 -*-
"""
Testes unitários dos serviços de negócio (src.services.*).
Valida sccm_service, formatação de queries CIM/WMI, importação de JSON do inventário
e member_matcher.
"""

import os
import sys
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch, MagicMock

ROOT_DIR = Path(__file__).resolve().parent.parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import tests.test_helpers
from src.services.sccm_service import import_sccm_inventory_json
from src.services.member_matcher import resolve_bancada_member

class TestServices(unittest.TestCase):
    def test_import_sccm_inventory_json_valid_file(self):
        """Valida a importação de inventário gerado pelo disparador Windows (bancada://)."""
        temp_dir = tempfile.TemporaryDirectory()
        json_path = Path(temp_dir.name) / "sccm_inventory.json"
        
        sample_data = {
            "generated_at": "2026-09-25T12:00:00",
            "devices": [
                {
                    "ResourceID": "1001",
                    "Name": "NOTEBOOK-STI01",
                    "LastLogonUserName": "usuario_teste_admin",
                    "IPAddresses": "192.168.10.50",
                    "MACAddresses": "AA:BB:CC:DD:EE:FF",
                    "OperatingSystemNameandVersion": "Microsoft Windows 11",
                    "Build": "22631",
                    "ClientVersion": "5.0.9000",
                    "Active": 1,
                    "ADSiteName": "PGJ",
                    "DistinguishedName": "CN=NOTEBOOK-STI01,OU=STI,DC=mpe,DC=local"
                }
            ],
            "users": [
                {
                    "ResourceID": "2001",
                    "UserName": "usuario_teste_admin",
                    "FullUserName": "Analista Teste Autorizado",
                    "WindowsNTDomain": "MPE",
                    "DistinguishedName": "CN=usuario_teste,OU=Users,DC=mpe,DC=local"
                }
            ],
            "collections": [
                {
                    "CollectionID": "SMS00001",
                    "Name": "All Systems",
                    "CollectionType": "2",
                    "MemberCount": 1500,
                    "Comment": "Todas as estações"
                }
            ]
        }
        
        json_path.write_text(json.dumps(sample_data), encoding="utf-8")

        with patch("src.services.sccm_service.save_sccm_devices", return_value=1) as m_dev, \
             patch("src.services.sccm_service.save_sccm_users", return_value=1) as m_usr, \
             patch("src.services.sccm_service.save_sccm_collections", return_value=1) as m_col:
            
            res = import_sccm_inventory_json(str(json_path))
            self.assertEqual(res["devices"], 1)
            self.assertEqual(res["users"], 1)
            self.assertEqual(res["collections"], 1)
            m_dev.assert_called_once()
            m_usr.assert_called_once()
            m_col.assert_called_once()

        temp_dir.cleanup()

    def test_import_sccm_inventory_json_missing_file(self):
        """Valida que arquivo ausente não causa exceção e retorna contadores zerados."""
        res = import_sccm_inventory_json("/caminho/completamente/inexistente/sccm.json")
        self.assertEqual(res, {"devices": 0, "users": 0, "collections": 0})

    def test_member_matcher_names(self):
        """Valida o comparador/normalizador de nomes de técnicos e servidores da bancada."""
        from src.services.member_matcher import BANCADA_MEMBROS
        if BANCADA_MEMBROS:
            m1_nome = BANCADA_MEMBROS[0]["nome"]
            m1_esperado = BANCADA_MEMBROS[0]["primeiro_nome"]
            m1 = resolve_bancada_member(m1_nome)
            self.assertIsNotNone(m1)
            self.assertEqual(m1["primeiro_nome"], m1_esperado)

            if len(BANCADA_MEMBROS) > 1:
                m2_nome = BANCADA_MEMBROS[1]["aliases"][0]
                m2_esperado = BANCADA_MEMBROS[1]["primeiro_nome"]
                m2 = resolve_bancada_member(m2_nome)
                self.assertIsNotNone(m2)
                self.assertEqual(m2["primeiro_nome"], m2_esperado)

        m3 = resolve_bancada_member("Carlos Eduardo Desconhecido Totalmente")
        self.assertIsNone(m3)

    def test_cron_daemon_should_run_and_resilient_loop(self):
        """Valida que o BancadaCronDaemon avalia agendamentos corretamente e não quebra com dicts nativos."""
        from src.services.cron_scheduler import BancadaCronDaemon
        from datetime import datetime

        daemon = BancadaCronDaemon()
        now = datetime(2026, 9, 30, 12, 0, 0) # Quarta-feira

        # Tarefa ativa de horário fixo no horário atual
        task_active = {
            "task_id": "test_task_1",
            "nome": "Tarefa Teste",
            "ativo": 1,
            "tipo_agendamento": "horario_fixo",
            "horario_fixo": "12:00",
            "apenas_dias_uteis": 1,
            "ultima_execucao": None
        }
        self.assertTrue(daemon._should_run(task_active, now))

        # Tarefa inativa
        task_inactive = dict(task_active, ativo=0)
        self.assertFalse(daemon._should_run(task_inactive, now))

        # Tarefa de fim de semana agendada apenas para dias úteis
        sunday = datetime(2026, 10, 4, 12, 0, 0) # Domingo
        self.assertFalse(daemon._should_run(task_active, sunday))

    def test_cron_tasks_ad_and_sccm_registered(self):
        """Valida que as tarefas de Active Directory e SCCM estão registradas nos cron jobs e executáveis."""
        import tempfile
        import src.database.cron_db as cron_db_mod
        from src.services.cron_scheduler import execute_task_by_id

        with tempfile.TemporaryDirectory() as tmpdir:
            db_path = Path(tmpdir) / "test_cron_services.db"
            with patch.dict(os.environ, {"DB_TYPE": "sqlite"}), \
                 patch("src.database.connection.DB_TYPE", "sqlite"), \
                 patch("src.database.connection.DB_PATH", db_path), \
                 patch.object(cron_db_mod, "DB_TYPE", "sqlite"), \
                 patch.object(cron_db_mod, "_cron_tables_initialized", False):
                cron_db_mod.setup_cron_tables(force=True)
                cron_db_mod.seed_cron_tasks_if_empty()
                df = cron_db_mod.get_cron_schedules()
                task_ids = [r["task_id"] for _, r in df.iterrows()]
                self.assertIn("sync_ad_catalog", task_ids)
                self.assertIn("sync_sccm", task_ids)

        # Valida que o despachador execute_task_by_id reconhece sync_sccm e sync_ad_catalog
        with patch("src.syncs.sync_ad_catalog.run_ad_sync", return_value={"success": True, "total_ous": 5, "total_users": 10, "total_computers": 2, "total_groups": 3}):
            msg_ad = execute_task_by_id("sync_ad_catalog")
            self.assertIn("Active Directory sincronizado com sucesso", msg_ad)

        with patch("src.services.sccm_service.sync_all_sccm", return_value={"devices": 15, "users": 10, "collections": 5}):
            msg_sccm = execute_task_by_id("sync_sccm")
            self.assertIn("Inventário SCCM sincronizado com sucesso", msg_sccm)

    def test_purge_old_temporary_files(self):
        """Valida que a purga remove arquivos antigos e ignora arquivos recentes e templates."""
        from src.config import purge_old_temporary_files, DEBUG_DIR_ORQUESTRADOR
        import time

        # Cria arquivo temporário antigo no diretório de debug
        old_file = DEBUG_DIR_ORQUESTRADOR / "teste_purga_antigo.log"
        old_file.write_text("log antigo para teste de purga")
        # Altera data de modificação para 15 dias atrás
        old_time = time.time() - (15 * 86400)
        os.utime(old_file, (old_time, old_time))

        # Cria arquivo recente
        recent_file = DEBUG_DIR_ORQUESTRADOR / "teste_purga_recente.log"
        recent_file.write_text("log recente")

        # Executa a purga de 7 dias
        stats = purge_old_temporary_files(max_age_days=7)

        self.assertGreaterEqual(stats["purged_files"], 1)
        self.assertFalse(old_file.exists())
        self.assertTrue(recent_file.exists())

        # Limpeza
        recent_file.unlink(missing_ok=True)

    def test_orquestrador_no_self_deadlock_in_cron(self):
        """Valida que o orquestrador não entra em auto-bloqueio quando executado pelo Cron Daemon."""
        from src.services.cron_scheduler import execute_task_by_id, get_cron_daemon
        import subprocess

        daemon = get_cron_daemon()
        # Simula o daemon executando a tarefa orquestrador_chamados
        daemon._executing_tasks.add("orquestrador_chamados")

        try:
            # Com processo mockado que retorna sucesso
            fake_proc = MagicMock()
            fake_proc.returncode = 0
            fake_proc.stdout = "Sucesso"
            fake_proc.stderr = ""

            with patch("src.components.status_banner.check_process_running", return_value=False), \
                 patch("subprocess.run", return_value=fake_proc) as mock_subproc:

                msg = execute_task_by_id("orquestrador_chamados")
                self.assertEqual(msg, "Orquestrador de chamados executado com sucesso.")
                mock_subproc.assert_called_once()
        finally:
            daemon._executing_tasks.discard("orquestrador_chamados")

    def test_orquestrador_detects_real_external_process_lock(self):
        """Valida que o orquestrador detecta quando há um processo externo REAL rodando."""
        from src.services.cron_scheduler import execute_task_by_id

        with patch("src.components.status_banner.check_process_running", return_value=True):
            msg = execute_task_by_id("orquestrador_chamados")
            self.assertIn("já está em execução em outro processo ativo", msg)

    def test_cron_concurrency_isolation(self):
        """Valida que o cron daemon bloqueia execução dupla da MESMA tarefa, mas permite tarefas DIFERENTES concorrentes."""
        from src.services.cron_scheduler import BancadaCronDaemon
        from datetime import datetime

        daemon = BancadaCronDaemon()
        daemon._executing_tasks = {"sync_garantia"}

        # Tarefa sync_garantia já está em execução -> _should_run deve ser False
        row_garantia = {"task_id": "sync_garantia", "ativo": 1, "tipo_agendamento": "intervalo", "intervalo_valor": 1, "intervalo_unidade": "horas"}
        self.assertFalse(daemon._should_run(row_garantia, datetime.now()))

        # Tarefa sync_doacoes NÃO está em execução -> _should_run deve permitir execução
        row_doacoes = {"task_id": "sync_doacoes", "ativo": 1, "tipo_agendamento": "intervalo", "intervalo_valor": 1, "intervalo_unidade": "horas", "ultima_execucao": None}
        self.assertTrue(daemon._should_run(row_doacoes, datetime.now()))

        daemon._executing_tasks.clear()


if __name__ == "__main__":
    unittest.main()

