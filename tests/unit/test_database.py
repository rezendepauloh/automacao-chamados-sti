# -*- coding: utf-8 -*-
"""
Testes unitários de persistência e banco de dados SQLite (src.database.*).
Valida criação de tabelas, inserção, deduplicação, updates e consultas do SCCM, Plantões e Notificações
em banco isolado em memória ou temporário.
"""

import os
import sys
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import pandas as pd

ROOT_DIR = Path(__file__).resolve().parent.parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import tests.test_helpers
from src.config import OTRS_URL
from src.database.sccm_db import (
    setup_sccm_tables,
    save_sccm_devices,
    save_sccm_users,
    save_sccm_collections,
    get_sccm_devices_df,
    get_sccm_collections_df,
    get_sccm_users_df,
    get_device_by_user,
    extract_windows_build,
    normalize_os_name,
    normalize_hardware_model,
    HARDWARE_MODEL_ALIASES
)
from src.database.tickets_db import (
    setup_database,
    save_tickets_to_db,
    update_ticket_device_info,
    load_data
)
from src.database.plantoes_db import (
    setup_plantoes_tables,
    save_plantoes_matutino,
    save_plantoes_semanal,
    get_plantoes_matutino,
    get_plantoes_semanal
)
from src.database.viagens_db import (
    setup_viagens_table,
    get_viagens_df
)
from src.database.garantia_db import (
    setup_garantia_tables,
    get_garantia_contratos_df,
    get_garantia_chamados_df,
    get_garantia_agendamentos_df,
    sync_garantia_from_excel
)

class TestDatabaseModule(unittest.TestCase):
    def setUp(self):
        # Cria banco de dados SQLite temporário e isolado
        self.temp_dir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.temp_dir.name) / "test_chamados.db"
        
        # Patch na conexão global e na flag DB_TYPE para abrir conexão no banco temporário isolado
        self.patchers = [
            patch("src.database.connection.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.sccm_db.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.tickets_db.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.plantoes_db.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.viagens_db.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.garantia_db.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.donations_db.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.ad_db.get_connection", side_effect=lambda: sqlite3.connect(self.db_path)),
            patch("src.database.connection.DB_TYPE", "sqlite"),
            patch("src.database.sccm_db.DB_TYPE", "sqlite"),
            patch("src.database.ad_db.DB_TYPE", "sqlite"),
            patch("src.database.tickets_db.DB_TYPE", "sqlite", create=True),
        ]
        for p in self.patchers:
            p.start()

    def tearDown(self):
        for p in self.patchers:
            p.stop()
        self.temp_dir.cleanup()

    def test_sccm_tables_and_crud(self):
        """Valida criação de tabelas e inserção/consulta de dispositivos do SCCM."""
        setup_sccm_tables()

        # Inserção de estações de trabalho
        mock_devices = [
            {
                "ResourceID": "16777220",
                "Name": "DESKTOP-BANCADA01",
                "LastLogonUserName": "usuario_teste_admin",
                "IPAddresses": ["192.168.1.100"],
                "MACAddresses": ["00:11:22:33:44:55"],
                "Manufacturer": "Dell Inc.",
                "Model": "OptiPlex 7090",
                "OperatingSystemNameandVersion": "Microsoft Windows 11 Enterprise",
                "Build": "22631",
                "ClientVersion": "5.00.9106.1000",
                "Active": 1,
                "ADSiteName": "Default-First-Site-Name",
                "DistinguishedName": "CN=DESKTOP-BANCADA01,OU=Estacoes,DC=mpe,DC=local"
            }
        ]
        
        saved_count = save_sccm_devices(mock_devices)
        self.assertEqual(saved_count, 1)

        # Consulta com filtro de busca
        df_dev = get_sccm_devices_df(search_text="DESKTOP-BANCADA01")
        self.assertFalse(df_dev.empty)
        self.assertEqual(df_dev['name'].values[0], "DESKTOP-BANCADA01")

    def test_sccm_hardware_model_aliases_and_filter(self):
        """Valida normalização de códigos MTM técnicos para nomes amigáveis e filtro por modelo."""
        setup_sccm_tables()

        # Testa normalização direta
        self.assertEqual(normalize_hardware_model("11DUSD3R00"), "Lenovo ThinkCentre M70q Gen 2")
        self.assertEqual(normalize_hardware_model("12TES8R800"), "Lenovo ThinkCentre M70q Gen 5")
        self.assertEqual(normalize_hardware_model("11DU9999"), "Lenovo ThinkCentre M70q Gen 2")
        self.assertEqual(normalize_hardware_model("Modelo Desconhecido XYZ"), "Modelo Desconhecido XYZ")

        # Salva dispositivo com código técnico
        mock_devices = [
            {
                "ResourceID": "16777999",
                "Name": "MPE-70048",
                "LastLogonUserName": "paulo",
                "IPAddresses": ["10.111.64.120"],
                "Manufacturer": "LENOVO",
                "Model": "11DUSD3R00",
                "OperatingSystemNameandVersion": "Microsoft Windows NT Workstation 10.0",
                "Build": "26100"
            }
        ]
        save_sccm_devices(mock_devices)

        # O modelo deve ter sido gravado normalizado com alias comercial
        df = get_sccm_devices_df(search_text="MPE-70048")
        self.assertFalse(df.empty)
        self.assertEqual(df["model"].values[0], "Lenovo ThinkCentre M70q Gen 2")

        # Filtro de modelo exato
        df_filtered = get_sccm_devices_df(model_filter="Lenovo ThinkCentre M70q Gen 2")
        self.assertFalse(df_filtered.empty)
        self.assertIn("MPE-70048", df_filtered["name"].values)

        # Busca pelo código técnico no campo de busca geral também encontra
        df_search_code = get_sccm_devices_df(search_text="11DUSD3R00")
        self.assertFalse(df_search_code.empty)
        self.assertEqual(df_search_code["name"].values[0], "MPE-70048")

    def test_sccm_collections_and_users(self):
        """Valida inserção e listagem de coleções e usuários do SCCM."""
        setup_sccm_tables()

        mock_collections = [
            {
                "CollectionID": "SMS00001",
                "Name": "All Systems",
                "CollectionType": 2,
                "MemberCount": 2840,
                "Comment": "Coleção raiz de computadores"
            }
        ]
        save_sccm_collections(mock_collections)
        df_cols = get_sccm_collections_df()
        self.assertFalse(df_cols.empty)

        mock_users = [
            {
                "ResourceID": "20971521",
                "UserName": "teste_silva",
                "FullUserName": "Servidor Teste Silva",
                "WindowsNTDomain": "MPE",
                "DistinguishedName": "CN=Servidor Teste,OU=STI,DC=mpe,DC=local"
            }
        ]
        user_saved = save_sccm_users(mock_users)
        self.assertEqual(user_saved, 1)

    def test_plantoes_crud(self):
        """Valida gravação e consulta de escalas de plantão matutino e semanal."""
        setup_plantoes_tables()

        rec_mat = [{
            "ano": 2026,
            "data_iso": "2026-03-15",
            "dia_semana": "Domingo",
            "servidor": "Tecnico Teste de Manutencao",
            "telefone": "+55 67 99999-9999"
        }]
        save_plantoes_matutino(rec_mat)
        df_mat = get_plantoes_matutino(2026)
        self.assertFalse(df_mat.empty)
        self.assertIn("Tecnico Teste de Manutencao", df_mat['servidor'].values)

        # Plantão Semanal
        rec_sem = [{
            "ano": 2026, "mes": "Julho", "periodo_str": "06/07/2026 19:01 a 13/07/2026 11:59",
            "data_inicio": "2026-07-06 19:01:00", "data_fim": "2026-07-13 11:59:00",
            "service_desk": "Atendente Teste",
            "manutencao": "Tecnico Teste de Manutencao",
            "infraestrutura": "Analista Infra",
            "desenvolvimento": "Dev Teste"
        }]
        save_plantoes_semanal(rec_sem)
        df_sem = get_plantoes_semanal(2026)
        self.assertFalse(df_sem.empty)
        self.assertIn("Tecnico Teste de Manutencao", df_sem['manutencao'].values)

    def test_parse_data_matutino_string(self):
        """Testa a conversão de datas textuais da planilha de plantão matutino."""
        from src.scrapers.plantoes_scraper import parse_data_matutino_string, parse_simp_periodo
        dt_iso, dia_sem = parse_data_matutino_string("Segunda-feira - 12 de Janeiro", 2026)
        self.assertEqual(dt_iso, "2026-01-12")
        self.assertEqual(dia_sem, "Segunda-feira")

        periodo = "06/07/2026 19:01 a 13/07/2026 11:59"
        dt_ini, dt_fim = parse_simp_periodo(periodo, 2026)
        self.assertEqual(dt_ini, "2026-07-06 19:01:00")
        self.assertEqual(dt_fim, "2026-07-13 11:59:00")

    def test_sccm_get_device_by_user(self):
        """Valida a busca exata e enriquecimento por usuário no cache do SCCM."""
        setup_sccm_tables()
        mock_devices = [
            {
                "ResourceID": "99901",
                "Name": "MPE-80370",
                "LastLogonUserName": "nairaoliveira",
                "IPAddresses": ["10.111.131.15", "fe80::1"],
                "ClientActiveStatus": 1
            }
        ]
        save_sccm_devices(mock_devices)

        dev = get_device_by_user("nairaoliveira")
        self.assertIsNotNone(dev)
        self.assertEqual(dev["hostname"], "MPE-80370")
        self.assertEqual(dev["ip"], "10.111.131.15")

        # Testa com domínio e maiúsculas
        dev_domain = get_device_by_user("MPE\\NAIRAOLIVEIRA")
        self.assertIsNotNone(dev_domain)
        self.assertEqual(dev_domain["hostname"], "MPE-80370")

        # Testa usuário inexistente
        self.assertIsNone(get_device_by_user("usuario_nao_existe_xyz"))

    def test_tickets_save_nan_sanitization_and_enrichment(self):
        """Garante que valores NaN não sejam gravados e que ocorra enriquecimento via SCCM."""
        import pandas as pd

        setup_database()
        setup_sccm_tables()

        # Cadastra estação de teste para enriquecimento
        save_sccm_devices([{
            "ResourceID": "99902",
            "Name": "MPE-70001",
            "LastLogonUserName": "joaosilva",
            "IPAddresses": ["10.111.64.99"],
            "ClientActiveStatus": 1
        }])

        df_chamados = pd.DataFrame([{
            "Chamado#": "117387",
            "Data Criação": "2026-09-25 10:00:00",
            "Título": float('nan'),
            "Cidade - Prédio": "Campo Grande - Sede",
            "Unidade": "STI",
            "Localidade física": "Campo Grande - Sede",
            "Nome do Usuário": "João da Silva",
            "ID do Cliente": "joaosilva",
            "Descrição": "Problema no monitor",
            "TAG": "MONITOR",
            "IP_Origem": float('nan'),
            "Hostname": "nan",
            "Base": "CitSmart",
            "Link": None,
            "Comentários": "[]"
        }])

        save_tickets_to_db(df_chamados)

        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("SELECT id, ip_origem, hostname, titulo FROM chamados WHERE id = '117387'")
        row = c.fetchone()
        conn.close()

        self.assertIsNotNone(row)
        cid, ip, host, titulo = row

        # IP e Hostname devem ter sido enriquecidos via cache SCCM
        self.assertEqual(ip, "10.111.64.99")
        self.assertEqual(host, "MPE-70001")
        # Título não deve ser 'nan' literal
        self.assertEqual(titulo, "")

        # Testa update_ticket_device_info
        update_ticket_device_info("117387", "10.111.64.100", "MPE-70002")
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("SELECT ip_origem, hostname FROM chamados WHERE id = '117387'")
        row_up = c.fetchone()
        conn.close()
        self.assertEqual(row_up[0], "10.111.64.100")
        self.assertEqual(row_up[1], "MPE-70002")

    def test_sccm_os_normalization_and_build_detection(self):
        """Valida detecção técnica de Windows 11 por Build e normalização de SOs do SCCM."""
        # 1. Extração de Build
        self.assertEqual(extract_windows_build("10.0.26100"), 26100)
        self.assertEqual(extract_windows_build("10.0.22631.3880"), 22631)
        self.assertEqual(extract_windows_build("22621"), 22621)
        self.assertEqual(extract_windows_build("10.0.19045"), 19045)
        self.assertIsNone(extract_windows_build(""))
        self.assertIsNone(extract_windows_build("nan"))

        # 2. Normalização de SO
        # Windows 11 (Build >= 22000)
        self.assertEqual(normalize_os_name("Microsoft Windows NT Workstation 10.0", "10.0.26100"), "Windows 11")
        self.assertEqual(normalize_os_name("Microsoft Windows NT Workstation 10.0", "10.0.22631"), "Windows 11")
        self.assertEqual(normalize_os_name("Microsoft Windows NT Workstation 10.0 (Tablet Edition)", "10.0.26100"), "Windows 11")
        # Windows 10 (Build < 22000)
        self.assertEqual(normalize_os_name("Microsoft Windows NT Workstation 10.0", "10.0.19045"), "Windows 10")
        # Servidores
        self.assertEqual(normalize_os_name("Microsoft Windows NT Server 10.0", "10.0.20348"), "Windows Server 2022")
        self.assertEqual(normalize_os_name("Microsoft Windows NT Server 10.0", "10.0.17763"), "Windows Server 2019")
        self.assertEqual(normalize_os_name("Microsoft Windows NT Server 10.0", "10.0.14393"), "Windows Server 2016")
        self.assertEqual(normalize_os_name("Microsoft Windows NT Server 10.0", "10.0.26100"), "Windows Server 2025")
        # Desconhecidos e preservação de explícito
        self.assertEqual(normalize_os_name("Microsoft Windows 11 Enterprise", "22631"), "Windows 11 Enterprise")
        self.assertEqual(normalize_os_name("unknown unknown", ""), "Não Identificado")

        # 3. Persistência de Workstation NT 10.0 como Windows 11 no banco
        setup_sccm_tables()
        save_sccm_devices([
            {
                "ResourceID": "999901",
                "Name": "PGJ-NT-W11",
                "LastLogonUserName": "paulo",
                "IPAddresses": ["10.111.10.50"],
                "OperatingSystemNameandVersion": "Microsoft Windows NT Workstation 10.0",
                "Build": "10.0.26100",
                "Active": 1
            },
            {
                "ResourceID": "999902",
                "Name": "PGJ-NT-W10",
                "LastLogonUserName": "marcos",
                "IPAddresses": ["10.111.10.51"],
                "OperatingSystemNameandVersion": "Microsoft Windows NT Workstation 10.0",
                "Build": "10.0.19045",
                "Active": 1
            }
        ])

        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("SELECT name, operating_system FROM sccm_cache_devices WHERE resource_id IN ('999901', '999902') ORDER BY name DESC")
        rows = c.fetchall()
        conn.close()

        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0], ("PGJ-NT-W11", "Windows 11"))
        self.assertEqual(rows[1], ("PGJ-NT-W10", "Windows 10"))

    def test_viagens_crud_and_chamado_diaria(self):
        """Valida criação da tabela de viagens, migração e persistência de chamado_diaria."""
        setup_viagens_table()

        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("""
            INSERT INTO viagens (quem_foi, chamado, chamado_diaria, saida_iso, retorno_iso, saida_br, retorno_br, localidade)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, ("Tecnico Teste", "84990", "123456", "2026-10-01", "2026-10-02", "01/10/2026", "02/10/2026", "Dourados"))
        conn.commit()
        conn.close()

        df = get_viagens_df()
        self.assertFalse(df.empty)
        self.assertIn("chamado_diaria", df.columns)
        self.assertEqual(df.iloc[0]["chamado_diaria"], "123456")
        self.assertEqual(df.iloc[0]["localidade"], "Dourados")

    def test_garantia_tables_and_agendamentos_crud(self):
        """Valida criação de tabelas de garantia, coluna data_abertura e CRUD de agendamentos."""
        setup_garantia_tables()

        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()

        # Inserção de chamado com data_abertura
        c.execute("""
            INSERT INTO garantia_chamados (data_abertura, item, status, numero_serie, patrimonio, chamado_mpm, chamado_externo)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, ("2025-09-11", "Monitor Dell", "Concluído", "JZSGKY3", "077674", "41236", "215642741"))

        # Inserção de agendamento de atendimento
        c.execute("""
            INSERT INTO garantia_agendamentos (tecnico, data_prevista, hora_prevista, chamado_a_atender, data_atualizacao)
            VALUES (?, ?, ?, ?, ?)
        """, ("Técnico Dell", "2026-10-15", "14:00", "41236", "2026-10-05 16:00:00"))

        conn.commit()
        conn.close()

        # Teste de consulta via get_garantia_chamados_df
        df_ch = get_garantia_chamados_df()
        self.assertFalse(df_ch.empty)
        self.assertIn("data_abertura", df_ch.columns)
        self.assertEqual(df_ch.iloc[0]["data_abertura"], "2025-09-11")
        self.assertEqual(df_ch.iloc[0]["patrimonio"], "077674")

        # Teste de consulta via get_garantia_agendamentos_df
        df_ag = get_garantia_agendamentos_df()
        self.assertFalse(df_ag.empty)
        self.assertIn("tecnico", df_ag.columns)
        self.assertIn("data_prevista", df_ag.columns)
        self.assertEqual(df_ag.iloc[0]["tecnico"], "Técnico Dell")
        self.assertEqual(df_ag.iloc[0]["data_prevista"], "2026-10-15")
        self.assertEqual(df_ag.iloc[0]["hora_prevista"], "14:00")
        self.assertEqual(df_ag.iloc[0]["chamado_a_atender"], "41236")

    def test_ensure_database_indexes(self):
        """Valida a criação automática de índices nas tabelas sem erros de sintaxe ou colisão."""
        from src.database.connection import ensure_database_indexes, get_connection
        # Prepara tabelas básicas
        setup_database()
        setup_sccm_tables()
        
        # Executa a criação de índices
        ensure_database_indexes()

        # Verifica se os índices foram registrados no sqlite_master
        conn = get_connection()
        cursor = conn.cursor()
        cursor.execute("SELECT name FROM sqlite_master WHERE type='index'")
        indexes_found = [row[0] for row in cursor.fetchall()]
        conn.close()

        self.assertIn("idx_chamados_id", indexes_found)
        self.assertIn("idx_chamados_status", indexes_found)
        self.assertIn("idx_sccm_devices_res_id", indexes_found)
        self.assertIn("idx_sccm_devices_name", indexes_found)

    def test_ramais_cleaning_and_smart_title(self):
        """Valida higienização de ramais, título inteligente, separação de números e remoção de ruídos de cabeçalho."""
        import pandas as pd
        from src.database.ramais_db import smart_title, format_ramal_num, clean_ramais_dataframe, save_ramais_to_db, get_ramais_df
        
        # 1. smart_title preservando siglas e preposições
        self.assertEqual(smart_title("PROMOTORIA DE JUSTIÇA DE ÁGUA CLARA"), "Promotoria de Justiça de Água Clara")
        self.assertEqual(smart_title("DIVISÃO DE SUPORTE DE TI"), "Divisão de Suporte de TI")
        self.assertEqual(smart_title("GABINETE DO PGJ"), "Gabinete do PGJ")
        self.assertEqual(smart_title("CASA DA MULHER BRASILEIRA ............. 33"), "Casa da Mulher Brasileira")

        # 2. format_ramal_num
        self.assertEqual(format_ramal_num("5702 5700 5701"), "5702 • 5700 • 5701")
        self.assertEqual(format_ramal_num("2020-9311"), "2020-9311")

        # 3. clean_ramais_dataframe propagando localidade anterior sobre cabeçalhos
        raw_data = pd.DataFrame([
            {"localidade": "PROMOTORIA DE JUSTIÇA DE AMAMBAI", "setor_nome": "PROMOTORIA DE JUSTIÇA DE AMAMBAI", "telefone_ramal": "2020-9312", "tipo": "Interior"},
            {"localidade": "PJ MEMBRO GABINETE ASSESSORIA APOIO ESTAGIÁRIO", "setor_nome": "1ª Laura Assagra", "telefone_ramal": "5702 5700", "tipo": "Interior"},
            {"localidade": "PJ MEMBRO GABINETE ASSESSORIA APOIO ESTAGIÁRIO", "setor_nome": "PJ MEMBRO GABINETE ASSESSORIA APOIO ESTAGIÁRIO", "telefone_ramal": "5750 5759", "tipo": "Interior"}
        ])
        cleaned = clean_ramais_dataframe(raw_data)
        self.assertEqual(cleaned.iloc[0]["localidade"], "Promotoria de Justiça de Amambai")
        self.assertEqual(cleaned.iloc[0]["setor_nome"], "Atendimento Geral / Recepção")
        self.assertEqual(cleaned.iloc[1]["localidade"], "Promotoria de Justiça de Amambai")
        self.assertEqual(cleaned.iloc[1]["telefone_ramal"], "5702 • 5700")
        self.assertEqual(cleaned.iloc[2]["setor_nome"], "Recepção / Apoio Administrativo")


    def test_pad_single_digit_ordinal(self):
        """Valida a padronização de ordinais simples com zero à esquerda (1ª -> 01ª, 10ª inalterado)."""
        from src.database.ad_db import pad_single_digit_ordinal

        # Casos com ª e º
        self.assertEqual(pad_single_digit_ordinal("1ª Promotoria de Justiça"), "01ª Promotoria de Justiça")
        self.assertEqual(pad_single_digit_ordinal("9ª Promotoria de Justiça"), "09ª Promotoria de Justiça")
        self.assertEqual(pad_single_digit_ordinal("10ª Promotoria de Justiça"), "10ª Promotoria de Justiça")
        self.assertEqual(pad_single_digit_ordinal("25ª Promotoria de Justiça"), "25ª Promotoria de Justiça")
        self.assertEqual(pad_single_digit_ordinal("1º Cartório"), "01º Cartório")
        self.assertEqual(pad_single_digit_ordinal("12º Cartório"), "12º Cartório")

        # Casos com números soltos
        self.assertEqual(pad_single_digit_ordinal("GAECO 1"), "GAECO 01")
        self.assertEqual(pad_single_digit_ordinal("GAECO 10"), "GAECO 10")

        # Não deve alterar valores nulos ou vazios
        self.assertEqual(pad_single_digit_ordinal(""), "")
        self.assertEqual(pad_single_digit_ordinal(None), "")


    def test_ad_offices_and_orgchart_data(self):
        """Valida a listagem de localidades distintas e geração da estrutura do organograma."""
        from src.database.ad_db import get_ad_offices, get_ad_orgchart_data, save_ad_cache, setup_ad_tables

        setup_ad_tables()
        domain = (os.getenv("AD_EMAIL") or "exemplo.local").strip().lstrip("@")
        mock_users = [
            {
                "sam_account_name": "gestor1",
                "display_name": "Gestor Superior",
                "mail": f"gestor@{domain}",
                "department": "1ª Procuradoria",
                "office": "PGJ - Sede",
                "title": "Chefe de Departamento",
                "manager": "",
                "is_active": True,
                "user_account_control": 512
            },
            {
                "sam_account_name": "subordinado1",
                "display_name": "Subordinado Direto",
                "mail": f"sub@{domain}",
                "department": "1ª Procuradoria",
                "office": "PGJ - Sede",
                "title": "Analista de Sistemas",
                "manager": "Gestor Superior",
                "is_active": True,
                "user_account_control": 512
            }
        ]
        save_ad_cache(ous=[], users=mock_users, groups=[], memberships=[], computers=[])

        offices = get_ad_offices()
        self.assertIn("PGJ - Sede", offices)

        org_nodes = get_ad_orgchart_data()
        self.assertGreater(len(org_nodes), 0)
        node_keys = [n["key"] for n in org_nodes]
        self.assertIn("ROOT_PGJ", node_keys)
        self.assertIn("gestor1", node_keys)
        self.assertIn("subordinado1", node_keys)

    def test_ticket_modal_edits_and_retrieval(self):
        """Valida que todas as operações de edição do modal de chamados persistem e retornam com precisão."""
        from src.database.tickets_db import (
            setup_database,
            update_ticket_title,
            update_ticket_location_details,
            update_ticket_tag,
            update_ticket_andamento,
            get_ticket_by_id
        )
        import pandas as pd
        setup_database()

        # Inserção de ticket de teste com colunas brutas esperadas pelo save_tickets_to_db
        test_df = pd.DataFrame([{
            'Chamado#': '99988877',
            'Data Criação': '2026-10-20 10:00:00',
            'Título': 'Título Original',
            'Cidade - Prédio': 'Campo Grande - Sede',
            'Unidade': 'STI',
            'Localidade física': 'Sede - STI',
            'Nome do Usuário': 'teste.usuario',
            'ID do Cliente': 'teste.usuario',
            'Descrição': 'Descrição de teste',
            'TAG': 'SUPORTE',
            'IP_Origem': '10.0.0.1',
            'Base': 'OTRS',
            'Link': f"{OTRS_URL.rstrip('/')}/otrs"
        }])
        save_tickets_to_db(test_df)

        # 1. Teste de get_ticket_by_id
        ticket = get_ticket_by_id('99988877')
        self.assertEqual(ticket.get('titulo'), 'Título Original')
        self.assertEqual(ticket.get('tag'), 'SUPORTE')

        # 2. Teste de update de Título
        update_ticket_title('99988877', 'Título Alterado via Modal')
        ticket = get_ticket_by_id('99988877')
        self.assertEqual(ticket.get('titulo'), 'Título Alterado via Modal')

        # 3. Teste de update de Localização
        update_ticket_location_details('99988877', 'Dourados - PJ', 'Dourados - Prédio Novo', '1ª Promotoria')
        ticket = get_ticket_by_id('99988877')
        self.assertEqual(ticket.get('cidade_predio'), 'Dourados - Prédio Novo')
        self.assertEqual(ticket.get('unidade'), '1ª Promotoria')
        self.assertEqual(ticket.get('localidade_fisica'), 'Dourados - PJ')

        # 4. Teste de update de TAG
        update_ticket_tag('99988877', 'GARANTIA')
        ticket = get_ticket_by_id('99988877')
        self.assertEqual(ticket.get('tag'), 'GARANTIA')

        # 5. Teste de update de Nota de Andamento
        update_ticket_andamento('99988877', 'Aguardando peça da garantia pela Dell')
        ticket = get_ticket_by_id('99988877')
        self.assertEqual(ticket.get('andamento'), 'Aguardando peça da garantia pela Dell')

    def test_save_tickets_to_db_normalizes_relative_otrs_links(self):
        """Valida se links relativos extraídos do OTRS são normalizados com a URL canônica."""
        from src.database.tickets_db import get_ticket_by_id
        test_df = pd.DataFrame([{
            'Chamado#': '11122233',
            'Data Criação': '13/11/2026 10:00:00',
            'Título': 'Teste Link Relativo',
            'Cidade - Prédio': 'Campo Grande - PGJ',
            'Unidade': 'STI',
            'Localidade física': 'Campo Grande',
            'Usuário': 'usuario.teste',
            'ID do Cliente': 'usuario.teste',
            'Descrição': 'Descrição',
            'TAG': 'SUPORTE',
            'IP_Origem': '10.0.0.1',
            'Base': 'OTRS',
            'Link': '/otrs/index.pl?Action=AgentTicketZoom;TicketID=99999'
        }])
        save_tickets_to_db(test_df)
        ticket = get_ticket_by_id('11122233')
        expected_prefix = f"{OTRS_URL.rstrip('/')}/otrs/index.pl"
        self.assertTrue(ticket['link'].startswith(expected_prefix))

    def test_entregas_dmp_crud(self):
        """Valida criação, inserção, consulta e exclusão na tabela entregas_dmp."""
        from src.database.donations_db import (
            setup_entregas_dmp_table,
            save_entregas_dmp,
            get_entregas_dmp_data,
            delete_entrega_dmp,
        )

        setup_entregas_dmp_table()
        count = save_entregas_dmp([
            {
                "patrimonio": "43188",
                "modelo": "Lenovo ThinkCentre M70q",
                "serial_number": "SN-43188",
                "equipamento": "Computador",
                "tipo_movimentacao": "Redistribuição",
                "data_entrega": "2026-11-17",
                "chamado": "2026001",
                "memoria_ram": "16 GB",
                "ssd": "256GB NVMe",
                "origem_unidade": "66a PJ",
                "usuario_anterior": "usuario.teste",
                "hostname": "PGJ-43188",
                "responsavel_entrega": "DMP Teste",
                "recebido_por": "Bancada STI",
                "observacoes": "Recebido completo",
            },
            {"patrimonio": ""},  # Deve ser ignorado
        ])
        self.assertEqual(count, 1)

        df = get_entregas_dmp_data()
        self.assertEqual(len(df), 1)
        self.assertEqual(df.iloc[0]["patrimonio"], "43188")
        self.assertEqual(df.iloc[0]["origem_unidade"], "66a PJ")

        rec_id = int(df.iloc[0]["id"])
        self.assertTrue(delete_entrega_dmp(rec_id))
        self.assertEqual(len(get_entregas_dmp_data()), 0)

    def test_save_and_get_comments_with_images(self):
        """Valida persistência e leitura de comentários com imagens anexadas."""
        from src.database.tickets_db import save_comments_to_db, get_comments_by_ticket

        setup_database()
        save_comments_to_db(
            "129071",
            [
                {
                    "data": "10/12/2026 16:08",
                    "autor": "Arthur Exemplo",
                    "texto": "Contato com solicitante:",
                    "imagens": ["data/anexos_chamados/129071/img_abc123.png"],
                }
            ],
        )
        loaded = get_comments_by_ticket("129071")
        self.assertEqual(len(loaded), 1)
        self.assertEqual(loaded[0]["autor"], "Arthur Exemplo")
        self.assertEqual(loaded[0]["texto"], "Contato com solicitante:")
        self.assertEqual(loaded[0]["imagens"], ["data/anexos_chamados/129071/img_abc123.png"])


if __name__ == "__main__":
    unittest.main()


