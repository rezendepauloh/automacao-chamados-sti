#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Servidor local de demonstração (FastAPI + PWA Offline) com banco SQLite temporário
e dados 100% mockados — sem tocar no .env real nem no PostgreSQL de produção.

Uso:
    python scripts/run_pwa_mock.py
"""

import os
import secrets
import sqlite3
import sys
import tempfile
from pathlib import Path
from unittest.mock import patch

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

try:
    import pandas  # noqa: F401
except ImportError:
    import tests.test_helpers  # noqa: F401


def _seed_mock_db(db_path: Path) -> None:
    from src.database.cron_db import setup_cron_tables
    from src.database.impressoras_db import setup_impressoras_table
    from src.database.ramais_db import setup_ramais_table
    from src.database.sccm_db import setup_sccm_tables
    from src.database.tickets_db import setup_database
    from src.database.unidades_db import setup_unidades_tables

    def _connect():
        return sqlite3.connect(db_path)

    with (
        patch("src.database.connection.get_connection", side_effect=_connect),
        patch("src.database.tickets_db.get_connection", side_effect=_connect),
        patch("src.database.cron_db.get_connection", side_effect=_connect),
        patch("src.database.impressoras_db.get_connection", side_effect=_connect),
        patch("src.database.ramais_db.get_connection", side_effect=_connect),
        patch("src.database.unidades_db.get_connection", side_effect=_connect),
        patch("src.database.sccm_db.get_connection", side_effect=_connect),
        patch("src.database.connection.DB_TYPE", "sqlite"),
        patch("src.database.cron_db.DB_TYPE", "sqlite"),
        patch("src.database.sccm_db.DB_TYPE", "sqlite"),
    ):
        setup_database()
        setup_cron_tables(force=True)
        setup_impressoras_table()
        setup_ramais_table()
        setup_unidades_tables()
        setup_sccm_tables()

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()

    mock_tickets = [
        (
            "2026101", "2026-12-24 08:15:00", "Impressora sem comunicação na fila",
            "Campo Grande - Sede", "STI", "Sede", "usuario.mock1", "usuario.mock1",
            "Equipamento exibe status offline após reinício.", "Impressora", "10.0.10.15",
            "Aberto", "2026-12-24 08:40:00", "OTRS", "Em triagem",
            "https://otrs.example.invalid/ticket/2026101", "EST-MOCK-01", 0, 0,
        ),
        (
            "INC-882", "2026-12-23 14:20:00", "Instalação de certificado digital",
            "Dourados", "1a PJ", "Dourados", "usuario.mock2", "usuario.mock2",
            "Solicita configuração do token A3 na estação.", "Certificado", "10.0.20.42",
            "Aberto", "2026-12-24 09:05:00", "CitSmart", "Aguardando retorno",
            "https://citsmart.example.invalid/882", "EST-MOCK-02", 0, 0,
        ),
        (
            "2026090", "2026-12-22 10:00:00", "Lentidão ao abrir rede compartilhada",
            "Três Lagoas", "2a PJ", "Três Lagoas", "usuario.mock3", "usuario.mock3",
            "Mapeamento de pasta demora mais de 30s.", "Rede", "10.0.30.18",
            "Fechado", "2026-12-22 15:30:00", "OTRS", "DNS ajustado",
            "https://otrs.example.invalid/ticket/2026090", "EST-MOCK-03", 0, 0,
        ),
    ]
    cur.executemany(
        """
        INSERT INTO chamados (
            id, data_criacao, titulo, cidade_predio, unidade, localidade_fisica,
            usuario, id_cliente, descricao, tag, ip_origem, status, data_atualizacao,
            base, andamento, link, hostname, tag_manual, dados_manuais
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        mock_tickets,
    )
    cur.executemany(
        "INSERT INTO comentarios (chamado_id, data, autor, texto) VALUES (?, ?, ?, ?)",
        [
            ("2026101", "2026-12-24 08:25:00", "Analista Demo", "Verificado spooler e fila."),
            ("INC-882", "2026-12-24 09:00:00", "Analista Demo", "Driver SafeNet reinstalado."),
        ],
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS central_telefonica (
            ramal TEXT, nome TEXT, localidade TEXT, setor TEXT, tipo TEXT, ip TEXT, mac TEXT
        )
        """
    )
    cur.executemany(
        "INSERT INTO central_telefonica VALUES (?, ?, ?, ?, ?, ?, ?)",
        [
            ("4100", "Bancada STI", "Sede", "STI", "8028", "10.10.1.5", "00:11:22:33:44:01"),
            ("4101", "Suporte Remoto", "Sede", "STI", "8028", "10.10.1.6", "00:11:22:33:44:02"),
        ],
    )
    cur.execute(
        """
        INSERT INTO impressoras (nome, servidor, tipo, modelo, localizacao, ip_host, status, total_paginas, filas_relacionadas, detalhes_extra, data_atualizacao)
        VALUES ('IMP-DEMO-01', 'PRINTSRV-DEMO', 'MFD', 'Lexmark MX', 'Sede', '10.10.2.15', 'OK', 45210, 'Fila_Demo', '', '2026-12-24 08:00:00')
        """
    )
    cur.executemany(
        "INSERT INTO ramais_mpms (localidade, setor_nome, telefone_ramal, tipo, data_atualizacao) VALUES (?, ?, ?, ?, ?)",
        [
            ("Sede", "Bancada STI", "4100", "Interno", "2026-12-24"),
            ("Sede", "Central de Atendimento", "4101", "Interno", "2026-12-24"),
            ("Dourados", "1a Promotoria", "5200", "Interno", "2026-12-24"),
        ],
    )
    cur.executemany(
        "INSERT INTO unidades (cidade, tipo, setor, sigla, titular, unidade_predio, telefone, url, origem, data_atualizacao) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [
            ("Campo Grande", "Sede", "STI", "STI", "Titular Demo", "Prédio Sede", "4100", "https://example.invalid/sti", "mock", "2026-12-24"),
            ("Dourados", "Comarca", "1a PJ", "1PJ-DOU", "Titular Demo 2", "Fórum Dourados", "5200", "https://example.invalid/dou", "mock", "2026-12-24"),
        ],
    )
    cur.execute(
        "INSERT INTO sccm_cache_devices (resource_id, name, last_logon_user, ip_addresses, model, operating_system, client_active) VALUES ('9001', 'EST-MOCK-01', 'usuario.mock1', '10.0.10.15', 'Lenovo M70q', 'Windows 11', 1)"
    )
    conn.commit()
    conn.close()


def main() -> None:
    import uvicorn

    port = int(os.getenv("BANCADA_API_PORT", "8510"))
    api_key = os.getenv("BANCADA_API_KEY", "").strip()
    if len(api_key) < 16:
        api_key = f"mock_{secrets.token_urlsafe(20)}"

    os.environ["DB_TYPE"] = "sqlite"
    os.environ["BANCADA_API_KEY"] = api_key
    os.environ["BANCADA_API_DOCS_ENABLED"] = "true"

    with tempfile.TemporaryDirectory(prefix="bancada_pwa_mock_") as tmp:
        db_path = Path(tmp) / "mock.db"
        _seed_mock_db(db_path)

        def _connect():
            return sqlite3.connect(db_path)

        with (
            patch("src.database.connection.get_connection", side_effect=_connect),
            patch("src.database.tickets_db.get_connection", side_effect=_connect),
            patch("src.database.cron_db.get_connection", side_effect=_connect),
            patch("src.database.impressoras_db.get_connection", side_effect=_connect),
            patch("src.database.ramais_db.get_connection", side_effect=_connect),
            patch("src.database.unidades_db.get_connection", side_effect=_connect),
            patch("src.database.sccm_db.get_connection", side_effect=_connect),
            patch("src.api.service.get_connection", side_effect=_connect),
            patch("src.database.connection.DB_TYPE", "sqlite"),
            patch("src.database.cron_db.DB_TYPE", "sqlite"),
            patch("src.database.sccm_db.DB_TYPE", "sqlite"),
        ):
            from src.api.app import create_app

            print("=" * 64)
            print("  Bancada STI — Preview Local FastAPI + PWA Offline (MOCK)")
            print(f"  PWA:     http://127.0.0.1:{port}/")
            print(f"  OpenAPI: http://127.0.0.1:{port}/docs")
            print(f"  Health:  http://127.0.0.1:{port}/health")
            print(f"  API Key: {api_key}")
            print("=" * 64)
            uvicorn.run(create_app(), host="127.0.0.1", port=port, log_level="info")


if __name__ == "__main__":
    main()
