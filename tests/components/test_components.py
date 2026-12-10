# -*- coding: utf-8 -*-
"""
Testes unitários de componentes visuais e abas (src.components.* e src.tabs.*).
Valida metric_cards, subtabs, status_banner, mapas dijkstra e utilitários de interface.
"""

import sys
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

ROOT_DIR = Path(__file__).resolve().parent.parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import tests.test_helpers
from src.components.status_banner import check_orquestrador_running, read_last_log_lines
from src.tabs.fiscalizacao import _formatar_texto_portaria
from src.tabs.mapas import calculate_dijkstra_route, get_image_base64
from src.tabs.plantoes import is_bancada_member
from src.tabs.sccm import format_sccm_datetime, parse_sccm_datetime
from src.tabs.redistribuicao import build_preparo_report_html
from src.tabs.links_faqs import (
    parse_sharepoint_content,
    format_file_size,
    scan_video_faqs,
    scan_image_faqs
)

class TestComponentsAndTabs(unittest.TestCase):
    def test_format_sccm_datetime(self):
        """Valida conversão de datas WMI e ISO do SCCM para formato brasileiro DD/MM/AAAA HH:MM:SS e datetime nativo."""
        # WMI CIM DateTime (YYYYMMDDHHmmss.microsec+tz)
        wmi_val = "20260929080059.657000+***"
        self.assertEqual(format_sccm_datetime(wmi_val), "29/09/2026 08:00:59")
        parsed_wmi = parse_sccm_datetime(wmi_val)
        self.assertIsNotNone(parsed_wmi)
        self.assertEqual(parsed_wmi.year, 2026)
        self.assertEqual(parsed_wmi.month, 9)
        self.assertEqual(parsed_wmi.day, 29)

        # ISO 8601
        iso_val = "2026-09-29T16:30:00"
        self.assertEqual(format_sccm_datetime(iso_val), "29/09/2026 16:30:00")
        parsed_iso = parse_sccm_datetime(iso_val)
        self.assertIsNotNone(parsed_iso)
        self.assertEqual(parsed_iso.hour, 16)
        self.assertEqual(parsed_iso.minute, 30)

        # Valores vazios ou nulos
        self.assertEqual(format_sccm_datetime(None), "-")
        self.assertEqual(format_sccm_datetime(""), "-")
        self.assertIsNone(parse_sccm_datetime(None))
        self.assertIsNone(parse_sccm_datetime(""))
    def test_status_banner_functions(self):
        """Valida leitura de logs e verificação do status do orquestrador."""
        is_running = check_orquestrador_running()
        self.assertIsInstance(is_running, bool)

        logs = read_last_log_lines(5)
        self.assertIsInstance(logs, str)

    def test_formatar_texto_portaria(self):
        """Valida realce de servidores designados em texto de portarias."""
        texto = "Designar o servidor Servidor Modelo da Silva para comissão técnica."
        destacado = _formatar_texto_portaria(texto, nomes_destacar=["Servidor Modelo da Silva"])
        self.assertIn("🟢 Servidor Modelo da Silva", destacado)

    def test_calculate_dijkstra_route_empty(self):
        """Valida que grafo vazio não falha no cálculo de rotas do mapa."""
        caminhos_vazios = {"nós": [], "arestas": []}
        start = {"pavimento_id": 0, "x": 0, "y": 0}
        end = {"pavimento_id": 0, "x": 10, "y": 10}
        rota = calculate_dijkstra_route(caminhos_vazios, start, end)
        self.assertEqual(rota, [])

    def test_get_image_base64_nonexistent(self):
        """Valida retorno seguro ao buscar imagem inexistente para planta de mapa."""
        b64 = get_image_base64(Path("arquivo_inexistente_123.png"))
        self.assertEqual(b64, "")

    def test_is_bancada_member(self):
        """Valida identificação de membros cadastrados da bancada técnica."""
        from src.services.member_matcher import BANCADA_MEMBROS
        if BANCADA_MEMBROS:
            primeiro = BANCADA_MEMBROS[0]["nome"]
            self.assertTrue(is_bancada_member(primeiro))
        self.assertFalse(is_bancada_member("Usuário Inexistente Qualquer"))

    def test_faq_format_file_size(self):
        """Valida a conversão correta de bytes para KB, MB e GB."""
        self.assertEqual(format_file_size(500), "0.5 KB")
        self.assertEqual(format_file_size(1024 * 1024 * 5), "5.0 MB")
        self.assertEqual(format_file_size(1024 * 1024 * 1024 * 2), "2.00 GB")

    def test_faq_parse_sharepoint_content_image_plugin(self):
        """Valida substituição de div.imagePlugin por figure e link com abertura no SharePoint."""
        raw_html = '''
        <p>Texto anterior</p>
        <div class="imagePlugin hasCaption" data-captiontext="Legenda de Teste" data-imageurl="/sites/teste/foto.jpg">
            <div>interior</div>
        </div>
        <p>Texto posterior</p>
        '''
        parsed = parse_sharepoint_content(raw_html)
        self.assertIn("https://ministeriopublicoms.sharepoint.com/sites/teste/foto.jpg", parsed)
        self.assertIn("Legenda de Teste", parsed)
        self.assertIn("sp-img-card", parsed)
        self.assertNotIn("imagePlugin", parsed)

    def test_faq_parse_sharepoint_content_clean_author_and_icons(self):
        """Valida remoção do cabeçalho de autoria e tags de ícones quebrados <i>."""
        raw_html = '''
        <div>Autor Exemplo Published 10/05/2024</div>
        <p>Passo 1: Conecte o cabo <i class="ms-Icon ms-Icon--Plug"></i></p>
        '''
        parsed = parse_sharepoint_content(raw_html)
        self.assertNotIn("Autor Exemplo", parsed)
        self.assertNotIn("<i", parsed)
        self.assertIn("Passo 1: Conecte o cabo", parsed)

    def test_faq_parse_sharepoint_content_video_controldata(self):
        """Valida que controldata com vídeo SharePoint é convertido em tag <video>."""
        raw_html = '''
        <div data-sp-controldata='{"properties": {"file": "/sites/dit/video.mp4"}}'>
            Vídeo incorporado
        </div>
        '''
        parsed = parse_sharepoint_content(raw_html)
        self.assertIn("<video", parsed)
        self.assertIn("https://ministeriopublicoms.sharepoint.com/sites/dit/video.mp4", parsed)

    def test_faq_parse_sharepoint_content_sp_video_embed(self):
        """Valida conversão de div.sp-video-embed em card visual de vídeo."""
        raw_html = '''
        <div class="sp-video-embed" data-videourl="https://ministeriopublicoms.sharepoint.com/sites/dit/teste.mp4" data-videotitle="Tutorial Teste">
        </div>
        '''
        parsed = parse_sharepoint_content(raw_html)
        self.assertTrue("<video" in parsed or "sp-img-card" in parsed or "sp-video-card" in parsed)
        self.assertIn("Tutorial Teste", parsed)

    def test_faq_scan_directories_empty_or_nonexistent(self):
        """Valida comportamento seguro ao varrer pastas inexistentes."""
        nonexistent = Path("/caminho/completamente/inexistente/xyz_123")
        self.assertEqual(scan_video_faqs(nonexistent), [])
        self.assertEqual(scan_image_faqs(nonexistent), [])

    def test_build_preparo_report_html_doacao_and_baixa_observations(self):
        """Valida que o relatório HTML de preparo inclui memória RAM e observação de entrega completa para máquinas de qualquer movimentação."""
        import pandas as pd

        # 1. Quando há máquinas de Doação e Baixa com RAM e SSD, deve incluir a coluna de Memória RAM e observações
        df_doacao_baixa = pd.DataFrame([
            {
                "patrimonio": "080111",
                "modelo": "OptiPlex 7050",
                "serial_number": "ABC1234",
                "equipamento": "Computador",
                "tipo_movimentacao": "Doação",
                "data_movimentacao": "2026-10-29",
                "chamado": "12345",
                "memoria_ram": "16 GB (2x 8GB)",
                "ssd": "240GB",
                "motivo_baixa": "",
            },
            {
                "patrimonio": "070222",
                "modelo": "ThinkCentre M90",
                "serial_number": "XYZ9876",
                "equipamento": "Computador",
                "tipo_movimentacao": "Baixa",
                "data_movimentacao": "2026-10-29",
                "chamado": "12345",
                "memoria_ram": "8 GB (1x 8GB)",
                "ssd": "",
                "motivo_baixa": "Placa-mãe oxidada",
            },
        ])
        subject, html_out, has_obs = build_preparo_report_html("2026-10-29", df_doacao_baixa)
        self.assertTrue(has_obs)
        self.assertIn("29/10/2026", subject)
        self.assertIn("Memória RAM", html_out)
        self.assertIn("16 GB (2x 8GB)", html_out)
        self.assertIn("8 GB (1x 8GB)", html_out)
        self.assertIn("Observação (Doação):", html_out)
        self.assertIn("Observação (Baixa):", html_out)
        self.assertIn("entregues completas", html_out)
        self.assertIn("HD/SSD", html_out)
        self.assertIn("memórias RAM", html_out)
        self.assertIn("Nota de Conferência e Entrega", html_out)

        # 2. Quando há máquinas de Redistribuição, agora também inclui a nota de resguardo de entrega completa
        df_redist = pd.DataFrame([
            {
                "patrimonio": "090333",
                "modelo": "ThinkCentre M70q",
                "serial_number": "LEN5555",
                "equipamento": "Computador",
                "tipo_movimentacao": "Redistribuição",
                "data_movimentacao": "2026-10-29",
                "chamado": "12346",
                "memoria_ram": "16 GB (2x 8GB)",
                "ssd": "256GB",
                "motivo_baixa": "",
            }
        ])
        _, html_redist, has_obs_redist = build_preparo_report_html("2026-10-29", df_redist)
        self.assertTrue(has_obs_redist)
        self.assertIn("Observação (Redistribuição):", html_redist)
        self.assertIn("Nota de Conferência e Entrega (Redistribuição)", html_redist)

        # 3. Quando há apenas periféricos (não-computadores), não deve incluir a nota de máquinas
        df_periferico = pd.DataFrame([
            {
                "patrimonio": "099888",
                "modelo": "BioMini Plus 2",
                "serial_number": "BIO111",
                "equipamento": "Leitor biométrico",
                "tipo_movimentacao": "Redistribuição",
                "data_movimentacao": "2026-10-29",
                "chamado": "12347",
                "memoria_ram": "",
                "ssd": "",
                "motivo_baixa": "",
            }
        ])
        _, html_perif, has_obs_perif = build_preparo_report_html("2026-10-29", df_periferico)
        self.assertFalse(has_obs_perif)
        self.assertNotIn("Nota de Conferência e Entrega", html_perif)

    def test_streamlit_button_logging_and_flush(self):
        """Valida que cliques de botões acionam logging para sys.stdout e usam flush."""
        import io
        import logging
        import streamlit as st
        from src.config import setup_streamlit_button_logging

        # Salva referência original
        prev_btn = st.delta_generator.DeltaGenerator._button
        had_patched = getattr(st, "_bancada_logging_patched", False)

        try:
            # Simula botão original retornando True (clicado)
            if hasattr(st, "_bancada_logging_patched"):
                delattr(st, "_bancada_logging_patched")
            st.delta_generator.DeltaGenerator._button = lambda self, label, *args, **kwargs: True

            ui_logger = setup_streamlit_button_logging()
            self.assertTrue(getattr(st, "_bancada_logging_patched", False))

            captured_stdout = io.StringIO()
            test_handler = logging.StreamHandler(captured_stdout)
            ui_logger.addHandler(test_handler)

            with patch("sys.stdout", captured_stdout):
                st.delta_generator.DeltaGenerator._button(
                    st.sidebar, "Test Button Click", key="btn_test_unit"
                )

            output = captured_stdout.getvalue()
            self.assertIn("Botão acionado: Test Button Click (key='btn_test_unit')", output)
            self.assertIn("[Botão acionado] Test Button Click (key='btn_test_unit')", output)
        finally:
            st.delta_generator.DeltaGenerator._button = prev_btn
            if had_patched:
                st._bancada_logging_patched = True
            elif hasattr(st, "_bancada_logging_patched"):
                delattr(st, "_bancada_logging_patched")

    def test_build_chamados_html_report_includes_comments_and_notes(self):
        """Valida que a exportação HTML de chamados filtrados inclui metadados, andamento e comentários."""
        import pandas as pd
        from src.tabs.chamados import build_chamados_html_report

        df = pd.DataFrame([{
            "id": "46467326",
            "base": "OTRS",
            "status": "Aberto",
            "tag": "MUDANÇA",
            "titulo": "Alteração de Leiaute <Teste>",
            "cidade_predio": "Campo Grande - Rua da Paz",
            "unidade": "66ª PJCGR",
            "localidade_fisica": "Rua da Paz",
            "usuario": "Usuario Teste",
            "data_criacao": "2026-11-17 09:00:00",
            "data_atualizacao": "2026-11-17 10:00:00",
            "hostname": "PGJ-56798",
            "ip_origem": "172.20.5.151",
            "link": "https://central.mpms.mp.br/otrs/index.pl?TicketID=1",
            "descricao": "Descrição detalhada do chamado",
            "andamento": "Anotação técnica de andamento",
        }])
        comments = {
            "46467326": [
                {"data": "17/11/2026 10:15", "autor": "Analista STI", "texto": "Elétrica e lógica ok"}
            ]
        }
        html_out = build_chamados_html_report(df, comments)
        self.assertIn("Relatório de Chamados (<span id='visibleCount'>1</span> de 1)", html_out)
        self.assertIn("#46467326", html_out)
        self.assertIn("Alteração de Leiaute &lt;Teste&gt;", html_out)
        self.assertIn("Descrição detalhada do chamado", html_out)
        self.assertIn("Anotação técnica de andamento", html_out)
        self.assertIn("Analista STI", html_out)
        self.assertIn("Elétrica e lógica ok", html_out)
        self.assertIn("17/11/2026 09:00:00", html_out)
        self.assertIn("17/11/2026 10:00:00", html_out)
        self.assertIn("id=\"filterLoc\"", html_out)
        self.assertIn("id=\"filterUser\"", html_out)
        self.assertIn("id=\"filterBase\"", html_out)
        self.assertIn("id=\"filterTag\"", html_out)
        self.assertIn("data-base='OTRS'", html_out)
        self.assertIn("data-tag='MUDANÇA'", html_out)

    def test_build_entrega_dmp_report_html_and_barcode_callback(self):
        """Valida o relatório HTML de recebimento do DMP e o callback de bipagem por código de barras."""
        import pandas as pd
        import streamlit as st
        from src.tabs.redistribuicao import (
            build_entrega_dmp_report_html,
            _on_entrega_dmp_barcode_scanned,
        )

        df_ent = pd.DataFrame([
            {
                "patrimonio": "55477",
                "modelo": "Lenovo M70q Gen 2",
                "serial_number": "SN55477",
                "equipamento": "Computador",
                "tipo_movimentacao": "Baixa",
                "data_entrega": "2026-11-17",
                "memoria_ram": "8 GB",
                "ssd": "Sem SSD",
                "origem_unidade": "17a PJCGR",
                "observacoes": "Entregue sem disco conforme chamado",
            }
        ])
        subject, html_out, has_machines = build_entrega_dmp_report_html("2026-11-17", df_ent)
        self.assertTrue(has_machines)
        self.assertIn("[DMP -> BANCADA]", subject)
        self.assertIn("17/11/2026", subject)
        self.assertIn("55477", html_out)
        self.assertIn("17a PJCGR", html_out)
        self.assertIn("Entregue sem disco conforme chamado", html_out)
        self.assertIn("Nota de Recebimento", html_out)

        # Valida callback do leitor de código de barras (HID) sem duplicação
        st.session_state["entrega_dmp_patrimonios_text"] = "43188"
        st.session_state["entrega_dmp_barcode_input"] = "55477"
        _on_entrega_dmp_barcode_scanned()
        self.assertEqual(st.session_state["entrega_dmp_patrimonios_text"], "43188\n55477")
        self.assertEqual(st.session_state["entrega_dmp_barcode_input"], "")

        # Repetir o mesmo código não duplica
        st.session_state["entrega_dmp_barcode_input"] = "55477"
        _on_entrega_dmp_barcode_scanned()
        self.assertEqual(st.session_state["entrega_dmp_patrimonios_text"], "43188\n55477")

    def test_show_ticket_details_modal_renders_sam_dates_and_na_fallback(self):
        """Valida renderização do modal de chamados com sAMAccountName, datas BR, fallback N/A e accordions reposicionados."""
        from contextlib import nullcontext
        import streamlit as st
        from src.tabs.chamados import show_ticket_details

        markdown_calls = []
        expander_calls = []

        def _fake_columns(n):
            return [nullcontext() for _ in range(n if isinstance(n, int) else len(n))]

        def _fake_expander(label, *args, **kwargs):
            expander_calls.append(label)
            return nullcontext()

        sample_row = {
            "id": "125729",
            "titulo": "Meu computador está reiniciando sozinho do nada",
            "usuario": "Bruna Luciano De Freitas Santos",
            "id_cliente": "",
            "localidade_fisica": "Campo Grande - PGJ",
            "base": "CitSmart",
            "status": "Aberto",
            "tag": "MONITOR",
            "ip_origem": "",
            "hostname": "",
            "data_criacao": "2026-11-19 09:30:00",
            "data_atualizacao": "2026-11-19 12:15:42",
            "descricao": "Reiniciando durante o uso.",
            "andamento": "Ver o computador da Bruna.",
            "link": "https://citsmart.mpms.mp.br/request?idRequest=125729",
        }

        target_fn = getattr(show_ticket_details, "__wrapped__", show_ticket_details)

        with patch("src.tabs.chamados.get_ticket_by_id", return_value=sample_row), \
             patch("src.tabs.chamados.get_comments_by_ticket", return_value=[]), \
             patch("src.tabs.chamados.resolve_ticket_device_and_user", return_value={
                 "sam_account_name": "bruna.santos",
                 "display_name": "Bruna Luciano de Freitas Santos",
                 "ip_origem": "",
                 "hostname": "",
             }), \
             patch("src.tabs.chamados.update_ticket_client_id"), \
             patch("src.tabs.chamados.update_ticket_device_info"), \
             patch("src.auth.is_admin", return_value=True), \
             patch.object(st, "columns", side_effect=_fake_columns), \
             patch.object(st, "expander", side_effect=_fake_expander), \
             patch.object(st, "markdown", side_effect=lambda txt, **kw: markdown_calls.append(str(txt))), \
             patch.object(st, "selectbox", return_value="MONITOR"), \
             patch.object(st, "text_input", return_value=""), \
             patch.object(st, "text_area", return_value=""), \
             patch.object(st, "button", return_value=False), \
             patch.object(st, "link_button"), \
             patch.object(st, "text"):
            target_fn("125729")

        joined_md = "\n".join(markdown_calls)
        self.assertIn("Bruna Luciano De Freitas Santos (`bruna.santos`)", joined_md)
        self.assertIn("**IP de Origem:** `N/A`", joined_md)
        self.assertIn("**Hostname:** `N/A`", joined_md)
        self.assertIn("**Criado em:** `19/11/2026 09:30:00`", joined_md)
        self.assertIn("**Atualizado em:** `19/11/2026 12:15:42`", joined_md)

        self.assertTrue(any("✏️ Editar Título do Chamado" in lbl for lbl in expander_calls))
        self.assertTrue(any("📍 Editar Localização Manual" in lbl for lbl in expander_calls))
        self.assertIn("bancada-card-acc", joined_md)
        self.assertIn("#1 (Descrição)", joined_md)
        self.assertIn("19/11/2026 09:30:00", joined_md)

if __name__ == "__main__":
    unittest.main()
