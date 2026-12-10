# -*- coding: utf-8 -*-
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

ROOT_DIR = Path(__file__).resolve().parent.parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from src.scrapers.citsmart_scraper import (
    clean_html_comment,
    download_comment_images,
    extract_comment_image_urls,
    fetch_citsmart_ticket_details,
    process_page,
)


def _make_empty_frame():
    """Cria um frame mockado sem linhas no DOM para isolar o caminho JSON."""
    frame = MagicMock()
    rows = MagicMock()
    rows.count.return_value = 0
    frame.locator.return_value = rows
    return frame


class TestCitSmartScraper(unittest.TestCase):
    """Valida a extração de grupo atual e comentários do JSON do CitSmart."""

    @patch("src.scrapers.citsmart_scraper._resolve_citsmart_user_and_device")
    def test_process_page_aceita_assignments_groupname_e_extrai_comentario(self, mock_resolve):
        mock_resolve.return_value = ("usuario.teste", "10.0.0.10", "EST-001")
        frame = _make_empty_frame()
        captured_tickets = [
            {
                "ticket_id": 128344,
                "assignments_groupname": "[N1] Manutenção",
                "ticket_requester": "Servidor Exemplo",
                "email_solicitante": "usuario.teste@mpms.mp.br",
                "ticket_creationdate_str": "2026-12-09T15:54:00.000Z",
                "ticket_description_long": "Impressora não responde na rede",
                "ticket_unit": "Unidade Teste",
                "ticket_ocorrencia": "<p>Aberto chamado Lettel: <strong>REQ-218568</strong></p>\n",
                "ticket_ocorrencia_dataregistro_br": "09/12/2026 15:54",
                "responsible_ocorrencia": "Tecnico Teste",
            }
        ]

        result = process_page(frame, captured_tickets, ad_conn=None, cache=None)

        self.assertEqual(len(result), 1)
        ticket = result[0]
        self.assertEqual(ticket["Chamado#"], "128344")
        comments = json.loads(ticket["Comentários"])
        self.assertEqual(len(comments), 1)
        self.assertEqual(comments[0]["data"], "09/12/2026 15:54")
        self.assertEqual(comments[0]["autor"], "Tecnico Teste")
        self.assertIn("REQ-218568", comments[0]["texto"])

    @patch("src.scrapers.citsmart_scraper._resolve_citsmart_user_and_device")
    def test_process_page_ignora_grupo_diferente_de_manutencao(self, mock_resolve):
        mock_resolve.return_value = ("usuario.teste", "", "")
        frame = _make_empty_frame()
        captured_tickets = [
            {
                "ticket_id": 999999,
                "assignments_groupname": "[N2] Infraestrutura",
                "ticket_requester": "Servidor Exemplo",
                "ticket_ocorrencia": "<p>Comentário de outro grupo</p>",
            }
        ]

        result = process_page(frame, captured_tickets, ad_conn=None, cache=None)
        self.assertEqual(result, [])

    @patch("src.scrapers.citsmart_scraper._resolve_citsmart_user_and_device")
    def test_process_page_mescla_comentario_novo_com_cache_sem_duplicar(self, mock_resolve):
        mock_resolve.return_value = ("usuario.teste", "10.0.0.10", "EST-001")
        frame = _make_empty_frame()
        cache = {
            "128893": {
                "ID do Cliente": "usuario.teste",
                "Unidade": "Unidade Teste",
                "Descrição": "Impressora sem rede",
                "IP_Origem": "10.0.0.10",
                "Hostname": "EST-001",
                "Comentários": json.dumps(
                    [
                        {
                            "data": "08/12/2026 10:00",
                            "autor": "Tecnico Anterior",
                            "texto": "Primeiro atendimento",
                        }
                    ],
                    ensure_ascii=False,
                ),
            }
        }
        captured_tickets = [
            {
                "ticket_id": 128893,
                "assignments_groupname": "[N1] Manutenção",
                "ticket_requester": "Servidor Exemplo",
                "ticket_ocorrencia": "<p>impressora n&atilde;o responde a rede</p>\n",
                "ticket_ocorrencia_dataregistro_br": "09/12/2026 17:22",
                "responsible_ocorrencia": "Tecnico Atual",
            }
        ]

        result = process_page(frame, captured_tickets, ad_conn=None, cache=cache)

        self.assertEqual(len(result), 1)
        comments = json.loads(result[0]["Comentários"])
        self.assertEqual(len(comments), 2)
        self.assertEqual(comments[0]["texto"], "Primeiro atendimento")
        self.assertEqual(comments[1]["texto"], "impressora não responde a rede")

    def test_clean_html_comment_preserva_quebras_de_linha(self):
        html_raw = "<p>Linha 1<br />Linha 2</p><p>Linha 3</p>"
        self.assertEqual(clean_html_comment(html_raw), "Linha 1\nLinha 2\nLinha 3")

    def test_extract_comment_image_urls_resolve_caminho_relativo(self):
        html_raw = (
            '<p>Contato com solicitante:<br />\n'
            '<img src="/citsmart/webmvc/api/v1/documents/b2b0dce5-f76c-4681-b108-a736dbe9f671" '
            'style="height:141px; width:873px" /></p>\n'
        )
        urls = extract_comment_image_urls(html_raw, base_url="https://suporte.mpms.mp.br")
        self.assertEqual(
            urls,
            ["https://suporte.mpms.mp.br/citsmart/webmvc/api/v1/documents/b2b0dce5-f76c-4681-b108-a736dbe9f671"],
        )

    def test_download_comment_images_salva_imagem_valida(self):
        mock_ctx = MagicMock()
        mock_resp = MagicMock()
        mock_resp.ok = True
        mock_resp.headers = {"content-type": "image/png"}
        mock_resp.body.return_value = b"\x89PNG\r\n\x1a\nfakepng"
        mock_ctx.request.get.return_value = mock_resp

        with tempfile.TemporaryDirectory() as tmpdir:
            saved = download_comment_images(
                mock_ctx,
                "129071",
                ["https://suporte.mpms.mp.br/citsmart/webmvc/api/v1/documents/abc-123"],
                output_root=Path(tmpdir),
            )
            self.assertEqual(len(saved), 1)
            self.assertTrue(Path(saved[0]).is_file())
            self.assertTrue(saved[0].endswith(".png"))

    @patch("src.scrapers.citsmart_scraper.download_comment_images")
    @patch("src.scrapers.citsmart_scraper._resolve_citsmart_user_and_device")
    def test_process_page_anexa_imagens_ao_comentario(self, mock_resolve, mock_download):
        mock_resolve.return_value = ("palomab", "10.0.0.20", "EST-002")
        mock_download.return_value = ["data/anexos_chamados/129071/img_abc123.png"]
        frame = _make_empty_frame()
        captured_tickets = [
            {
                "ticket_id": 129071,
                "assignments_groupname": "[N1] Manutenção",
                "ticket_requester": "Paloma Exemplo",
                "ticket_ocorrencia": '<p>Contato com solicitante:<br /><img src="/citsmart/webmvc/api/v1/documents/abc" /></p>',
                "ticket_ocorrencia_dataregistro_br": "10/12/2026 16:08",
                "responsible_ocorrencia": "Arthur Exemplo",
            }
        ]

        result = process_page(frame, captured_tickets, ad_conn=None, cache=None, browser_context=MagicMock())
        self.assertEqual(len(result), 1)
        comments = json.loads(result[0]["Comentários"])
        self.assertEqual(len(comments), 1)
        self.assertEqual(comments[0]["texto"], "Contato com solicitante:")
        self.assertEqual(comments[0]["imagens"], ["data/anexos_chamados/129071/img_abc123.png"])


    @patch("src.scrapers.citsmart_scraper.download_comment_images")
    def test_fetch_citsmart_ticket_details_retorna_descricao_com_quebras_e_todos_comentarios(self, mock_download):
        mock_download.return_value = ["data/anexos_chamados/129071/img_abc123.png"]

        resp_detail = MagicMock()
        resp_detail.ok = True
        resp_detail.json.return_value = {
            "descricao": "Boa tarde!<br><br>Primeiro parágrafo.<br><br>Segundo parágrafo."
        }

        resp_notes = MagicMock()
        resp_notes.ok = True
        resp_notes.json.return_value = [
            {
                "idOcorrencia": 761568,
                "dataRegistroStr": "2026-12-10",
                "horaregistro": "16:08",
                "registradoPorNomeUsuario": "Arthur Exemplo",
                "ocorrencia": '<p>Contato com solicitante:<br /><img src="/citsmart/webmvc/api/v1/documents/abc" /></p>',
            },
            {
                "idOcorrencia": 761405,
                "dataRegistroStr": "2026-12-10",
                "horaregistro": "15:28",
                "registradoPorNomeUsuario": "Arthur Exemplo",
                "ocorrencia": "<p>MPE-64604 e n&atilde;o pinga<br />ja foi reiniciado</p>",
            },
        ]

        mock_ctx = MagicMock()
        mock_ctx.request.post.side_effect = [resp_detail, resp_notes]

        desc, comments = fetch_citsmart_ticket_details(
            mock_ctx,
            "129071",
            assignment_id=837413,
            base_url="https://suporte.mpms.mp.br",
        )

        self.assertEqual(desc, "Boa tarde!\n\nPrimeiro parágrafo.\n\nSegundo parágrafo.")
        self.assertEqual(len(comments), 2)
        # Ordem cronológica: 15:28 primeiro, 16:08 depois
        self.assertEqual(comments[0]["data"], "10/12/2026 15:28")
        self.assertEqual(comments[0]["texto"], "MPE-64604 e não pinga\nja foi reiniciado")
        self.assertEqual(comments[1]["data"], "10/12/2026 16:08")
        self.assertEqual(comments[1]["imagens"], ["data/anexos_chamados/129071/img_abc123.png"])


if __name__ == "__main__":
    unittest.main()
