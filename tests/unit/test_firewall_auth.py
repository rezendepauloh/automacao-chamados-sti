import os
import sys
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

import requests

ROOT_DIR = Path(__file__).resolve().parent.parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from src.services.firewall_auth import (
    _extract_client_redirect,
    _parse_login_form,
    authenticate_fortigate_portal,
)


FGTAUTH_HTML = """
<!DOCTYPE html>
<html>
<head><title>Firewall - Autenticação</title></head>
<body>
  <form action="/" method="post">
    <input type="hidden" name="4Tredir" value="http://central.mpms.mp.br/otrs/index.pl">
    <input type="hidden" name="magic" value="050263298df9fc94">
    <input type="text" name="username" value="">
    <input type="password" name="password" value="">
    <input type="submit" value="Continue">
  </form>
</body>
</html>
"""

KEEPALIVE_HTML = """
<!DOCTYPE html>
<html>
<head><title>Firewall Authentication Keepalive Window</title></head>
<body>
  <p>Authentication Succeeded. Keepalive active.</p>
</body>
</html>
"""


def _mock_response(url: str, text: str, status_code: int = 200) -> MagicMock:
    resp = MagicMock(spec=requests.Response)
    resp.url = url
    resp.text = text
    resp.status_code = status_code
    return resp


class TestFirewallAuth(unittest.TestCase):
    def test_parse_login_form_preserves_hidden_fields(self):
        parsed = _parse_login_form(
            FGTAUTH_HTML,
            "https://10.111.144.1:1003/fgtauth?050263298df9fc94",
            "usuario_teste",
            "senha_teste",
        )
        self.assertIsNotNone(parsed)
        post_url, payload = parsed
        self.assertEqual(post_url, "https://10.111.144.1:1003/")
        self.assertEqual(payload["magic"], "050263298df9fc94")
        self.assertEqual(payload["4Tredir"], "http://central.mpms.mp.br/otrs/index.pl")
        self.assertEqual(payload["username"], "usuario_teste")
        self.assertEqual(payload["password"], "senha_teste")

    def test_extract_client_redirect_meta_and_js(self):
        meta_html = '<meta http-equiv="refresh" content="0;url=https://10.111.144.1:1003/fgtauth?abc123">'
        self.assertEqual(
            _extract_client_redirect(meta_html, "http://central.mpms.mp.br/"),
            "https://10.111.144.1:1003/fgtauth?abc123",
        )
        js_html = '<script>window.location="https://10.111.144.1:1003/fgtauth?xyz789";</script>'
        self.assertEqual(
            _extract_client_redirect(js_html, "http://central.mpms.mp.br/"),
            "https://10.111.144.1:1003/fgtauth?xyz789",
        )

    def test_authenticate_fortigate_portal_success_first_attempt(self):
        session = MagicMock(spec=requests.Session)
        session.headers = {}
        session.get.return_value = _mock_response(
            "https://10.111.144.1:1003/fgtauth?050263298df9fc94",
            FGTAUTH_HTML,
        )
        session.post.return_value = _mock_response(
            "https://10.111.144.1:1003/keepalive?050263298df9fc94",
            KEEPALIVE_HTML,
        )

        with patch.dict(os.environ, {"FIREWALL_AUTH_ENABLED": "true"}, clear=False):
            result = authenticate_fortigate_portal(
                target_url="https://central.mpms.mp.br/otrs/index.pl",
                username="usuario_teste",
                password="senha_teste",
                session=session,
            )

        self.assertTrue(result.authenticated)
        self.assertTrue(result.portal_detected)
        self.assertEqual(result.attempts, 1)
        session.post.assert_called_once()

    @patch("src.services.firewall_auth.time.sleep", return_value=None)
    def test_authenticate_fortigate_portal_retries_when_first_post_still_fgtauth(self, _mock_sleep):
        session = MagicMock(spec=requests.Session)
        session.headers = {}
        session.get.return_value = _mock_response(
            "https://10.111.144.1:1003/fgtauth?050263298df9fc94",
            FGTAUTH_HTML,
        )
        session.post.side_effect = [
            _mock_response("https://10.111.144.1:1003/fgtauth?050263298df9fc94", FGTAUTH_HTML),
            _mock_response("https://10.111.144.1:1003/keepalive?050263298df9fc94", KEEPALIVE_HTML),
        ]

        with patch.dict(os.environ, {"FIREWALL_AUTH_ENABLED": "true"}, clear=False):
            result = authenticate_fortigate_portal(
                target_url="https://central.mpms.mp.br/otrs/index.pl",
                username="usuario_teste",
                password="senha_teste",
                max_attempts=3,
                session=session,
            )

        self.assertTrue(result.authenticated)
        self.assertTrue(result.portal_detected)
        self.assertEqual(result.attempts, 2)
        self.assertEqual(session.post.call_count, 2)

    def test_authenticate_fortigate_portal_no_portal_detected(self):
        session = MagicMock(spec=requests.Session)
        session.headers = {}
        session.get.return_value = _mock_response(
            "https://central.mpms.mp.br/otrs/index.pl",
            "<html><body>OTRS Login</body></html>",
        )

        with patch.dict(os.environ, {"FIREWALL_AUTH_ENABLED": "true"}, clear=False):
            result = authenticate_fortigate_portal(
                target_url="https://central.mpms.mp.br/otrs/index.pl",
                username="usuario_teste",
                password="senha_teste",
                session=session,
            )

        self.assertFalse(result.authenticated)
        self.assertFalse(result.portal_detected)
        session.post.assert_not_called()

    def test_authenticate_fortigate_portal_disabled_via_env(self):
        with patch.dict(os.environ, {"FIREWALL_AUTH_ENABLED": "false"}, clear=False):
            result = authenticate_fortigate_portal(
                target_url="https://central.mpms.mp.br/otrs/index.pl",
                username="usuario_teste",
                password="senha_teste",
            )

        self.assertFalse(result.authenticated)
        self.assertFalse(result.portal_detected)
        self.assertEqual(result.attempts, 0)

    def test_otrs_client_triggers_firewall_reauth_on_connection_error(self):
        from src.scrapers.otrs_scraper_fast import OTRSClient

        client = OTRSClient(
            base_url="https://central.mpms.mp.br",
            username="usuario_teste",
            password="senha_teste",
        )

        ok_resp = _mock_response("https://central.mpms.mp.br/otrs/index.pl?Action=AgentDashboard", "<html>Dashboard</html>")
        first_session = MagicMock(spec=requests.Session)
        first_session.post.side_effect = requests.exceptions.ConnectionError("RemoteDisconnected")
        second_session = MagicMock(spec=requests.Session)
        second_session.post.return_value = ok_resp

        client.session = first_session
        with patch.object(client, "_try_firewall_reauth", return_value=True) as mock_reauth, \
             patch.object(client, "_build_session", return_value=second_session):
            logged = client.login()

        self.assertTrue(logged)
        self.assertTrue(client.authenticated)
        mock_reauth.assert_called_once()
        second_session.post.assert_called_once()


if __name__ == "__main__":
    unittest.main()
