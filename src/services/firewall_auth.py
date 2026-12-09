"""Serviço de autenticação reativa para portal cativo FortiGate (fgtauth).

Quando o firewall corporativo encerra a sessão do host (causando quedas de
conexão como ``RemoteDisconnected`` ou ``Empty reply from server`` em HTTPS),
este módulo sonda uma URL HTTP para capturar o redirecionamento dinâmico do
FortiGate (``/fgtauth?<magic>``), lê dinamicamente todos os campos ocultos do
formulário HTML (``magic``, ``4Tredir``, etc.) e submete as credenciais
configuradas no ambiente (``FIREWALL_AUTH_USER`` / ``FIREWALL_AUTH_PASSWORD``,
com fallback para ``USERNAME`` / ``PASSWORD`` do ``config.py``).
"""

from __future__ import annotations

import logging
import os
import re
import time
from dataclasses import dataclass
from html.parser import HTMLParser
from urllib.parse import urljoin, urlparse

import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

logger = logging.getLogger(__name__)

_META_REFRESH_RE = re.compile(
    r'content\s*=\s*["\'][^"\']*url\s*=\s*([^"\';\s]+)',
    re.IGNORECASE,
)
_JS_LOCATION_RE = re.compile(
    r'(?:window\.location(?:\.href)?|location\.href|location\.replace)\s*(?:=|\()\s*["\']([^"\']+)["\']',
    re.IGNORECASE,
)


@dataclass
class FirewallAuthResult:
    """Resultado estruturado da tentativa de autenticação no portal cativo."""

    authenticated: bool
    portal_detected: bool
    attempts: int
    message: str
    portal_url: str = ""


def _is_truthy(value: str | None, default: bool = True) -> bool:
    if value is None or value.strip() == "":
        return default
    return value.strip().lower() not in {"0", "false", "no", "off", "nao", "não"}


def is_firewall_auth_enabled() -> bool:
    """Indica se a reautenticação automática do firewall está habilitada."""
    return _is_truthy(os.getenv("FIREWALL_AUTH_ENABLED"), default=True)


def _resolve_credentials(
    username: str | None = None,
    password: str | None = None,
) -> tuple[str, str]:
    """Resolve credenciais do firewall priorizando parâmetros, env dedicada e config."""
    user = username or os.getenv("FIREWALL_AUTH_USER", "").strip()
    pwd = password or os.getenv("FIREWALL_AUTH_PASSWORD", "")

    if not user or not pwd:
        try:
            from src.config import PASSWORD as CFG_PASSWORD
            from src.config import USERNAME as CFG_USERNAME

            user = user or (CFG_USERNAME or "").strip()
            pwd = pwd or (CFG_PASSWORD or "")
        except Exception:
            try:
                from config import PASSWORD as CFG_PASSWORD
                from config import USERNAME as CFG_USERNAME

                user = user or (CFG_USERNAME or "").strip()
                pwd = pwd or (CFG_PASSWORD or "")
            except Exception:
                pass

    return user, pwd


def _build_probe_urls(target_url: str | None = None, probe_url: str | None = None) -> list[str]:
    """Monta lista ordenada de URLs HTTP para provocar o redirect do FortiGate."""
    urls: list[str] = []
    env_probe = (probe_url or os.getenv("FIREWALL_PROBE_URL", "")).strip()
    if env_probe:
        urls.append(env_probe)

    if target_url:
        parsed = urlparse(target_url)
        if parsed.netloc:
            http_target = f"http://{parsed.netloc}{parsed.path or '/'}"
            if http_target not in urls:
                urls.append(http_target)

    for fallback in (
        "http://detectportal.firefox.com/canonical.html",
        "http://neverssl.com/",
    ):
        if fallback not in urls:
            urls.append(fallback)

    return urls


def _looks_like_fortigate_portal(url: str, html: str) -> bool:
    """Detecta se a URL ou o HTML pertence a um portal cativo FortiGate."""
    lower_url = (url or "").lower()
    lower_html = (html or "").lower()
    if "fgtauth" in lower_url:
        return True
    if ":1003/" in lower_url or ":1000/" in lower_url:
        return True
    if 'name="magic"' in lower_html or "name='magic'" in lower_html:
        return True
    if 'name="4tredir"' in lower_html or "name='4tredir'" in lower_html:
        return True
    if "fgtauth" in lower_html and "<form" in lower_html:
        return True
    return False


def _extract_client_redirect(html: str, base_url: str) -> str | None:
    """Extrai URL de redirecionamento via meta-refresh ou window.location."""
    if not html:
        return None
    for pattern in (_META_REFRESH_RE, _JS_LOCATION_RE):
        match = pattern.search(html)
        if match:
            candidate = match.group(1).strip()
            if candidate and not candidate.lower().startswith("javascript:"):
                return urljoin(base_url, candidate)
    return None


class _FortiFormParser(HTMLParser):
    """Parser HTML leve (stdlib) para extrair o primeiro formulário e seus inputs."""

    def __init__(self) -> None:
        super().__init__()
        self.in_form = False
        self.found_form = False
        self.form_action = ""
        self.inputs: list[dict[str, str]] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag_lower = tag.lower()
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if tag_lower == "form" and not self.found_form:
            self.in_form = True
            self.found_form = True
            self.form_action = attr_map.get("action", "").strip()
        elif tag_lower == "input" and self.in_form:
            self.inputs.append(attr_map)

    def handle_endtag(self, tag: str) -> None:
        if tag.lower() == "form" and self.in_form:
            self.in_form = False


def _parse_login_form(
    html: str,
    page_url: str,
    username: str,
    password: str,
) -> tuple[str, dict[str, str]] | None:
    """Extrai action e payload completo do formulário do portal cativo."""
    parser = _FortiFormParser()
    parser.feed(html or "")
    if not parser.found_form:
        return None

    post_url = urljoin(page_url, parser.form_action) if parser.form_action else page_url

    payload: dict[str, str] = {}
    user_field_set = False
    pass_field_set = False

    for inp in parser.inputs:
        name = inp.get("name", "").strip()
        if not name:
            continue
        inp_type = (inp.get("type") or "text").strip().lower()
        value = inp.get("value") or ""
        lower_name = name.lower()

        if inp_type == "password" or "pass" in lower_name:
            payload[name] = password
            pass_field_set = True
        elif inp_type == "hidden":
            payload[name] = value
        elif inp_type in {"text", "email"} or lower_name in {"username", "user", "login"}:
            payload[name] = username
            user_field_set = True
        elif inp_type in {"submit", "button"}:
            if value:
                payload[name] = value

    if not user_field_set:
        payload["username"] = username
    if not pass_field_set:
        payload["password"] = password

    return post_url, payload


def _is_auth_success(resp: requests.Response) -> bool:
    """Verifica se a resposta do POST indica autenticação aceita pelo FortiGate."""
    text_lower = (resp.text or "").lower()
    url_lower = (resp.url or "").lower()

    if resp.status_code >= 400:
        return False

    # Se ainda exibe formulário fgtauth com campo de senha, falhou ou pediu novamente
    if _looks_like_fortigate_portal(resp.url, resp.text):
        parser = _FortiFormParser()
        parser.feed(resp.text or "")
        if any((inp.get("type") or "").strip().lower() == "password" for inp in parser.inputs):
            return False

    success_markers = (
        "keepalive",
        "authentication succeeded",
        "autenticação efetuada",
        "autenticacao efetuada",
        "successfully authenticated",
        "continue",
    )
    if any(marker in text_lower for marker in success_markers):
        return True

    # Redirecionou para fora do portal fgtauth com status 2xx/3xx
    if "fgtauth" not in url_lower and resp.status_code < 400:
        return True

    return False


def authenticate_fortigate_portal(
    target_url: str | None = None,
    probe_url: str | None = None,
    username: str | None = None,
    password: str | None = None,
    max_attempts: int = 3,
    timeout: int = 12,
    session: requests.Session | None = None,
) -> FirewallAuthResult:
    """Detecta portal cativo FortiGate (``fgtauth``) e realiza login automático.

    Args:
        target_url: URL HTTPS/HTTP do sistema alvo (ex.: OTRS).
        probe_url: URL HTTP específica para sondagem do portal cativo.
        username: Usuário para autenticação (opcional; usa env/config).
        password: Senha para autenticação (opcional; usa env/config).
        max_attempts: Número máximo de tentativas de envio do formulário.
        timeout: Timeout por requisição HTTP em segundos.
        session: Sessão ``requests.Session`` opcional (útil para testes).

    Returns:
        ``FirewallAuthResult`` com status da detecção e autenticação.
    """
    if not is_firewall_auth_enabled():
        return FirewallAuthResult(
            authenticated=False,
            portal_detected=False,
            attempts=0,
            message="Autenticação automática do firewall desabilitada (FIREWALL_AUTH_ENABLED=false).",
        )

    user, pwd = _resolve_credentials(username=username, password=password)
    if not user or not pwd:
        return FirewallAuthResult(
            authenticated=False,
            portal_detected=False,
            attempts=0,
            message="Credenciais ausentes para autenticação automática no firewall.",
        )

    sess = session or requests.Session()
    sess.verify = False
    sess.headers.setdefault(
        "User-Agent",
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    )

    probe_urls = _build_probe_urls(target_url=target_url, probe_url=probe_url)
    portal_detected = False
    last_portal_url = ""
    last_error = "Nenhum portal cativo FortiGate detectado."

    for attempt in range(1, max(1, int(max_attempts)) + 1):
        portal_resp: requests.Response | None = None

        for url in probe_urls:
            try:
                resp = sess.get(url, allow_redirects=True, timeout=timeout)
                # Segue redirect client-side (meta refresh / JS) se apontar para fgtauth
                if not _looks_like_fortigate_portal(resp.url, resp.text):
                    client_redir = _extract_client_redirect(resp.text, resp.url)
                    if client_redir and (
                        "fgtauth" in client_redir.lower()
                        or ":1003/" in client_redir.lower()
                        or ":1000/" in client_redir.lower()
                    ):
                        resp = sess.get(client_redir, allow_redirects=True, timeout=timeout)

                if _looks_like_fortigate_portal(resp.url, resp.text):
                    portal_resp = resp
                    portal_detected = True
                    last_portal_url = resp.url
                    break
            except requests.exceptions.RequestException as exc:
                last_error = str(exc)
                continue

        if portal_resp is None:
            if portal_detected:
                return FirewallAuthResult(
                    authenticated=True,
                    portal_detected=True,
                    attempts=attempt - 1,
                    message="Portal cativo não apareceu mais na nova sondagem; sessão ativa.",
                    portal_url=last_portal_url,
                )
            return FirewallAuthResult(
                authenticated=False,
                portal_detected=False,
                attempts=attempt,
                message=last_error,
            )

        parsed_form = _parse_login_form(portal_resp.text, portal_resp.url, user, pwd)
        if not parsed_form:
            last_error = f"Portal FortiGate detectado em {portal_resp.url}, mas sem formulário de login."
            logger.warning(f"⚠️ {last_error}")
            time.sleep(min(2 * attempt, 5))
            continue

        post_url, payload = parsed_form
        logger.info(
            f"🛡️ Portal cativo FortiGate detectado ({portal_resp.url}). "
            f"Tentativa {attempt}/{max_attempts} de autenticação para {user}..."
        )
        try:
            post_resp = sess.post(post_url, data=payload, allow_redirects=True, timeout=timeout)
            if _is_auth_success(post_resp):
                logger.info("✅ Autenticação automática no firewall FortiGate concluída com sucesso!")
                return FirewallAuthResult(
                    authenticated=True,
                    portal_detected=True,
                    attempts=attempt,
                    message="Autenticação no firewall FortiGate concluída com sucesso.",
                    portal_url=portal_resp.url,
                )
            last_error = (
                f"Tentativa {attempt}/{max_attempts} no firewall não confirmou liberação "
                f"(status={post_resp.status_code}, url={post_resp.url})."
            )
            logger.warning(f"⚠️ {last_error}")
        except requests.exceptions.RequestException as exc:
            last_error = f"Erro HTTP ao submeter login no firewall (tentativa {attempt}/{max_attempts}): {exc}"
            logger.warning(f"⚠️ {last_error}")

        if attempt < max_attempts:
            time.sleep(min(2 * attempt, 5))

    return FirewallAuthResult(
        authenticated=False,
        portal_detected=portal_detected,
        attempts=max_attempts,
        message=last_error,
        portal_url=last_portal_url,
    )
