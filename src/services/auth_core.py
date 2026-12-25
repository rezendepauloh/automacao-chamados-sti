# -*- coding: utf-8 -*-
"""
Núcleo puro de autenticação e sessão (sem dependência do Streamlit).
Compartilhado entre a API REST / PWA (FastAPI) e o dashboard legado (Streamlit).
"""

import json
import os
import time
from typing import Any, Dict, Optional, Tuple

import itsdangerous

from src.crypto_utils import _get_or_create_key

# Cookie e Token constantes
COOKIE_NAME = "bancada_auth_token"
AUTH_SALT = "bancada-auth-token-salt"
SESSION_DURATION_DAYS = 30
SESSION_DURATION_SECONDS = SESSION_DURATION_DAYS * 24 * 60 * 60

# Proteção contra ataques de força bruta e Rate Limiting
_FAILED_ATTEMPTS: Dict[str, list] = {}
MAX_FAILED_ATTEMPTS = 5
LOCKOUT_DURATION_SECONDS = 300  # 5 minutos de bloqueio temporário após 5 falhas


def check_login_rate_limit(username: str) -> Tuple[bool, int]:
    """Verifica se o usuário excedeu o limite de tentativas de autenticação (Rate Limiting)."""
    clean_user = (username or "").strip().lower()
    now = time.time()
    attempts = [t for t in _FAILED_ATTEMPTS.get(clean_user, []) if now - t < LOCKOUT_DURATION_SECONDS]
    _FAILED_ATTEMPTS[clean_user] = attempts
    if len(attempts) >= MAX_FAILED_ATTEMPTS:
        remaining = int(LOCKOUT_DURATION_SECONDS - (now - attempts[0]))
        return False, max(1, remaining)
    return True, 0


def record_failed_login(username: str) -> None:
    """Registra uma tentativa de login falha."""
    clean_user = (username or "").strip().lower()
    now = time.time()
    attempts = [t for t in _FAILED_ATTEMPTS.get(clean_user, []) if now - t < LOCKOUT_DURATION_SECONDS]
    attempts.append(now)
    _FAILED_ATTEMPTS[clean_user] = attempts


def reset_login_attempts(username: str) -> None:
    """Reseta o histórico de falhas após uma autenticação bem-sucedida."""
    clean_user = (username or "").strip().lower()
    _FAILED_ATTEMPTS.pop(clean_user, None)


def load_admin_users() -> Dict[str, Dict[str, Any]]:
    """Carrega o mapeamento de administradores da variável ADMIN_USERS_JSON no .env (Fail-Closed)."""
    raw_json = os.getenv("ADMIN_USERS_JSON", "").strip()
    if raw_json:
        try:
            parsed = json.loads(raw_json)
            if isinstance(parsed, dict) and parsed:
                return {k.strip().lower(): v for k, v in parsed.items()}
        except Exception:
            pass
    return {}


ADMIN_USERS: Dict[str, Dict[str, Any]] = load_admin_users()


def get_auth_secret() -> str:
    """Retorna a chave secreta HMAC para assinatura e validação do token."""
    secret = os.getenv("JWT_SECRET_KEY") or os.getenv("APP_SECRET_KEY")
    if secret and secret.strip():
        return secret.strip()
    return _get_or_create_key().decode()


def _get_serializer() -> itsdangerous.URLSafeTimedSerializer:
    """Retorna o serializador seguro assinado com timestamp embutido."""
    return itsdangerous.URLSafeTimedSerializer(
        secret_key=get_auth_secret(),
        salt=AUTH_SALT,
    )


def create_auth_token(username: str) -> str:
    """Gera um token seguro assinado digitalmente com dados de perfil do usuário."""
    clean_user = username.strip().lower()
    email_domain = (os.getenv("AD_EMAIL") or "").strip().lstrip("@")
    email_val = f"{clean_user}@{email_domain}" if email_domain else f"{clean_user}@localhost"
    user_info = ADMIN_USERS.get(clean_user, {
        "display_name": clean_user,
        "role": "viewer",
        "admin_sys": None,
        "admin_ad": None,
        "email": email_val,
    })

    now = int(time.time())
    payload = {
        "sub": clean_user,
        "username": clean_user,
        "display_name": user_info["display_name"],
        "role": user_info["role"],
        "admin_sys": user_info.get("admin_sys"),
        "admin_ad": user_info.get("admin_ad"),
        "iat": now,
    }
    s = _get_serializer()
    return s.dumps(payload)


def decode_auth_token(token: str) -> Optional[Dict[str, Any]]:
    """Decodifica e valida a assinatura criptográfica e tempo de expiração do token."""
    if not token or not str(token).strip():
        return None
    try:
        s = _get_serializer()
        return s.loads(str(token).strip(), max_age=SESSION_DURATION_SECONDS)
    except (itsdangerous.SignatureExpired, itsdangerous.BadSignature):
        return None
    except Exception:
        return None
