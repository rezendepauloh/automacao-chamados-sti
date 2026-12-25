# -*- coding: utf-8 -*-
"""
Serviço puro de consulta de Portarias da Bancada (sem dependência do Streamlit).
Consulta a API pública de Atos e Normas do MPMS com cache em memória de 30 minutos.
"""

import html
import logging
import re
import threading
import time
from typing import Any, Dict, List

import requests

from src.config import ATOS_NORMAS_API_URL, ATOS_NORMAS_DOWNLOAD_URL
from src.services.member_matcher import BANCADA_MEMBROS

logger = logging.getLogger(__name__)

_CACHE_TTL_SECONDS = 1800
_cache_lock = threading.Lock()
_cache_data: List[Dict[str, Any]] = []
_cache_ts: float = 0.0


def clean_text_content(text: str) -> str:
    """Limpa tags HTML, desfaz entidades HTML e corrige caracteres unicode."""
    if not text or not isinstance(text, str):
        return ""
    cleaned = html.unescape(text)
    cleaned = re.sub(r"<[^>]+>", "", cleaned)
    cleaned = cleaned.replace("\u0096", "–").replace("\u2013", "–").replace("\u2014", "—")
    cleaned = cleaned.replace("\u00a0", " ").replace("\r", "")
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    return cleaned.strip()


def clear_portarias_cache() -> None:
    global _cache_data, _cache_ts
    with _cache_lock:
        _cache_data = []
        _cache_ts = 0.0


def get_membros_bancada() -> List[Dict[str, Any]]:
    return [
        {
            "nome": m.get("nome", ""),
            "primeiro_nome": m.get("primeiro_nome") or (m.get("nome", "").split()[0] if m.get("nome") else ""),
        }
        for m in BANCADA_MEMBROS
        if m.get("nome")
    ]


def fetch_portarias_bancada(force_refresh: bool = False) -> Dict[str, Any]:
    """Busca portarias dos membros da bancada na API pública do MPMS com cache de 30 min."""
    global _cache_data, _cache_ts

    now = time.monotonic()
    with _cache_lock:
        if not force_refresh and _cache_data and (now - _cache_ts) < _CACHE_TTL_SECONDS:
            return {
                "count": len(_cache_data),
                "items": _cache_data,
                "membros": get_membros_bancada(),
                "cached": True,
            }

    membros_nomes = [m["nome"] for m in BANCADA_MEMBROS if m.get("nome")]
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "X-Requested-With": "XMLHttpRequest",
    }
    portarias_dict: Dict[Any, Dict[str, Any]] = {}

    for membro in membros_nomes:
        try:
            params = {
                "atotit": f'"{membro}"',
                "atotipcod[]": "1",
                "atocod": "",
            }
            resp = requests.get(ATOS_NORMAS_API_URL, params=params, headers=headers, timeout=15)
            if resp.status_code != 200:
                continue
            atos = (resp.json() or {}).get("atos", [])
            for ato in atos:
                ato_id = ato.get("atocod")
                if not ato_id:
                    continue
                anx_info = ato.get("anxcod") or {}
                subtipo_info = ato.get("atosubtipcod") or {}
                if ato_id not in portarias_dict:
                    portarias_dict[ato_id] = {
                        "id": ato_id,
                        "numero": ato.get("atonum", "S/N"),
                        "diario_num": ato.get("atodjnum", ""),
                        "data_emissao": ato.get("atodta", ""),
                        "data_publicacao": ato.get("atodtapub", ""),
                        "titulo": clean_text_content(ato.get("atotit", "")),
                        "texto": clean_text_content(ato.get("atotxt", "")),
                        "origem": ato.get("atoorigem", "Procuradoria-Geral de Justiça"),
                        "subtipo": subtipo_info.get("atosubtipnom", "Geral") if isinstance(subtipo_info, dict) else "Geral",
                        "anxcod": anx_info.get("anxcod") if isinstance(anx_info, dict) else None,
                        "pdf_nome": anx_info.get("anxlin") if isinstance(anx_info, dict) else None,
                        "pdf_url": f"{ATOS_NORMAS_DOWNLOAD_URL}{ato_id}" if ato_id else None,
                        "membros": [membro],
                    }
                elif membro not in portarias_dict[ato_id]["membros"]:
                    portarias_dict[ato_id]["membros"].append(membro)
        except Exception as exc:
            logger.error(f"Erro ao buscar portarias para {membro}: {exc}")

    result = sorted(portarias_dict.values(), key=lambda x: x["id"], reverse=True)
    with _cache_lock:
        _cache_data = result
        _cache_ts = time.monotonic()

    return {
        "count": len(result),
        "items": result,
        "membros": get_membros_bancada(),
        "cached": False,
    }
