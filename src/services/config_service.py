"""
Serviço Python puro (sem Streamlit) para Configurações, Cofre de Credenciais,
Evolution API (WhatsApp) e Diagnóstico do sistema.
Nunca expõe valores de segredos em respostas HTTP.
"""

from __future__ import annotations

from typing import Any, Dict, List, Tuple

from src.database.connection import DB_TYPE, get_connection
from src.database.settings_db import (
    get_all_settings,
    seed_settings_from_env_if_empty,
    set_setting,
)

# Whitelist oficial: key -> (is_secret, category, description)
ALLOWED_SETTINGS: Dict[str, Tuple[bool, str, str]] = {
    # Rede & AD
    "AD_USER": (False, "rede", "Usuário da Rede / AD (OTRS & CitSmart)"),
    "AD_PASSWORD": (True, "rede", "Senha de Rede / AD (OTRS & CitSmart)"),
    "AD_DOMAIN": (False, "rede", "Domínio FQDN"),
    "AD_SHORT": (False, "rede", "Nome NetBIOS curto"),
    "AD_MMC": (False, "rede", "Base DN / MMC"),
    "AD_EMAIL": (False, "rede", "Sufixo de e-mail institucional"),
    # SCCM
    "SCCM_ADMIN_USER": (False, "sccm", "Usuário Administrador do SCCM"),
    "SCCM_ADMIN_PASSWORD": (True, "sccm", "Senha Administradora do SCCM"),
    "SCCM_SERVER": (False, "sccm", "Servidor do SCCM (FQDN)"),
    "SCCM_SITE_CODE": (False, "sccm", "Código do Site SCCM"),
    # PaperCut
    "PAPERCUT_USER": (False, "papercut", "Usuário do PaperCut"),
    "PAPERCUT_PASS": (True, "papercut", "Senha do Administrador do PaperCut"),
    "PAPERCUT_URL": (False, "papercut", "URL Principal do PaperCut"),
    "PAPERCUT_PRINTER_LIST_URL": (False, "papercut", "URL da Lista de Impressoras"),
    "PAPERCUT_DEVICE_LIST_URL": (False, "papercut", "URL da Lista de Dispositivos"),
    # OXE
    "OXE_USER": (False, "oxe", "Usuário do OXE"),
    "OXE_PASS": (True, "oxe", "Senha de acesso à Central Telefônica OXE"),
    "OXE_URL": (False, "oxe", "URL da Central Telefônica"),
    # Portais & URLs
    "CITSMART_LINK": (False, "urls", "URL do CitSmart"),
    "CITSMART_LINK_NOVO": (False, "urls", "URL Formulário Novo CitSmart"),
    "OTRS_LINK": (False, "urls", "URL do OTRS"),
    "ATOS_NORMAS_API_URL": (False, "urls", "API de Atos e Normas"),
    "ATOS_NORMAS_DOWNLOAD_URL": (False, "urls", "URL Download de Atos e Normas"),
    # SharePoint & Planilhas
    "SHAREPOINT_RELATIVE_PATH": (False, "sharepoint", "Caminho/URL da Planilha de Chamados"),
    "SHAREPOINT_DONATIONS_URL": (False, "sharepoint", "URL Planilha Doações e Baixas"),
    "FISCAL_EXCEL_RELATIVE_PATH": (False, "sharepoint", "URL Planilha Fiscalização de Contratos"),
    "SHAREPOINT_FERIAS_URL": (False, "sharepoint", "URL Planilha Previsão de Férias"),
    "SHAREPOINT_WARRANTY_URL": (False, "sharepoint", "URL Planilha Controle de Garantia"),
    "SHAREPOINT_VIAGENS_URL": (False, "sharepoint", "URL Planilha de Viagens"),
    "SHAREPOINT_MATUTINO_URL": (False, "sharepoint", "URL Planilha Escala Matutina"),
    "MARKDOWN_FAQ_PATH": (False, "sharepoint", "Pasta local ou URL SharePoint dos Manuais Markdown (.md)"),
    "VIDEO_FAQ_PATH": (False, "sharepoint", "Pasta local ou URL SharePoint dos Vídeos FAQ"),
    "IMAGE_FAQ_PATH": (False, "sharepoint", "Pasta local ou URL SharePoint das Imagens FAQ"),
    # IA & ML
    "GEMINI_API_KEY": (True, "ia", "Chave da API do Google Gemini"),
    "ML_GRIDSEARCH_N_JOBS": (False, "ia", "Workers paralelos para GridSearchCV"),
    # WhatsApp / Evolution
    "EVOLUTION_API_URL": (False, "whatsapp", "URL Base da Evolution API"),
    "EVOLUTION_INSTANCE_NAME": (False, "whatsapp", "Nome da Instância Evolution"),
    "EVOLUTION_API_KEY": (True, "whatsapp", "Token de autenticação da Evolution API"),
    "WHATSAPP_INSTITUCIONAL_NUMERO": (False, "whatsapp", "Telefone institucional da bancada"),
}


def get_settings_safe() -> Dict[str, Any]:
    """Retorna configurações do banco sem jamais expor segredos em texto claro."""
    raw = get_all_settings(decrypt=False)
    out: Dict[str, Dict[str, Any]] = {}
    for key, (is_secret, cat, desc) in ALLOWED_SETTINGS.items():
        entry = raw.get(key) or {}
        val = str(entry.get("value") or "")
        out[key] = {
            "value": "" if is_secret else val,
            "is_secret": is_secret,
            "has_value": bool(val),
            "category": cat,
            "description": desc,
        }
    return {
        "db_type": DB_TYPE,
        "settings": out,
    }


def save_settings_batch(payload: Dict[str, Any]) -> Dict[str, Any]:
    """Salva em lote apenas chaves permitidas; campos secretos vazios preservam o valor salvo."""
    saved: List[str] = []
    skipped_secrets: List[str] = []
    for key, raw_val in (payload or {}).items():
        if key not in ALLOWED_SETTINGS:
            continue
        is_secret, cat, desc = ALLOWED_SETTINGS[key]
        val = str(raw_val if raw_val is not None else "").strip()
        if is_secret and not val:
            skipped_secrets.append(key)
            continue
        set_setting(key, val, is_secret=is_secret, category=cat, description=desc)
        saved.append(key)
    return {"ok": True, "saved": saved, "skipped_secrets": skipped_secrets}


def reimport_from_env() -> Dict[str, Any]:
    """Reimporta variáveis do .env/keyring para system_settings."""
    seed_settings_from_env_if_empty(force=True)
    return {"ok": True, "message": "Configurações reimportadas do .env com sucesso."}


def get_whatsapp_overview() -> Dict[str, Any]:
    """Retorna status da Evolution API, destinatários e últimos logs de disparo."""
    status: Dict[str, Any] = {"connected": False, "state": "disconnected", "error": ""}
    try:
        from src.services.evolution_client import get_connection_status

        status = get_connection_status() or status
    except Exception as exc:
        status = {"connected": False, "state": "error", "error": str(exc)}

    recipients: List[Dict[str, Any]] = []
    logs: List[Dict[str, Any]] = []
    conn = None
    try:
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("SELECT id, nome, telefone, ativo, created_at FROM whatsapp_destinatarios ORDER BY nome")
        for r in cur.fetchall():
            recipients.append(
                {
                    "id": int(r[0]),
                    "nome": str(r[1] or ""),
                    "telefone": str(r[2] or ""),
                    "ativo": bool(r[3]),
                    "created_at": str(r[4] or ""),
                }
            )
        cur.execute(
            "SELECT id, tipo_evento, data_evento, destinatario, mensagem, status, created_at "
            "FROM whatsapp_disparos_log ORDER BY id DESC LIMIT 200"
        )
        for r in cur.fetchall():
            logs.append(
                {
                    "id": int(r[0]),
                    "tipo_evento": str(r[1] or ""),
                    "data_evento": str(r[2] or ""),
                    "destinatario": str(r[3] or ""),
                    "mensagem": str(r[4] or ""),
                    "status": str(r[5] or ""),
                    "created_at": str(r[6] or ""),
                }
            )
    except Exception:
        pass
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass

    return {"status": status, "recipients": recipients, "logs": logs}


def _db_exec(sql: str, params: Tuple[Any, ...]) -> None:
    conn = get_connection()
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        conn.commit()
    finally:
        conn.close()


def add_whatsapp_recipient(nome: str, telefone: str) -> Dict[str, Any]:
    clean_nome = str(nome or "").strip()
    clean_tel = str(telefone or "").strip()
    if not clean_nome or not clean_tel:
        return {"ok": False, "error": "Nome e telefone são obrigatórios."}
    ph = "%s" if DB_TYPE in ("postgres", "postgresql") else "?"
    _db_exec(
        f"INSERT INTO whatsapp_destinatarios (nome, telefone, ativo) VALUES ({ph}, {ph}, {ph})",
        (clean_nome, clean_tel, True),
    )
    return {"ok": True}


def update_whatsapp_recipient(rec_id: int, ativo: bool) -> Dict[str, Any]:
    ph = "%s" if DB_TYPE in ("postgres", "postgresql") else "?"
    _db_exec(
        f"UPDATE whatsapp_destinatarios SET ativo = {ph} WHERE id = {ph}",
        (bool(ativo), int(rec_id)),
    )
    return {"ok": True}


def delete_whatsapp_recipient(rec_id: int) -> Dict[str, Any]:
    ph = "%s" if DB_TYPE in ("postgres", "postgresql") else "?"
    _db_exec(f"DELETE FROM whatsapp_destinatarios WHERE id = {ph}", (int(rec_id),))
    return {"ok": True}


def test_whatsapp_recipient(rec_id: int) -> Dict[str, Any]:
    conn = get_connection()
    try:
        cur = conn.cursor()
        ph = "%s" if DB_TYPE in ("postgres", "postgresql") else "?"
        cur.execute(f"SELECT nome, telefone FROM whatsapp_destinatarios WHERE id = {ph}", (int(rec_id),))
        row = cur.fetchone()
    finally:
        conn.close()
    if not row:
        return {"ok": False, "error": "Destinatário não encontrado."}
    from src.services.evolution_client import send_whatsapp_text

    return send_whatsapp_text(
        str(row[1]),
        f"🔔 Teste de notificação — Sistema Bancada STI ({row[0]}).",
    )
