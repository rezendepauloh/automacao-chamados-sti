# -*- coding: utf-8 -*-
"""
Aplicação ASGI (FastAPI) da API REST do Sistema Bancada STI.
Projetada para execução isolada do Streamlit (container separado ou worker dedicado),
com autenticação Fail-Closed, Rate Limiting, validação Pydantic v2 e OpenAPI automático.
"""

import logging
import os
from pathlib import Path
from typing import List, Optional

from fastapi import APIRouter, FastAPI, HTTPException, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.openapi.docs import get_swagger_ui_html
from fastapi.openapi.utils import get_openapi
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from starlette.middleware.base import BaseHTTPMiddleware

from src.api import service
from src.api.schemas import (
    ChamadoUpdatePayload,
    ComentarioCreatePayload,
    ComentariosBatchPayload,
    CronUpdatePayload,
)
from src.api.security import SlidingWindowRateLimiter, verify_api_key_headers

logger = logging.getLogger(__name__)

rate_limiter = SlidingWindowRateLimiter()

_PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
_VERSION_FILE = _PROJECT_ROOT / "VERSION"
_WEB_DIR = _PROJECT_ROOT / "web"


def _read_app_version() -> str:
    try:
        return _VERSION_FILE.read_text(encoding="utf-8").strip() or "1.0.0"
    except OSError:
        return "1.0.0"


def _is_docs_enabled() -> bool:
    return os.getenv("BANCADA_API_DOCS_ENABLED", "true").strip().lower() in ("1", "true", "yes", "sim")


def _parse_localidades_list(raw_values: Optional[List[str]]) -> List[str]:
    result: List[str] = []
    for raw in raw_values or []:
        for part in str(raw).split(","):
            clean = part.strip()
            if clean:
                result.append(clean)
    return result


class SecurityAndRateLimitMiddleware(BaseHTTPMiddleware):
    """Middleware central: cabeçalhos de segurança, Rate Limiting e Auth Fail-Closed em /api/*."""

    async def dispatch(self, request: Request, call_next):
        path = request.url.path
        client_ip = request.client.host if request.client else "unknown"

        # Rate limiting e autenticação aplicados em todas as rotas de API
        if path.startswith("/api/"):
            allowed, remaining, retry_after = rate_limiter.is_allowed(client_ip)
            if not allowed:
                return JSONResponse(
                    {"detail": "Limite de requisições excedido. Aguarde antes de tentar novamente."},
                    status_code=429,
                    headers={"Retry-After": str(retry_after)},
                )

            # Endpoints de autenticação de sessão (login/logout/me) não exigem API Key prévia
            if not path.startswith("/api/auth/"):
                from src.services.auth_core import COOKIE_NAME, decode_auth_token

                session_token = request.cookies.get(COOKIE_NAME, "")
                session_user = decode_auth_token(session_token) if session_token else None
                if not session_user:
                    ok, status_code, err_msg = verify_api_key_headers(request.headers)
                    if not ok:
                        return JSONResponse({"detail": err_msg}, status_code=status_code)

        response = await call_next(request)
        response.headers["X-Content-Type-Options"] = "nosniff"
        if path.startswith("/api/"):
            response.headers["Cache-Control"] = "no-store"
        return response


async def health_endpoint():
    status = service.get_health_status()
    http_code = 200 if status["db_ok"] else 503
    return JSONResponse(status, status_code=http_code)


async def info_endpoint():
    return {
        "service": "bancada-api",
        "version": _read_app_version(),
        "db_type": os.getenv("DB_TYPE", "sqlite").lower(),
        "endpoints": [
            "/health",
            "/api/v1/chamados",
            "/api/v1/chamados/{id}",
            "/api/v1/chamados/{id}/comentarios",
            "/api/v1/chamados/comentarios/batch",
            "/api/v1/cron",
            "/api/v1/cron/{task_id}/trigger",
            "/api/v1/cron/{task_id}",
            "/api/v1/oxe",
            "/api/v1/impressoras",
            "/api/v1/ramais",
            "/api/v1/unidades",
            "/api/v1/sccm",
        ],
    }


def _build_chamados_router() -> APIRouter:
    router = APIRouter(prefix="/api/v1/chamados", tags=["Chamados"])

    @router.get("")
    async def chamados_list_endpoint(
        search: Optional[str] = None,
        base: Optional[str] = None,
        status: str = "Aberto",
        tag: Optional[str] = None,
        localidades: Optional[List[str]] = Query(default=None),
        limit: int = Query(default=150, ge=1, le=50000),
        offset: int = Query(default=0, ge=0),
    ):
        return service.query_chamados(
            search=search,
            base_filter=base,
            status_filter=status,
            tag_filter=tag,
            localidades_filter=_parse_localidades_list(localidades),
            limit=limit,
            offset=offset,
        )

    @router.get("/localidades")
    async def chamados_localidades_endpoint():
        return {"localidades": service.get_distinct_localidades()}

    @router.get("/filters")
    async def chamados_filters_endpoint(
        search: Optional[str] = None,
        base: Optional[str] = None,
        status: str = "Aberto",
        tag: Optional[str] = None,
        localidades: Optional[List[str]] = Query(default=None),
    ):
        return service.get_chamados_filters(
            search=search,
            base_filter=base,
            status_filter=status,
            tag_filter=tag,
            localidades_filter=_parse_localidades_list(localidades),
        )

    @router.post("/comentarios/batch")
    async def chamados_comentarios_batch_endpoint(payload: ComentariosBatchPayload):
        return {"comentarios": service.get_comentarios_batch(payload.chamado_ids)}

    @router.post("/export/html")
    async def chamados_export_html_endpoint(payload: ComentariosBatchPayload):
        from datetime import datetime
        import pandas as pd
        from fastapi.responses import HTMLResponse
        from src.services.chamados_report import build_chamados_html_report

        requested_ids = [str(cid).strip() for cid in (payload.chamado_ids or []) if str(cid).strip()]
        if not requested_ids:
            return JSONResponse({"detail": "Nenhum chamado informado para exportação."}, status_code=400)

        id_set = set(requested_ids)
        data = service.query_chamados(status_filter="Todos", limit=50000)
        items = [row for row in (data.get("items") or []) if str(row.get("id", "")).strip() in id_set]
        if not items:
            return JSONResponse({"detail": "Nenhum chamado encontrado para os IDs informados."}, status_code=404)

        df_export = pd.DataFrame(items)
        # Mantém a mesma ordem da tabela filtrada no frontend
        order_map = {cid: idx for idx, cid in enumerate(requested_ids)}
        df_export["_ord"] = df_export["id"].astype(str).map(order_map).fillna(999999)
        df_export = df_export.sort_values("_ord").drop(columns=["_ord"])

        comments_map = service.get_comentarios_batch(df_export["id"].astype(str).tolist())
        html_report = build_chamados_html_report(df_export, comments_map)
        filename = f"chamados_relatorio_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html"
        return HTMLResponse(
            content=html_report,
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    @router.get("/orquestrador/stream")
    async def chamados_orquestrador_stream():
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            yield "data: Iniciando orquestrador.py...\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    sys.executable,
                    "orquestrador.py",
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar orquestrador.py: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={
                "Cache-Control": "no-cache",
                "X-Accel-Buffering": "no",
            },
        )

    @router.get("/{chamado_id}")
    async def chamado_detail_endpoint(chamado_id: str):
        chamado = service.get_chamado_by_id(chamado_id)
        if not chamado:
            return JSONResponse({"detail": f"Chamado #{chamado_id} não encontrado."}, status_code=404)
        comentarios = service.get_comentarios_chamado(chamado_id)
        return {"chamado": chamado, "comentarios": comentarios}

    @router.patch("/{chamado_id}")
    @router.put("/{chamado_id}")
    async def chamado_update_endpoint(chamado_id: str, payload: ChamadoUpdatePayload):
        updated = service.update_chamado(chamado_id, payload)
        if not updated:
            return JSONResponse({"detail": f"Chamado #{chamado_id} não encontrado."}, status_code=404)
        return {
            "success": True,
            "message": f"Chamado #{chamado_id} atualizado com sucesso.",
            "chamado": updated,
        }

    @router.get("/{chamado_id}/comentarios")
    async def chamado_comentarios_get_endpoint(chamado_id: str):
        return {"chamado_id": chamado_id, "comentarios": service.get_comentarios_chamado(chamado_id)}

    @router.post("/{chamado_id}/comentarios", status_code=201)
    async def chamado_comentarios_post_endpoint(chamado_id: str, payload: ComentarioCreatePayload):
        created = service.add_comentario_chamado(chamado_id, payload)
        if not created:
            return JSONResponse({"detail": f"Chamado #{chamado_id} não encontrado."}, status_code=404)
        return {"success": True, "comentario": created}

    return router


def _build_cron_router() -> APIRouter:
    router = APIRouter(prefix="/api/v1/cron", tags=["Cron Daemon"])

    @router.get("")
    async def cron_list_endpoint():
        return service.query_cron_data()

    @router.post("/{task_id}/trigger")
    async def cron_trigger_endpoint(task_id: str):
        ok, msg, code = service.trigger_cron_task(task_id)
        return JSONResponse({"success": ok, "task_id": task_id, "message": msg}, status_code=code)

    @router.patch("/{task_id}")
    async def cron_update_endpoint(task_id: str, payload: CronUpdatePayload):
        ok, msg, code = service.update_cron_task(task_id, payload)
        return JSONResponse({"success": ok, "task_id": task_id, "message": msg}, status_code=code)

    return router


def _build_infra_router() -> APIRouter:
    router = APIRouter(prefix="/api/v1", tags=["Infraestrutura e Catálogos"])

    @router.get("/oxe")
    async def oxe_list_endpoint(search: Optional[str] = None, limit: int = Query(default=2000, ge=1, le=20000)):
        return service.query_oxe_ramais(search=search, limit=limit)

    @router.get("/oxe/sync/stream")
    async def oxe_sync_stream():
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            steps = [
                ("Coleta OXE (src/scrapers/oxe_scraper.py)", [sys.executable, "src/scrapers/oxe_scraper.py"]),
                ("Pré-processamento OXE (src/preprocess_oxe.py)", [sys.executable, "src/preprocess_oxe.py"]),
            ]
            last_rc = 0
            for label, cmd in steps:
                yield f"data: Iniciando {label}...\n\n"
                try:
                    proc = await asyncio.create_subprocess_exec(
                        *cmd,
                        cwd=str(_PROJECT_ROOT),
                        stdout=asyncio.subprocess.PIPE,
                        stderr=asyncio.subprocess.STDOUT,
                        env=env,
                    )
                    assert proc.stdout is not None
                    while True:
                        try:
                            raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                        except asyncio.TimeoutError:
                            if proc.returncode is not None:
                                break
                            yield ": keepalive\n\n"
                            continue
                        if not raw_line:
                            break
                        line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                        if line:
                            yield f"data: {line}\n\n"
                    last_rc = await proc.wait()
                    if last_rc != 0:
                        yield f"data: Etapa '{label}' finalizou com exit={last_rc}.\n\n"
                        break
                except Exception as exc:
                    yield f"data: ERRO em {label}: {exc}\n\n"
                    last_rc = -1
                    break
            yield f"event: done\ndata: {last_rc}\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.get("/ad")
    async def ad_cache_endpoint(limit: int = Query(default=20000, ge=1, le=50000)):
        return service.query_ad_cache(limit=limit)

    @router.get("/ad/meta")
    async def ad_meta_endpoint():
        from src.database.ad_db import get_ad_sync_meta
        meta = get_ad_sync_meta() or {}
        return {"meta": meta}

    @router.get("/ad/group-members")
    async def ad_group_members_endpoint(dn: str = Query(..., min_length=1)):
        from src.database.ad_db import get_group_members
        rows = get_group_members(dn.strip()) or []
        return {"count": len(rows), "items": rows}

    @router.post("/ad/test")
    async def ad_test_connection_endpoint():
        from src.services.ad_ldap_service import test_ad_connection
        try:
            res = test_ad_connection()
            if isinstance(res, dict):
                ok = bool(res.get("success"))
                if ok:
                    msg = f"Conexão OK ({res.get('server_host')}:{res.get('server_port')}) — latência {res.get('latency_seconds')}s"
                else:
                    msg = str(res.get("error") or "Falha ao conectar ao LDAP.")
                return {**res, "success": ok, "message": msg}
            ok, msg = res
            return {"success": bool(ok), "message": str(msg)}
        except Exception as exc:
            return JSONResponse({"success": False, "detail": str(exc)}, status_code=500)

    @router.get("/ad/sync/stream")
    async def ad_sync_stream():
        return _sse_script_stream("src/syncs/sync_ad_catalog.py", "Iniciando sincronização do Active Directory (LDAPv3)...")

    @router.get("/impressoras")
    async def impressoras_list_endpoint(search: Optional[str] = None):
        return service.query_impressoras(search=search)

    @router.get("/impressoras/sync/stream")
    async def impressoras_sync_stream():
        return _sse_script_stream("src/scrapers/papercut_scraper.py", "Iniciando sincronização do PaperCut (impressoras)...")

    @router.post("/impressoras/ping")
    async def impressoras_ping_endpoint(request: Request):
        import platform
        import re
        import subprocess
        import sys

        body = await request.json()
        raw_host = str(body.get("host") or "").replace("https://", "").replace("http://", "").strip().split("/")[0]
        if not raw_host or not re.match(r"^[a-zA-Z0-9][a-zA-Z0-9.\-_]{0,252}$", raw_host):
            return JSONResponse({"detail": "Host inválido ou potencialmente inseguro."}, status_code=400)

        param = "-n" if platform.system().lower() == "windows" else "-c"
        timeout_param = ["-w", "1000"] if platform.system().lower() == "windows" else ["-W", "1"]
        cmd = ["ping", param, "4"] + timeout_param + [raw_host]
        try:
            kw = {"stderr": subprocess.STDOUT, "universal_newlines": True, "timeout": 8}
            if sys.platform == "win32":
                kw["creationflags"] = subprocess.CREATE_NO_WINDOW
            output = subprocess.check_output(cmd, **kw)
            online = ("0% loss" in output or "0% de perda" in output or "bytes=" in output.lower())
            return {"host": raw_host, "online": bool(online), "output": output}
        except subprocess.CalledProcessError as exc:
            return {"host": raw_host, "online": False, "output": exc.output or "Host inalcançável (Timeout/sem resposta)."}
        except FileNotFoundError:
            return JSONResponse({"detail": "Comando 'ping' não está disponível neste contêiner."}, status_code=501)
        except Exception as exc:
            return {"host": raw_host, "online": False, "output": f"Erro ao executar ping: {exc}"}

    @router.get("/ramais")
    async def ramais_list_endpoint(search: Optional[str] = None, limit: int = Query(default=2000, ge=1, le=10000)):
        return service.query_ramais_mpms(search=search, limit=limit)

    @router.get("/ramais/config")
    async def ramais_config_get():
        from src.database import get_ramais_config
        return get_ramais_config()

    @router.put("/ramais/config")
    async def ramais_config_put(request: Request):
        from src.database import save_ramais_config
        body = await request.json()
        url_interior = str(body.get("interior") or body.get("Interior") or "").strip()
        url_capital = str(body.get("capital") or body.get("Capital / PGJ") or "").strip()
        save_ramais_config(url_interior, url_capital)
        return {"success": True, "Interior": url_interior, "Capital / PGJ": url_capital}

    @router.post("/ramais/upload-pdfs")
    async def ramais_upload_pdfs(request: Request):
        from src.scrapers.ramais_scraper import process_uploaded_pdf_files
        form = await request.form()
        files_to_proc = {}
        up_int = form.get("interior")
        up_cap = form.get("capital")
        if up_int and hasattr(up_int, "read"):
            raw = await up_int.read()
            if raw:
                files_to_proc["Interior"] = raw
        if up_cap and hasattr(up_cap, "read"):
            raw = await up_cap.read()
            if raw:
                files_to_proc["Capital / PGJ"] = raw
        if not files_to_proc:
            return JSONResponse({"detail": "Envie ao menos um arquivo PDF."}, status_code=400)
        total = process_uploaded_pdf_files(files_to_proc)
        return {"success": total > 0, "total": int(total)}

    @router.get("/ramais/sync/stream")
    async def ramais_sync_stream():
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            yield "data: Iniciando scraper de Ramais (src/scrapers/ramais_scraper.py)...\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    sys.executable,
                    "src/scrapers/ramais_scraper.py",
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar ramais_scraper.py: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.get("/unidades")
    async def unidades_list_endpoint(search: Optional[str] = None, limit: int = Query(default=2000, ge=1, le=10000)):
        return service.query_unidades_mpms(search=search, limit=limit)

    @router.post("/unidades/manual", status_code=201)
    async def unidades_manual_create(request: Request):
        from src.database import add_unidade_manual
        body = await request.json()
        cidade = str(body.get("cidade") or "").strip()
        setor = str(body.get("setor") or "").strip()
        if not cidade or not setor:
            return JSONResponse({"detail": "Preencha ao menos Cidade e Nome do Setor."}, status_code=400)
        add_unidade_manual(
            cidade=cidade,
            tipo=str(body.get("tipo") or "Setor Interno").strip(),
            setor=setor,
            sigla=str(body.get("sigla") or "").strip(),
            titular=str(body.get("titular") or "").strip(),
            unidade_predio=str(body.get("unidade_predio") or "").strip(),
            telefone=str(body.get("telefone") or "").strip(),
            url=str(body.get("url") or "").strip(),
        )
        return {"success": True, "message": "Setor manual cadastrado com sucesso."}

    @router.patch("/unidades/manual/{manual_id}")
    async def unidades_manual_update(manual_id: int, request: Request):
        from src.database import update_unidade_manual_by_id
        body = await request.json()
        cidade = str(body.get("cidade") or "").strip()
        setor = str(body.get("setor") or "").strip()
        if not cidade or not setor:
            return JSONResponse({"detail": "Preencha ao menos Cidade e Nome do Setor."}, status_code=400)
        update_unidade_manual_by_id(
            manual_id,
            cidade,
            str(body.get("tipo") or "Setor Interno").strip(),
            setor,
            str(body.get("sigla") or "").strip(),
            str(body.get("titular") or "").strip(),
            str(body.get("unidade_predio") or "").strip(),
            str(body.get("telefone") or "").strip(),
            str(body.get("url") or "").strip(),
        )
        return {"success": True, "message": "Setor manual atualizado com sucesso."}

    @router.delete("/unidades/manual/{manual_id}")
    async def unidades_manual_delete(manual_id: int):
        from src.database import delete_unidade_manual
        delete_unidade_manual(manual_id)
        return {"success": True, "message": "Setor manual excluído com sucesso."}

    @router.get("/unidades/sync/stream")
    async def unidades_sync_stream(mode: str = "full"):
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            cmd = [sys.executable, "src/scrapers/unidades_scraper.py"]
            if mode == "quick":
                cmd.append("--quick")
            yield f"data: Iniciando atualização de unidades ({mode})...\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    *cmd,
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar unidades_scraper.py: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.get("/sccm")
    async def sccm_list_endpoint(search: Optional[str] = None, limit: int = Query(default=5000, ge=1, le=20000)):
        return service.query_sccm_devices(search=search, limit=limit)

    @router.get("/sccm/full")
    async def sccm_full_endpoint():
        import pandas as pd
        from src.database.sccm_db import (
            get_sccm_collections_df,
            get_sccm_devices_df,
            get_sccm_users_df,
            normalize_hardware_model,
        )

        def _df_rows(df, normalize_model: bool = False):
            if df is None or df.empty:
                return []
            out = []
            for _, row in df.iterrows():
                clean = {}
                for c in df.columns:
                    v = row[c]
                    if v is None or (isinstance(v, float) and pd.isna(v)):
                        clean[c] = ""
                    else:
                        s = str(v).strip()
                        clean[c] = "" if s.lower() in ("nan", "none", "null", "nat", "<na>") else s
                if normalize_model and clean.get("model"):
                    clean["model_normalized"] = normalize_hardware_model(clean["model"])
                out.append(clean)
            return out

        devices = _df_rows(get_sccm_devices_df(), normalize_model=True)
        users = _df_rows(get_sccm_users_df())
        col_dev = _df_rows(get_sccm_collections_df("Dispositivos"))
        col_usr = _df_rows(get_sccm_collections_df("Usuários"))
        return {
            "devices": devices,
            "users": users,
            "collections_devices": col_dev,
            "collections_users": col_usr,
            "counts": {
                "devices": len(devices),
                "users": len(users),
                "collections_devices": len(col_dev),
                "collections_users": len(col_usr),
            },
        }

    @router.post("/sccm/import")
    async def sccm_import_endpoint():
        from src.services.sccm_service import import_sccm_inventory_json
        res = import_sccm_inventory_json()
        return {"success": bool(res.get("devices") or res.get("collections") or res.get("users")), **res}

    @router.get("/plantoes")
    async def plantoes_list_endpoint(limit: int = Query(default=2000, ge=1, le=5000)):
        return service.query_plantoes(limit=limit)

    @router.post("/plantoes/import-matutino")
    async def plantoes_import_matutino(request: Request):
        import io
        from src.scrapers.plantoes_scraper import sync_matutino_from_excel
        form = await request.form()
        up_file = form.get("file")
        if not up_file or not hasattr(up_file, "read"):
            return JSONResponse({"detail": "Envie um arquivo Excel (.xlsx ou .xls)."}, status_code=400)
        raw = await up_file.read()
        if not raw:
            return JSONResponse({"detail": "Arquivo vazio."}, status_code=400)
        buf = io.BytesIO(raw)
        buf.name = getattr(up_file, "filename", "matutino.xlsx")
        count = sync_matutino_from_excel(buf)
        return {"success": count > 0, "count": int(count)}

    @router.get("/plantoes/sync/stream")
    async def plantoes_sync_stream():
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            yield "data: Iniciando sincronização de Plantões (src/scrapers/plantoes_scraper.py)...\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    sys.executable,
                    "src/scrapers/plantoes_scraper.py",
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar plantoes_scraper.py: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.get("/ferias")
    async def ferias_list_endpoint(limit: int = Query(default=2000, ge=1, le=5000)):
        return service.query_ferias(limit=limit)

    @router.get("/ferias/sync/stream")
    async def ferias_sync_stream():
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            yield "data: Iniciando sincronização de Férias (src/syncs/sync_ferias.py)...\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    sys.executable,
                    "src/syncs/sync_ferias.py",
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar sync_ferias.py: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.get("/viagens")
    async def viagens_list_endpoint(limit: int = Query(default=2000, ge=1, le=5000)):
        return service.query_viagens(limit=limit)

    @router.get("/viagens/sync/stream")
    async def viagens_sync_stream():
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            yield "data: Iniciando sincronização de Viagens (src/syncs/sync_viagens.py)...\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    sys.executable,
                    "src/syncs/sync_viagens.py",
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar sync_viagens.py: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.post("/eventos", status_code=201)
    async def eventos_create_endpoint(request: Request):
        from src.database import add_evento_manual
        body = await request.json()
        titulo = str(body.get("titulo") or "").strip()
        data_inicio = str(body.get("data_inicio") or "").strip()
        if not titulo or not data_inicio:
            return JSONResponse({"detail": "Informe Título e Data de Início."}, status_code=400)
        data_fim = str(body.get("data_fim") or data_inicio).strip()
        descricao = str(body.get("descricao") or "").strip()
        autor = str(body.get("autor") or "Bancada STI").strip() or "Bancada STI"
        add_evento_manual(titulo=titulo, data_inicio=data_inicio, data_fim=data_fim, descricao=descricao, autor=autor)
        return {"success": True, "message": "Evento manual cadastrado com sucesso."}

    @router.delete("/eventos/{evento_id}")
    async def eventos_delete_endpoint(evento_id: int):
        from src.database import delete_evento_manual
        delete_evento_manual(evento_id)
        return {"success": True, "message": "Evento manual excluído com sucesso."}

    @router.post("/calendario/ics")
    async def calendario_ics_export(request: Request):
        from datetime import datetime
        from fastapi.responses import Response
        from src.services.ics_export import generate_ics_calendar
        body = await request.json()
        events = body.get("events") or []
        ics_content = generate_ics_calendar(events, calendar_name="Bancada STI - Calendário")
        filename = f"calendario_bancada_sti_{datetime.now().strftime('%Y%m%d')}.ics"
        return Response(
            content=ics_content,
            media_type="text/calendar; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    @router.get("/eventos")
    async def eventos_list_endpoint(limit: int = Query(default=500, ge=1, le=5000)):
        return service.query_eventos(limit=limit)

    @router.get("/faqs")
    async def faqs_list_endpoint(search: Optional[str] = None, limit: int = Query(default=200, ge=1, le=1000)):
        return service.query_faqs(search=search, limit=limit)

    @router.get("/faqs/full")
    async def faqs_full_endpoint():
        from src.services.faq_service import load_faqs_full_payload

        return load_faqs_full_payload()

    @router.get("/faqs/media/video")
    async def faqs_media_video_endpoint(path: str = Query(..., min_length=1, max_length=500)):
        from fastapi.responses import FileResponse
        from src.config import VIDEO_FAQ_DIR
        from src.services.faq_service import resolve_safe_media_path

        target = resolve_safe_media_path(VIDEO_FAQ_DIR, path)
        if not target:
            raise HTTPException(status_code=404, detail="Vídeo não encontrado.")
        mime_map = {
            ".mp4": "video/mp4",
            ".webm": "video/webm",
            ".mov": "video/mp4",
            ".mkv": "video/mp4",
            ".avi": "video/x-msvideo",
            ".wmv": "video/x-ms-wmv",
        }
        return FileResponse(target, media_type=mime_map.get(target.suffix.lower(), "video/mp4"))

    @router.get("/faqs/media/image")
    async def faqs_media_image_endpoint(path: str = Query(..., min_length=1, max_length=500)):
        from fastapi.responses import FileResponse
        from src.config import IMAGE_FAQ_DIR
        from src.services.faq_service import resolve_safe_media_path

        target = resolve_safe_media_path(IMAGE_FAQ_DIR, path)
        if not target:
            raise HTTPException(status_code=404, detail="Imagem não encontrada.")
        return FileResponse(target)

    @router.post("/faqs/media/video/upload")
    async def faqs_media_video_upload_endpoint(request: Request):
        from pathlib import Path
        from src.config import VIDEO_FAQ_DIR
        from src.services.faq_service import VIDEO_EXTS, sanitize_subfolder_name

        form = await request.form()
        categoria = sanitize_subfolder_name(str(form.get("categoria") or "Geral"))
        upload = form.get("file")
        if not upload or not hasattr(upload, "filename") or not upload.filename:
            raise HTTPException(status_code=400, detail="Selecione um arquivo de vídeo.")
        safe_name = Path(upload.filename).name
        if Path(safe_name).suffix.lower() not in VIDEO_EXTS:
            raise HTTPException(status_code=400, detail="Extensão de vídeo não suportada.")
        dest_dir = VIDEO_FAQ_DIR / categoria
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_file = dest_dir / safe_name
        content = await upload.read()
        if not content:
            raise HTTPException(status_code=400, detail="Arquivo vazio.")
        dest_file.write_bytes(content)
        return {"ok": True, "filename": safe_name, "categoria": categoria, "size": len(content)}

    @router.post("/faqs/media/image/upload")
    async def faqs_media_image_upload_endpoint(request: Request):
        from pathlib import Path
        from src.config import IMAGE_FAQ_DIR
        from src.services.faq_service import IMAGE_EXTS, sanitize_subfolder_name

        form = await request.form()
        categoria = sanitize_subfolder_name(str(form.get("categoria") or "Geral"))
        files = form.getlist("files") or ([form.get("file")] if form.get("file") else [])
        saved = []
        dest_dir = IMAGE_FAQ_DIR / categoria
        dest_dir.mkdir(parents=True, exist_ok=True)
        for upload in files:
            if not upload or not hasattr(upload, "filename") or not upload.filename:
                continue
            safe_name = Path(upload.filename).name
            if Path(safe_name).suffix.lower() not in IMAGE_EXTS:
                continue
            data = await upload.read()
            if not data:
                continue
            (dest_dir / safe_name).write_bytes(data)
            saved.append(safe_name)
        if not saved:
            raise HTTPException(status_code=400, detail="Nenhuma imagem válida enviada.")
        return {"ok": True, "saved": saved, "count": len(saved), "categoria": categoria}

    @router.post("/faqs/{faq_id}/export/html")
    async def faqs_export_html_endpoint(faq_id: int):
        from fastapi.responses import Response
        from src.services.faq_service import export_faq_to_standalone_html, load_faq_raw_by_id

        item = load_faq_raw_by_id(faq_id)
        if not item:
            raise HTTPException(status_code=404, detail="FAQ não encontrado.")
        fname, html_doc = export_faq_to_standalone_html(item)
        return Response(
            content=html_doc.encode("utf-8"),
            media_type="text/html; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{fname}"'},
        )

    @router.post("/faqs/{faq_id}/fetch-media")
    async def faqs_fetch_media_endpoint(faq_id: int):
        from src.services.faq_service import (
            download_faq_media_from_sharepoint,
            load_faq_raw_by_id,
            parse_sharepoint_html_clean,
        )
        from src.services.faq_markdown import is_html_faq_content

        item = load_faq_raw_by_id(faq_id)
        if not item:
            raise HTTPException(status_code=404, detail="FAQ não encontrado.")
        res = download_faq_media_from_sharepoint(item)
        raw = str(item.get("conteudo") or "")
        is_html = is_html_faq_content(raw)
        updated_content = parse_sharepoint_html_clean(raw, faq_slug=item.get("titulo", "Geral")) if is_html else raw
        return {**res, "conteudo": updated_content}

    @router.get("/faqs/config")
    async def faqs_config_get_endpoint():
        from src.services.faq_service import (
            _markdown_source_label,
            get_faq_settings,
            resolve_markdown_faq_source,
        )

        cfg = get_faq_settings()
        kind, md_dir, md_setting = resolve_markdown_faq_source()
        return {
            **cfg,
            "markdown_source_kind": kind,
            "markdown_source_label": _markdown_source_label(kind, md_dir, md_setting),
        }

    @router.put("/faqs/config")
    async def faqs_config_put_endpoint(request: Request):
        from src.services.faq_service import (
            _markdown_source_label,
            resolve_markdown_faq_source,
            save_faq_settings,
        )

        body = await request.json()
        cfg = save_faq_settings(
            markdown_faq_path=body.get("markdown_faq_path"),
            video_faq_url=body.get("video_faq_url"),
            image_faq_url=body.get("image_faq_url"),
        )
        kind, md_dir, md_setting = resolve_markdown_faq_source()
        return {
            **cfg,
            "markdown_source_kind": kind,
            "markdown_source_label": _markdown_source_label(kind, md_dir, md_setting),
        }

    @router.post("/faqs/media/markdown/upload")
    async def faqs_media_markdown_upload_endpoint(request: Request):
        from pathlib import Path
        from src.config import MARKDOWN_FAQ_DIR
        from src.services.faq_service import MARKDOWN_EXTS, sanitize_subfolder_name

        form = await request.form()
        categoria = sanitize_subfolder_name(str(form.get("categoria") or "Geral"))
        files = form.getlist("files") or ([form.get("file")] if form.get("file") else [])
        saved = []
        dest_dir = MARKDOWN_FAQ_DIR / categoria
        dest_dir.mkdir(parents=True, exist_ok=True)
        for upload in files:
            if not upload or not hasattr(upload, "filename") or not upload.filename:
                continue
            safe_name = Path(upload.filename).name
            if Path(safe_name).suffix.lower() not in MARKDOWN_EXTS:
                continue
            data = await upload.read()
            if not data:
                continue
            (dest_dir / safe_name).write_bytes(data)
            saved.append(safe_name)
        if not saved:
            raise HTTPException(status_code=400, detail="Nenhum arquivo .md válido enviado.")
        return {"ok": True, "saved": saved, "count": len(saved), "categoria": categoria}

    @router.get("/faqs/sync/stream")
    async def faqs_sync_stream_endpoint():
        return _sse_script_stream(
            "src/syncs/sync_sharepoint_catalog.py",
            "Iniciando sincronização do catálogo do SharePoint (FAQs, Vídeos e Imagens)...",
        )

    @router.get("/scripts/info")
    async def scripts_info_endpoint():
        proto_dir = _PROJECT_ROOT / "src" / "protocol_handler"
        ps_dir = _PROJECT_ROOT / "src" / "scripts_powershell"
        scripts_map = {
            "analisador": ps_dir / "analisador" / "Analisador.ps1",
            "manutencao": ps_dir / "manutencao" / "Manutencao.ps1",
            "perfis": ps_dir / "perfis" / "RemoverUsuarios.ps1",
            "remover_ad_sccm": ps_dir / "remover_ad_sccm" / "remover_computador_ad_sccm.ps1",
        }
        return {
            "installers": {
                "cmd": (proto_dir / "instalar_disparador_windows.cmd").is_file(),
                "reg": (proto_dir / "instalar_protocolo_bancada.reg").is_file(),
                "ps1": (proto_dir / "bancada-launcher.ps1").is_file(),
            },
            "scripts": {
                k: {"exists": p.is_file(), "size": p.stat().st_size if p.is_file() else 0}
                for k, p in scripts_map.items()
            },
            "has_ad_admin_env": bool(os.getenv("AD_ADMIN_USER", "").strip()),
        }

    @router.get("/scripts/installer/{kind}")
    async def scripts_installer_download_endpoint(kind: str):
        from fastapi.responses import FileResponse

        proto_dir = _PROJECT_ROOT / "src" / "protocol_handler"
        allowed = {
            "cmd": ("instalar_disparador_windows.cmd", "application/octet-stream"),
            "reg": ("instalar_protocolo_bancada.reg", "text/plain; charset=utf-8"),
            "ps1": ("bancada-launcher.ps1", "text/plain; charset=utf-8"),
        }
        if kind not in allowed:
            raise HTTPException(status_code=404, detail="Instalador não encontrado.")
        fname, media_type = allowed[kind]
        target = proto_dir / fname
        if not target.is_file():
            raise HTTPException(status_code=404, detail=f"Arquivo {fname} ausente no servidor.")
        return FileResponse(target, media_type=media_type, filename=fname)

    @router.post("/scripts/dispatch")
    async def scripts_dispatch_endpoint(request: Request):
        import re
        from urllib.parse import urlencode

        body = await request.json()
        tool = str(body.get("tool") or "").strip().lower()
        host = str(body.get("host") or "").strip()
        allowed_tools = {"analisador", "manutencao", "perfis", "remover_ad_sccm"}
        if tool not in allowed_tools:
            raise HTTPException(status_code=400, detail=f"Ferramenta inválida: {tool}")
        if not host or not re.match(r"^[a-zA-Z0-9][a-zA-Z0-9.\-_]{0,252}$", host):
            raise HTTPException(status_code=400, detail="Hostname ou IP inválido.")

        ps_engine = str(body.get("ps_engine") or "auto").strip().lower()
        if ps_engine not in {"auto", "pwsh", "powershell"}:
            ps_engine = "auto"

        params = {"tool": tool, "host": host, "ps_engine": ps_engine}
        if tool == "analisador":
            try:
                timeout_sec = max(10, min(300, int(body.get("timeout", 30))))
            except (TypeError, ValueError):
                timeout_sec = 30
            params["timeout"] = str(timeout_sec)
            params["skip_major"] = "true" if body.get("skip_major") else "false"
        elif tool == "manutencao":
            if body.get("clean_win_old"):
                params["clean_win_old"] = "true"
            if body.get("clean_do"):
                params["clean_do"] = "true"
            if body.get("clean_dumps"):
                params["clean_dumps"] = "true"
            if body.get("verbose"):
                params["verbose"] = "true"
        elif tool == "perfis":
            raw_users = str(body.get("users") or "").replace("\n", ",").replace(";", ",")
            users_list = [u.strip() for u in raw_users.split(",") if u.strip()]
            if not users_list:
                raise HTTPException(status_code=400, detail="Informe ao menos um login de usuário.")
            for u in users_list:
                if not re.match(r"^[a-zA-Z0-9._\-\\]{1,64}$", u):
                    raise HTTPException(status_code=400, detail=f"Login inválido: {u}")
            params["users"] = ",".join(users_list)
        elif tool == "remover_ad_sccm":
            params["force"] = "true" if body.get("force") else "false"
            ad_user = os.getenv("AD_ADMIN_USER", "").strip()
            if ad_user:
                params["ad_user"] = ad_user

        bancada_url = f"bancada://run?{urlencode(params)}"
        return {"ok": True, "tool": tool, "host": host, "params": params, "bancada_url": bancada_url}

    @router.get("/config/settings")
    async def config_settings_get_endpoint():
        from src.services.config_service import get_settings_safe

        return get_settings_safe()

    @router.put("/config/settings")
    async def config_settings_put_endpoint(request: Request):
        from src.services.config_service import save_settings_batch

        body = await request.json()
        values = body.get("settings") if isinstance(body.get("settings"), dict) else body
        return save_settings_batch(values)

    @router.post("/config/reimport-env")
    async def config_reimport_env_endpoint():
        from src.services.config_service import reimport_from_env

        return reimport_from_env()

    @router.get("/config/ia/tune/stream")
    async def config_ia_tune_stream_endpoint():
        return _sse_script_stream(
            "src/tag_classifier.py",
            "Iniciando recalibração GridSearchCV (tag_classifier.py)...",
        )

    @router.get("/config/whatsapp")
    async def config_whatsapp_get_endpoint():
        from src.services.config_service import get_whatsapp_overview

        return get_whatsapp_overview()

    @router.post("/config/whatsapp/recipients")
    async def config_whatsapp_add_endpoint(request: Request):
        from src.services.config_service import add_whatsapp_recipient

        body = await request.json()
        res = add_whatsapp_recipient(body.get("nome", ""), body.get("telefone", ""))
        if not res.get("ok"):
            raise HTTPException(status_code=400, detail=res.get("error", "Dados inválidos."))
        return res

    @router.patch("/config/whatsapp/recipients/{rec_id}")
    async def config_whatsapp_toggle_endpoint(rec_id: int, request: Request):
        from src.services.config_service import update_whatsapp_recipient

        body = await request.json()
        return update_whatsapp_recipient(rec_id, bool(body.get("ativo", True)))

    @router.delete("/config/whatsapp/recipients/{rec_id}")
    async def config_whatsapp_delete_endpoint(rec_id: int):
        from src.services.config_service import delete_whatsapp_recipient

        return delete_whatsapp_recipient(rec_id)

    @router.post("/config/whatsapp/recipients/{rec_id}/test")
    async def config_whatsapp_test_endpoint(rec_id: int):
        from src.services.config_service import test_whatsapp_recipient

        return test_whatsapp_recipient(rec_id)

    @router.get("/config/whatsapp/qr")
    async def config_whatsapp_qr_endpoint():
        from src.services.evolution_client import get_qr_code

        return get_qr_code()

    @router.post("/config/whatsapp/disconnect")
    async def config_whatsapp_disconnect_endpoint():
        from src.services.evolution_client import disconnect_instance

        return {"ok": bool(disconnect_instance())}

    def _sse_script_stream(script_rel: str, start_msg: str):
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            yield f"data: {start_msg}\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    sys.executable,
                    script_rel,
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar {script_rel}: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.get("/doacoes")
    async def doacoes_list_endpoint(limit: int = Query(default=5000, ge=1, le=5000)):
        return service.query_doacoes(limit=limit)

    @router.get("/doacoes/config")
    async def doacoes_config_get():
        from src.config import DONATIONS_FILE_PATH, get_spreadsheet_setting
        url = get_spreadsheet_setting("SHAREPOINT_DONATIONS_URL", "") or ""
        return {"sharepoint_url": url, "local_path": str(DONATIONS_FILE_PATH)}

    @router.put("/doacoes/config")
    async def doacoes_config_put(request: Request):
        from src.database import set_system_setting
        body = await request.json()
        url = str(body.get("sharepoint_url") or "").strip()
        set_system_setting("SHAREPOINT_DONATIONS_URL", url)
        return {"success": True, "sharepoint_url": url}

    @router.post("/doacoes/upload")
    async def doacoes_upload_excel(request: Request):
        import io
        from src.database.donations_db import sync_donations_from_excel
        form = await request.form()
        up_file = form.get("file")
        if not up_file or not hasattr(up_file, "read"):
            return JSONResponse({"detail": "Envie um arquivo Excel (.xlsx ou .xls)."}, status_code=400)
        raw = await up_file.read()
        if not raw:
            return JSONResponse({"detail": "Arquivo vazio."}, status_code=400)
        buf = io.BytesIO(raw)
        buf.name = getattr(up_file, "filename", "doacoes.xlsx")
        ok = sync_donations_from_excel(buf)
        return {"success": bool(ok), "message": "Planilha de doações processada com sucesso." if ok else "Falha ao processar planilha."}

    @router.get("/doacoes/sync/stream")
    async def doacoes_sync_stream():
        return _sse_script_stream("src/syncs/sync_donations.py", "Iniciando sincronização de Doações & Redistribuição...")

    @router.post("/doacoes/report")
    async def doacoes_report_post(request: Request):
        import pandas as pd
        from src.services.donations_report import build_entrega_dmp_report_html, build_preparo_report_html
        body = await request.json()
        date_str = str(body.get("date") or "").strip()
        mode = str(body.get("mode") or "preparo").strip()
        if not date_str:
            return JSONResponse({"detail": "Informe a data do relatório."}, status_code=400)
        data = service.query_doacoes(limit=5000)
        if mode == "entrega_dmp":
            rows = [r for r in (data.get("entregas_dmp") or []) if str(r.get("data_entrega") or "").startswith(date_str)]
            if not rows:
                return JSONResponse({"detail": "Nenhuma entrega encontrada para esta data."}, status_code=404)
            subject, html_body, has_machines = build_entrega_dmp_report_html(date_str, pd.DataFrame(rows))
        else:
            rows = [r for r in (data.get("equipamentos") or []) if str(r.get("data_movimentacao") or "").startswith(date_str)]
            if not rows:
                return JSONResponse({"detail": "Nenhum equipamento encontrado para esta data."}, status_code=404)
            subject, html_body, has_machines = build_preparo_report_html(date_str, pd.DataFrame(rows))
        return {"subject": subject, "html": html_body, "has_machines": has_machines, "count": len(rows)}

    @router.post("/doacoes/entrega-dmp/check")
    async def doacoes_entrega_dmp_check(request: Request):
        from src.components.dmp_patrimonio_report import parse_patrimonios_input, query_dmp_patrimonio_report
        body = await request.json()
        raw_text = str(body.get("patrimonios") or "").strip()
        tokens = parse_patrimonios_input(raw_text)
        if not tokens:
            return JSONResponse({"detail": "Informe ao menos um número de patrimônio."}, status_code=400)
        results = query_dmp_patrimonio_report(tokens)
        return {"items": results, "count": len(results)}

    @router.post("/doacoes/entrega-dmp", status_code=201)
    async def doacoes_entrega_dmp_create(request: Request):
        from src.database import save_entregas_dmp
        body = await request.json()
        records = body.get("records") or []
        if not isinstance(records, list) or not records:
            return JSONResponse({"detail": "Nenhum registro informado."}, status_code=400)
        saved = save_entregas_dmp(records)
        return {"success": saved > 0, "saved": int(saved)}

    @router.patch("/doacoes/entrega-dmp/{record_id}")
    async def doacoes_entrega_dmp_update(record_id: int, request: Request):
        from src.database import update_entrega_dmp
        body = await request.json()
        ok = update_entrega_dmp(record_id, body or {})
        return {"success": bool(ok)}

    @router.delete("/doacoes/entrega-dmp/{record_id}")
    async def doacoes_entrega_dmp_delete(record_id: int):
        from src.database import delete_entrega_dmp
        ok = delete_entrega_dmp(record_id)
        return {"success": bool(ok)}

    @router.get("/garantia")
    async def garantia_list_endpoint(limit: int = Query(default=5000, ge=1, le=5000)):
        return service.query_garantia(limit=limit)

    @router.get("/garantia/config")
    async def garantia_config_get():
        from src.config import WARRANTY_FILE_PATH, get_spreadsheet_setting
        url = get_spreadsheet_setting("SHAREPOINT_WARRANTY_URL", "") or ""
        return {"sharepoint_url": url, "local_path": str(WARRANTY_FILE_PATH)}

    @router.put("/garantia/config")
    async def garantia_config_put(request: Request):
        from src.database import set_system_setting
        body = await request.json()
        url = str(body.get("sharepoint_url") or "").strip()
        set_system_setting("SHAREPOINT_WARRANTY_URL", url)
        return {"success": True, "sharepoint_url": url}

    @router.post("/garantia/upload")
    async def garantia_upload_excel(request: Request):
        import io
        from src.database.garantia_db import sync_garantia_from_excel
        form = await request.form()
        up_file = form.get("file")
        if not up_file or not hasattr(up_file, "read"):
            return JSONResponse({"detail": "Envie um arquivo Excel (.xlsx ou .xls)."}, status_code=400)
        raw = await up_file.read()
        if not raw:
            return JSONResponse({"detail": "Arquivo vazio."}, status_code=400)
        buf = io.BytesIO(raw)
        buf.name = getattr(up_file, "filename", "garantia.xlsx")
        ok = sync_garantia_from_excel(buf)
        return {"success": bool(ok), "message": "Planilha de garantia processada com sucesso." if ok else "Falha ao processar planilha."}

    @router.get("/garantia/sync/stream")
    async def garantia_sync_stream():
        return _sse_script_stream("src/syncs/sync_garantia.py", "Iniciando sincronização de Controle de Garantia...")

    @router.get("/fiscalizacao")
    async def fiscalizacao_data_endpoint():
        import pandas as pd
        from src.database import (
            get_fiscalizacao_contador_df,
            get_fiscalizacao_indicacoes_df,
            get_fiscalizacao_publicacoes_df,
        )
        from src.services.member_matcher import BANCADA_MEMBROS

        def _df_to_clean_rows(df):
            if df is None or df.empty:
                return []
            df = df.copy()
            df.columns = [str(c).strip() for c in df.columns]
            rows = []
            for _, row in df.iterrows():
                clean = {}
                for c in df.columns:
                    val = row[c]
                    if val is None or (isinstance(val, float) and pd.isna(val)):
                        clean[c] = ""
                    else:
                        s = str(val).strip()
                        clean[c] = "" if s.lower() in ("nan", "none", "null", "nat", "<na>") else s
                rows.append(clean)
            return rows

        fiscais_foco = [m["nome"] for m in BANCADA_MEMBROS if m.get("nome")]
        return {
            "indicacoes": _df_to_clean_rows(get_fiscalizacao_indicacoes_df()),
            "publicacoes": _df_to_clean_rows(get_fiscalizacao_publicacoes_df()),
            "contador": _df_to_clean_rows(get_fiscalizacao_contador_df()),
            "fiscais_foco": fiscais_foco,
        }

    @router.get("/fiscalizacao/config")
    async def fiscalizacao_config_get():
        from src.config import get_spreadsheet_setting
        url = get_spreadsheet_setting("FISCAL_EXCEL_RELATIVE_PATH", "") or ""
        return {"sharepoint_url": url}

    @router.put("/fiscalizacao/config")
    async def fiscalizacao_config_put(request: Request):
        from src.database import set_system_setting
        body = await request.json()
        url = str(body.get("sharepoint_url") or "").strip()
        set_system_setting("FISCAL_EXCEL_RELATIVE_PATH", url)
        return {"success": True, "sharepoint_url": url}

    @router.post("/fiscalizacao/upload")
    async def fiscalizacao_upload_excel(request: Request):
        import io
        from src.database.fiscalizacao_db import sync_fiscalizacao_from_excel
        form = await request.form()
        up_file = form.get("file")
        if not up_file or not hasattr(up_file, "read"):
            return JSONResponse({"detail": "Envie um arquivo Excel (.xlsx ou .xls)."}, status_code=400)
        raw = await up_file.read()
        if not raw:
            return JSONResponse({"detail": "Arquivo vazio."}, status_code=400)
        buf = io.BytesIO(raw)
        buf.name = getattr(up_file, "filename", "fiscalizacao.xlsx")
        ok = sync_fiscalizacao_from_excel(buf)
        return {"success": bool(ok), "message": "Planilha de fiscalização importada com sucesso." if ok else "Falha ao processar planilha."}

    @router.get("/fiscalizacao/sync/stream")
    async def fiscalizacao_sync_stream():
        return _sse_script_stream("src/syncs/sync_fiscalizacao.py", "Iniciando sincronização de Fiscalização de Contratos...")

    @router.get("/fiscalizacao/portaria-consulta")
    async def fiscalizacao_portaria_consulta(nome: str = Query(..., min_length=1)):
        import requests as req_lib
        from src.config import ATOS_NORMAS_API_URL, ATOS_NORMAS_DOWNLOAD_URL
        from src.services.portarias_service import clean_text_content

        try:
            resp = req_lib.get(
                ATOS_NORMAS_API_URL,
                params={"atotit": nome.strip(), "atotipcod[]": "1", "atocod": ""},
                headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
                timeout=15,
            )
            resp.raise_for_status()
            data = resp.json() or {}
        except Exception as exc:
            return JSONResponse({"detail": f"Erro ao consultar API do MPMS: {exc}"}, status_code=502)

        atos = []
        for ato in (data.get("atos") or []):
            atocod = ato.get("atocod")
            anx = ato.get("anxcod") or {}
            tipo_info = ato.get("atotipcod") or {}
            subtipo_info = ato.get("atosubtipcod") or {}
            sit_info = ato.get("sitcod") or {}
            atos.append({
                "atocod": atocod,
                "numero": ato.get("atonum", "N/A"),
                "data_ato": ato.get("atodta", "N/A"),
                "data_publicacao": ato.get("atodtapub", "N/A"),
                "origem": ato.get("atoorigem", "N/A"),
                "tipo": tipo_info.get("atotipnom", "N/A") if isinstance(tipo_info, dict) else "N/A",
                "subtipo": subtipo_info.get("atosubtipnom", "N/A") if isinstance(subtipo_info, dict) else "N/A",
                "setor": f"{sit_info.get('sitnom', '')} — {sit_info.get('sitdes', '')}".strip(" —") if isinstance(sit_info, dict) else "",
                "descricao": clean_text_content(ato.get("atotit", "")),
                "pdf_nome": anx.get("anxlin", "") if isinstance(anx, dict) else "",
                "pdf_url": f"{ATOS_NORMAS_DOWNLOAD_URL}{atocod}" if atocod else "",
            })
        return {"total": data.get("total", len(atos)), "atos": atos}

    @router.get("/notificacoes")
    async def notificacoes_list_endpoint(limit: int = Query(default=500, ge=1, le=2000)):
        return service.query_notificacoes(limit=limit)

    @router.post("/notificacoes/{notif_id}/read")
    async def notificacao_mark_read(notif_id: int):
        from src.database import mark_notification_as_read
        mark_notification_as_read(notif_id)
        return {"success": True, "id": notif_id, "lida": 1}

    @router.post("/notificacoes/{notif_id}/unread")
    async def notificacao_mark_unread(notif_id: int):
        from src.database import mark_notification_as_unread
        mark_notification_as_unread(notif_id)
        return {"success": True, "id": notif_id, "lida": 0}

    @router.post("/notificacoes/mark-all-read")
    async def notificacoes_mark_all_read():
        from src.database import mark_all_notifications_as_read
        mark_all_notifications_as_read()
        return {"success": True}

    @router.post("/notificacoes/check-alerts")
    async def notificacoes_check_alerts():
        from src.syncs.sync_plantoes_alerts import check_and_generate_plantao_alerts
        from src.syncs.sync_portarias import sync_portarias_and_generate_alerts
        sync_portarias_and_generate_alerts()
        check_and_generate_plantao_alerts()
        return {"success": True, "message": "Alertas de portarias e plantões verificados com sucesso!"}

    @router.post("/notificacoes/{notif_id}/send-whatsapp")
    async def notificacao_send_whatsapp(notif_id: int):
        from src.database import get_whatsapp_destinatarios, log_whatsapp_dispatch
        from src.services.evolution_client import get_connection_status, send_whatsapp_text

        data = service.query_notificacoes(limit=2000)
        row = next((n for n in (data.get("items") or []) if str(n.get("id")) == str(notif_id)), None)
        if not row:
            return JSONResponse({"detail": "Notificação não encontrada."}, status_code=404)

        st_conn = get_connection_status()
        if not st_conn.get("online") or st_conn.get("state") != "open":
            return JSONResponse(
                {"detail": "WhatsApp desconectado! Conecte a sessão em Configurações > WhatsApp."},
                status_code=503,
            )

        dests = get_whatsapp_destinatarios(only_active=True)
        if dests is None or getattr(dests, "empty", True):
            return JSONResponse({"detail": "Nenhum destinatário ativo configurado."}, status_code=400)

        sent = 0
        titulo = str(row.get("titulo") or "")
        mensagem = str(row.get("mensagem") or "")
        tipo = str(row.get("tipo") or "Notificação")
        data_ev = str(row.get("data_evento") or "")

        for _, drow in dests.iterrows():
            dtel = drow["telefone"]
            p_nome = str(drow["nome"]).split()[0]
            msg_text = (
                f"🔔 *Notificação Bancada STI*\n\n"
                f"Olá, *{p_nome}*!\n\n"
                f"*{titulo}*\n{mensagem}\n\n"
                f"_Enviado manualmente pela Central de Notificações._"
            )
            s_res = send_whatsapp_text(dtel, msg_text)
            if s_res.get("success"):
                log_whatsapp_dispatch(tipo, f"manual_{notif_id}", data_ev, dtel, msg_text, "enviado", str(s_res))
                sent += 1

        if sent == 0:
            return JSONResponse({"detail": "Falha ao entregar notificação no WhatsApp."}, status_code=502)
        return {"success": True, "sent": sent}

    @router.get("/senhas")
    async def senhas_metadata_endpoint(search: Optional[str] = None, limit: int = Query(default=200, ge=1, le=1000)):
        return service.query_senhas_metadata(search=search, limit=limit)

    @router.post("/senhas/{item_id}/reveal")
    async def senhas_reveal_endpoint(item_id: int):
        ok, payload, status_code = service.reveal_senha_by_id(item_id)
        return JSONResponse(
            payload,
            status_code=status_code,
            headers={"Cache-Control": "no-store, no-cache, must-revalidate", "Pragma": "no-cache"},
        )

    @router.get("/senhas/categories")
    async def senhas_categories_endpoint():
        from src.database.senhas_db import CATEGORIAS_PADRAO, get_senhas_stats

        stats = {}
        try:
            stats = get_senhas_stats()
        except Exception:
            pass
        return {"categories": list(CATEGORIAS_PADRAO), "stats": stats}

    @router.post("/senhas/unlock")
    async def senhas_unlock_endpoint(request: Request):
        from src.services.auth_core import (
            COOKIE_NAME,
            check_login_rate_limit,
            decode_auth_token,
            record_failed_login,
            reset_login_attempts,
        )
        from src.services.ad_ldap_service import authenticate_user_credentials

        body = await request.json()
        password = str(body.get("password") or "")
        token = request.cookies.get(COOKIE_NAME, "")
        user = decode_auth_token(token) if token else None
        username = (user.get("username") if user else "") or str(body.get("username") or "").strip()
        if not username or not password:
            raise HTTPException(status_code=400, detail="Informe usuário e senha para desbloquear o cofre.")

        allowed, wait_secs = check_login_rate_limit(username)
        if not allowed:
            raise HTTPException(status_code=429, detail=f"Muitas tentativas inválidas. Aguarde {wait_secs}s.")

        ok, msg = authenticate_user_credentials(username, password)
        if not ok:
            record_failed_login(username)
            raise HTTPException(status_code=401, detail=msg or "Senha inválida.")

        reset_login_attempts(username)
        return {"ok": True, "unlock_seconds": 300, "username": username}

    @router.post("/senhas")
    async def senhas_create_endpoint(request: Request):
        from src.database.senhas_db import salvar_senha

        body = await request.json()
        try:
            new_id = salvar_senha(
                titulo=str(body.get("titulo") or ""),
                categoria=str(body.get("categoria") or "Outros"),
                usuario=str(body.get("usuario") or ""),
                senha_plana=str(body.get("senha") or ""),
                url_sistema=str(body.get("url_sistema") or ""),
                observacoes=str(body.get("observacoes") or ""),
            )
            return {"ok": True, "id": new_id}
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc))

    @router.patch("/senhas/{item_id}")
    async def senhas_update_endpoint(item_id: int, request: Request):
        from src.database.senhas_db import atualizar_senha

        body = await request.json()
        try:
            updated = atualizar_senha(
                senha_id=item_id,
                titulo=str(body.get("titulo") or ""),
                categoria=str(body.get("categoria") or "Outros"),
                usuario=str(body.get("usuario") or ""),
                senha_plana=str(body.get("senha") or "") or None,
                url_sistema=str(body.get("url_sistema") or ""),
                observacoes=str(body.get("observacoes") or ""),
            )
            if not updated:
                raise HTTPException(status_code=404, detail="Credencial não encontrada.")
            return {"ok": True, "id": item_id}
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc))

    @router.delete("/senhas/{item_id}")
    async def senhas_delete_endpoint(item_id: int):
        from src.database.senhas_db import excluir_senha

        if not excluir_senha(item_id):
            raise HTTPException(status_code=404, detail="Credencial não encontrada.")
        return {"ok": True, "id": item_id}

    @router.get("/portarias")
    async def portarias_list_endpoint(refresh: bool = False):
        from src.services.portarias_service import fetch_portarias_bancada
        return fetch_portarias_bancada(force_refresh=refresh)

    @router.get("/portarias/sync/stream")
    async def portarias_sync_stream():
        import asyncio
        import sys
        from fastapi.responses import StreamingResponse
        from src.services.portarias_service import clear_portarias_cache

        async def event_gen():
            env = dict(os.environ)
            env["PYTHONUNBUFFERED"] = "1"
            yield "data: Iniciando sincronização de Portarias (src/syncs/sync_portarias.py)...\n\n"
            try:
                proc = await asyncio.create_subprocess_exec(
                    sys.executable,
                    "src/syncs/sync_portarias.py",
                    cwd=str(_PROJECT_ROOT),
                    stdout=asyncio.subprocess.PIPE,
                    stderr=asyncio.subprocess.STDOUT,
                    env=env,
                )
                assert proc.stdout is not None
                while True:
                    try:
                        raw_line = await asyncio.wait_for(proc.stdout.readline(), timeout=10.0)
                    except asyncio.TimeoutError:
                        if proc.returncode is not None:
                            break
                        yield ": keepalive\n\n"
                        continue
                    if not raw_line:
                        break
                    line = raw_line.decode("utf-8", errors="replace").rstrip("\r\n")
                    if line:
                        yield f"data: {line}\n\n"
                rc = await proc.wait()
                clear_portarias_cache()
                yield f"event: done\ndata: {rc}\n\n"
            except Exception as exc:
                yield f"data: ERRO ao executar sync_portarias.py: {exc}\n\n"
                yield "event: done\ndata: -1\n\n"

        return StreamingResponse(
            event_gen(),
            media_type="text/event-stream",
            headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
        )

    @router.get("/modulos/resumo")
    async def modulos_resumo_endpoint():
        return service.query_modulos_resumo()

    @router.get("/mapas/config")
    async def mapas_config_get():
        from src.database import get_map_config, get_map_pins
        from src.services.mapas_service import get_image_dimensions, resolve_safe_map_image

        cfg = get_map_config() or {"predios": []}
        pins = get_map_pins() or []

        for predio in cfg.get("predios", []):
            for pav in predio.get("pavimentos", []):
                img_path = resolve_safe_map_image(pav.get("imagem", ""))
                if img_path:
                    w, h = get_image_dimensions(img_path)
                    pav["width"] = w
                    pav["height"] = h
                else:
                    pav.setdefault("width", 1920)
                    pav.setdefault("height", 1080)

        return {"config": cfg, "pins": pins}

    @router.get("/mapas/image")
    async def mapas_image_get(path: str = Query(..., min_length=1)):
        from src.services.mapas_service import resolve_safe_map_image

        img_path = resolve_safe_map_image(path)
        if not img_path:
            return JSONResponse({"detail": "Imagem da planta não encontrada ou caminho inválido."}, status_code=404)
        return FileResponse(img_path)

    @router.post("/mapas/route")
    async def mapas_route_post(request: Request):
        from src.database import get_map_config, get_map_pins
        from src.services.mapas_service import calculate_dijkstra_route, compute_route_distance_meters

        body = await request.json()
        predio_id = str(body.get("predio_id") or "").strip()
        origem_id = str(body.get("origem_id") or "").strip()
        destino_id = str(body.get("destino_id") or "").strip()

        cfg = get_map_config() or {"predios": []}
        pins = get_map_pins() or []
        predio = next((p for p in cfg.get("predios", []) if str(p.get("id")) == predio_id), None)
        if not predio:
            return JSONResponse({"detail": "Prédio não encontrado."}, status_code=404)

        start_pin = next((p for p in pins if str(p.get("id")) == origem_id and str(p.get("predio_id")) == predio_id), None)
        end_pin = next((p for p in pins if str(p.get("id")) == destino_id and str(p.get("predio_id")) == predio_id), None)
        if not start_pin or not end_pin:
            return JSONResponse({"detail": "Pin de origem ou destino não encontrado."}, status_code=404)

        caminhos = predio.get("caminhos") or {}
        nodes = calculate_dijkstra_route(caminhos, start_pin, end_pin)
        if not nodes:
            return {"success": False, "path": [], "distance_m": 0.0, "cross_floor": start_pin.get("pavimento_id") != end_pin.get("pavimento_id")}

        dist_m = compute_route_distance_meters(nodes, start_pin, end_pin)
        return {
            "success": True,
            "path": nodes,
            "distance_m": dist_m,
            "cross_floor": start_pin.get("pavimento_id") != end_pin.get("pavimento_id"),
            "start_pin": start_pin,
            "end_pin": end_pin,
        }

    @router.put("/mapas/config")
    async def mapas_config_put(request: Request):
        from src.database import save_map_config

        body = await request.json()
        cfg = body.get("config")
        if not isinstance(cfg, dict) or "predios" not in cfg:
            return JSONResponse({"detail": "Configuração de mapas inválida."}, status_code=400)
        save_map_config(cfg)
        return {"success": True, "message": "Configuração de mapas salva com sucesso."}

    return router


async def global_exception_handler(request: Request, exc: Exception):
    logger.exception(f"Erro não tratado na API ({request.method} {request.url.path}): {exc}")
    return JSONResponse(
        {"detail": "Erro interno ao processar requisição no servidor da Bancada."},
        status_code=500,
    )


def create_app() -> FastAPI:
    app_version = _read_app_version()
    application = FastAPI(
        title="Bancada STI — API REST de Integração",
        description=(
            "API REST isolada do Sistema Bancada STI (MPMS) com autenticação Fail-Closed "
            "(X-API-Key ou Authorization: Bearer), Rate Limiting e validação Pydantic v2."
        ),
        version=app_version,
        docs_url=None,
        redoc_url=None,
        openapi_url=None,
        debug=False,
    )
    application.openapi_version = "3.0.3"

    def custom_openapi():
        if application.openapi_schema:
            return application.openapi_schema
        schema = get_openapi(
            title=application.title,
            version=application.version,
            openapi_version=application.openapi_version,
            description=application.description,
            routes=application.routes,
        )
        components = schema.setdefault("components", {})
        security_schemes = components.setdefault("securitySchemes", {})
        security_schemes["ApiKeyAuth"] = {"type": "apiKey", "in": "header", "name": "X-API-Key"}
        security_schemes["BearerAuth"] = {"type": "http", "scheme": "bearer"}
        for path, path_item in schema.get("paths", {}).items():
            if path.startswith("/api/"):
                for operation in path_item.values():
                    if isinstance(operation, dict):
                        operation.setdefault("security", [{"ApiKeyAuth": []}, {"BearerAuth": []}])
        application.openapi_schema = schema
        return application.openapi_schema

    application.openapi = custom_openapi

    application.add_middleware(SecurityAndRateLimitMiddleware)
    cors_origins = [
        o.strip()
        for o in os.getenv("BANCADA_API_CORS_ORIGINS", "").split(",")
        if o.strip()
    ]
    if cors_origins:
        application.add_middleware(
            CORSMiddleware,
            allow_origins=cors_origins,
            allow_methods=["GET", "POST", "PUT", "PATCH", "OPTIONS"],
            allow_headers=["X-API-Key", "Authorization", "Content-Type"],
        )

    application.add_exception_handler(Exception, global_exception_handler)

    application.add_api_route("/health", health_endpoint, methods=["GET"], tags=["Sistema"])

    @application.get("/openapi.json", include_in_schema=False)
    async def openapi_endpoint():
        if not _is_docs_enabled():
            return JSONResponse({"detail": "Documentação desabilitada."}, status_code=404)
        return JSONResponse(application.openapi())

    @application.get("/docs", include_in_schema=False)
    async def docs_endpoint():
        if not _is_docs_enabled():
            return JSONResponse({"detail": "Documentação desabilitada."}, status_code=404)
        return get_swagger_ui_html(
            openapi_url="/openapi.json",
            title=f"{application.title} — Swagger UI",
        )

    def _build_auth_router() -> APIRouter:
        """Rotas de autenticação por usuário e senha (compatível com sessão do Streamlit)."""
        from pydantic import BaseModel, Field
        from src.services.auth_core import (
            COOKIE_NAME,
            SESSION_DURATION_SECONDS,
            check_login_rate_limit,
            create_auth_token,
            decode_auth_token,
            record_failed_login,
            reset_login_attempts,
        )
        from src.services.ad_ldap_service import authenticate_user_credentials

        class LoginPayload(BaseModel):
            username: str = Field(..., min_length=1, max_length=120)
            password: str = Field(..., min_length=1, max_length=256)

        router = APIRouter(prefix="/api/auth", tags=["Autenticação"])

        @router.get("/me")
        async def auth_me(request: Request):
            token = request.cookies.get(COOKIE_NAME, "")
            user = decode_auth_token(token) if token else None
            if not user:
                return JSONResponse({"detail": "Sessão não autenticada."}, status_code=401)
            return {
                "authenticated": True,
                "user": {
                    "username": user.get("username"),
                    "display_name": user.get("display_name") or user.get("username"),
                    "role": user.get("role", "viewer"),
                },
            }

        @router.post("/login")
        async def auth_login(payload: LoginPayload, request: Request):
            username = payload.username.strip()
            allowed, wait_secs = check_login_rate_limit(username)
            if not allowed:
                return JSONResponse(
                    {"detail": f"Muitas tentativas inválidas. Aguarde {wait_secs}s e tente novamente."},
                    status_code=429,
                    headers={"Retry-After": str(wait_secs)},
                )

            ok, msg = authenticate_user_credentials(username, payload.password)
            if not ok:
                record_failed_login(username)
                return JSONResponse(
                    {"detail": msg or "Usuário ou senha inválidos."},
                    status_code=401,
                )

            reset_login_attempts(username)
            token = create_auth_token(username)
            user = decode_auth_token(token) or {"username": username.lower(), "display_name": username, "role": "viewer"}

            is_https = request.url.scheme == "https" or request.headers.get("x-forwarded-proto") == "https"
            resp = JSONResponse(
                {
                    "authenticated": True,
                    "user": {
                        "username": user.get("username"),
                        "display_name": user.get("display_name") or user.get("username"),
                        "role": user.get("role", "viewer"),
                    },
                }
            )
            resp.set_cookie(
                key=COOKIE_NAME,
                value=token,
                max_age=SESSION_DURATION_SECONDS,
                path="/",
                httponly=True,
                samesite="lax",
                secure=is_https,
            )
            return resp

        @router.post("/logout")
        async def auth_logout():
            resp = JSONResponse({"authenticated": False})
            resp.delete_cookie(key=COOKIE_NAME, path="/")
            return resp

        return router


    application.add_api_route("/api/v1/info", info_endpoint, methods=["GET"], tags=["Sistema"])
    application.include_router(_build_auth_router())
    application.include_router(_build_chamados_router())
    application.include_router(_build_cron_router())
    application.include_router(_build_infra_router())

    # PWA Offline-First (Shell estático em web/)
    if _WEB_DIR.is_dir():
        sw_path = _WEB_DIR / "sw.js"

        @application.get("/sw.js", include_in_schema=False)
        async def service_worker_endpoint():
            if not sw_path.is_file():
                return JSONResponse({"detail": "Service Worker não encontrado."}, status_code=404)
            return FileResponse(
                sw_path,
                media_type="application/javascript",
                headers={
                    "Service-Worker-Allowed": "/",
                    "Cache-Control": "no-cache",
                },
            )

        application.mount("/", StaticFiles(directory=str(_WEB_DIR), html=True), name="pwa_web")

    return application


app = create_app()
