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

from fastapi import APIRouter, FastAPI, Query, Request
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
    async def ad_cache_endpoint(limit: int = Query(default=2000, ge=1, le=10000)):
        return service.query_ad_cache(limit=limit)

    @router.get("/impressoras")
    async def impressoras_list_endpoint(search: Optional[str] = None):
        return service.query_impressoras(search=search)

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
    async def sccm_list_endpoint(search: Optional[str] = None, limit: int = Query(default=200, ge=1, le=10000)):
        return service.query_sccm_devices(search=search, limit=limit)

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

    @router.get("/doacoes")
    async def doacoes_list_endpoint(limit: int = Query(default=500, ge=1, le=5000)):
        return service.query_doacoes(limit=limit)

    @router.get("/garantia")
    async def garantia_list_endpoint(limit: int = Query(default=500, ge=1, le=5000)):
        return service.query_garantia(limit=limit)

    @router.get("/notificacoes")
    async def notificacoes_list_endpoint(limit: int = Query(default=200, ge=1, le=2000)):
        return service.query_notificacoes(limit=limit)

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
