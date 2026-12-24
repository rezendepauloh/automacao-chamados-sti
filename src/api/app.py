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
        limit: int = Query(default=150, ge=1, le=2000),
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

    @router.get("/impressoras")
    async def impressoras_list_endpoint(search: Optional[str] = None):
        return service.query_impressoras(search=search)

    @router.get("/ramais")
    async def ramais_list_endpoint(search: Optional[str] = None, limit: int = Query(default=500, ge=1, le=10000)):
        return service.query_ramais_mpms(search=search, limit=limit)

    @router.get("/unidades")
    async def unidades_list_endpoint(search: Optional[str] = None, limit: int = Query(default=500, ge=1, le=10000)):
        return service.query_unidades_mpms(search=search, limit=limit)

    @router.get("/sccm")
    async def sccm_list_endpoint(search: Optional[str] = None, limit: int = Query(default=200, ge=1, le=10000)):
        return service.query_sccm_devices(search=search, limit=limit)

    @router.get("/plantoes")
    async def plantoes_list_endpoint(limit: int = Query(default=500, ge=1, le=5000)):
        return service.query_plantoes(limit=limit)

    @router.get("/ferias")
    async def ferias_list_endpoint(limit: int = Query(default=500, ge=1, le=5000)):
        return service.query_ferias(limit=limit)

    @router.get("/viagens")
    async def viagens_list_endpoint(limit: int = Query(default=500, ge=1, le=5000)):
        return service.query_viagens(limit=limit)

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
    async def portarias_list_endpoint(limit: int = Query(default=200, ge=1, le=2000)):
        return service.query_portarias(limit=limit)

    @router.get("/modulos/resumo")
    async def modulos_resumo_endpoint():
        return service.query_modulos_resumo()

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

    application.add_api_route("/api/v1/info", info_endpoint, methods=["GET"], tags=["Sistema"])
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
