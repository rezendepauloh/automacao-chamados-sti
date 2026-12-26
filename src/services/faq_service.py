"""
Serviço Python puro (sem dependência de Streamlit) para FAQs, Vídeos, Imagens e Links Úteis.
Compartilhado entre a API FastAPI/PWA e futuras rotinas CLI.
"""

from __future__ import annotations

import base64
import html
import json
import mimetypes
import re
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote, unquote

try:
    from bs4 import BeautifulSoup
except ImportError:  # pragma: no cover
    BeautifulSoup = None

from src.config import (
    IMAGE_FAQ_DIR,
    IMAGE_FAQ_URL,
    MARKDOWN_FAQ_DIR,
    MARKDOWN_FAQ_URL,
    VIDEO_FAQ_DIR,
    VIDEO_FAQ_URL,
    get_spreadsheet_setting,
)
from src.services.faq_markdown import (
    export_markdown_to_standalone_html,
    extract_markdown_media_references,
    extract_sharepoint_origin_url,
    is_html_faq_content,
    scan_local_markdown_faqs,
    wrap_html_in_ambienteshub_shell,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
LINKS_JSON_PATH = PROJECT_ROOT / "temp" / "links_uteis_template.json"
VIDEO_EXTS = {".mp4", ".webm", ".mkv", ".mov", ".avi", ".wmv"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp"}
MARKDOWN_EXTS = {".md", ".markdown"}


def get_faq_settings() -> Dict[str, str]:
    """Lê URLs/caminhos de FAQ com cascata DB (system_settings) → .env → default."""
    return {
        "markdown_faq_path": (get_spreadsheet_setting("MARKDOWN_FAQ_PATH", "") or MARKDOWN_FAQ_URL or "").strip(),
        "video_faq_url": (get_spreadsheet_setting("VIDEO_FAQ_PATH", "") or VIDEO_FAQ_URL or "").strip(),
        "image_faq_url": (get_spreadsheet_setting("IMAGE_FAQ_PATH", "") or IMAGE_FAQ_URL or "").strip(),
    }


def save_faq_settings(
    markdown_faq_path: Optional[str] = None,
    video_faq_url: Optional[str] = None,
    image_faq_url: Optional[str] = None,
) -> Dict[str, str]:
    """Persiste caminhos/URLs de FAQs em system_settings."""
    from src.database.settings_db import set_setting

    if markdown_faq_path is not None:
        set_setting(
            "MARKDOWN_FAQ_PATH",
            markdown_faq_path.strip(),
            is_secret=False,
            category="sharepoint",
            description="Pasta local ou URL SharePoint dos Manuais Markdown (.md)",
        )
    if video_faq_url is not None:
        set_setting(
            "VIDEO_FAQ_PATH",
            video_faq_url.strip(),
            is_secret=False,
            category="sharepoint",
            description="URL SharePoint da biblioteca de Vídeos FAQ",
        )
    if image_faq_url is not None:
        set_setting(
            "IMAGE_FAQ_PATH",
            image_faq_url.strip(),
            is_secret=False,
            category="sharepoint",
            description="URL SharePoint da biblioteca de Imagens FAQ",
        )
    return get_faq_settings()


def resolve_markdown_faq_source() -> Tuple[str, Optional[Path], str]:
    """
    Resolve a origem prioritária dos Manuais Markdown (.md):
    1) Pasta local configurada em MARKDOWN_FAQ_PATH (quando não é URL e existe no disco)
    2) Cache local uploads/faq/manuais_markdown/ (sincronizado do SharePoint ou via upload .md)
    3) Fallback para tabela `faqs` do banco de dados
    """
    cfg = get_faq_settings()
    md_setting = cfg["markdown_faq_path"]
    if md_setting and not md_setting.lower().startswith(("http://", "https://")):
        cand = Path(md_setting)
        if cand.is_dir():
            return "local_path", cand, md_setting

    if MARKDOWN_FAQ_DIR.exists():
        has_md = any(
            p.is_file() and p.name.lower() != "readme.md"
            for p in MARKDOWN_FAQ_DIR.rglob("*.md")
        )
        if has_md:
            return "local_cache", MARKDOWN_FAQ_DIR, md_setting

    return "db_fallback", None, md_setting


def _markdown_source_label(kind: str, md_dir: Optional[Path], md_setting: str) -> str:
    if kind == "local_path" and md_dir is not None:
        return f"Pasta local: {md_dir}"
    if kind == "local_cache":
        if md_setting and md_setting.lower().startswith(("http://", "https://")):
            return "Markdown local (cache de SharePoint)"
        return "Markdown local (uploads/faq/manuais_markdown)"
    if md_setting and md_setting.lower().startswith(("http://", "https://")):
        return "Banco de dados (sincronize para baixar .md do SharePoint)"
    return "Banco de dados (configure pasta local ou link SharePoint de .md)"


def slugify_faq_title(title: str) -> str:
    """Converte título de tutorial em nome de pasta/arquivo seguro."""
    text = unicodedata.normalize("NFKD", str(title or "")).encode("ascii", "ignore").decode("ascii")
    text = re.sub(r"[^a-zA-Z0-9]+", "_", text).strip("_")
    return text or "Geral"


def format_file_size(size_in_bytes: int) -> str:
    """Formata bytes em unidade legível (B, KB, MB, GB)."""
    size = float(size_in_bytes or 0)
    if size <= 0:
        return "N/A"
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024.0:
            return f"{size:.1f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024.0
    return f"{size:.1f} TB"


def sanitize_subfolder_name(raw_name: str) -> str:
    """Sanitiza nome de subpasta para uploads, impedindo path traversal."""
    cleaned = str(raw_name or "").strip().replace("\\", "/")
    cleaned = re.sub(r"\.\.+", "", cleaned)
    cleaned = re.sub(r"[^a-zA-Z0-9À-ÿ _\-]", "", cleaned).strip(" /._")
    return cleaned or "Geral"


def resolve_safe_media_path(base_dir: Path, rel_path: str) -> Optional[Path]:
    """Resolve um caminho relativo dentro de base_dir bloqueando path traversal."""
    if not rel_path or "\x00" in rel_path:
        return None
    rel_clean = unquote(str(rel_path)).lstrip("/\\")
    if not rel_clean or ".." in Path(rel_clean).parts:
        return None
    try:
        base_resolved = base_dir.resolve()
        candidate = (base_resolved / rel_clean).resolve()
        if candidate == base_resolved or not candidate.is_relative_to(base_resolved):
            return None
        if not candidate.is_file():
            return None
        return candidate
    except OSError:
        return None


def _normalize_sp_url(url: str) -> str:
    raw = html.unescape(str(url or "")).strip()
    if not raw:
        return ""
    if raw.startswith("/"):
        raw = f"https://ministeriopublicoms.sharepoint.com{raw}"
    return raw.replace(" ", "%20")


def _image_to_base64_data_uri(img_path: Path) -> str:
    """Converte arquivo de imagem local para data URI base64 (para HTML offline)."""
    try:
        mime, _ = mimetypes.guess_type(str(img_path))
        if not mime or not mime.startswith("image/"):
            mime = "image/png"
        b64 = base64.b64encode(img_path.read_bytes()).decode("ascii")
        return f"data:{mime};base64,{b64}"
    except OSError:
        return ""


def _find_local_video_rel(video_url: str, faq_slug: str = "Geral") -> Optional[str]:
    """Localiza vídeo já baixado em uploads/faq/videos e retorna caminho relativo."""
    if not VIDEO_FAQ_DIR.exists():
        return None
    clean_fn = unquote(html.unescape(str(video_url or "")).split("/")[-1].split("?")[0]).strip()
    if not clean_fn:
        return None
    slug_folder = slugify_faq_title(faq_slug)
    for cand in (VIDEO_FAQ_DIR / slug_folder / clean_fn, VIDEO_FAQ_DIR / faq_slug / clean_fn):
        if cand.is_file() and cand.stat().st_size > 1000:
            try:
                return cand.relative_to(VIDEO_FAQ_DIR).as_posix()
            except ValueError:
                pass
    lower_fn = clean_fn.lower()
    lower_stem = Path(clean_fn).stem.lower()
    for path in VIDEO_FAQ_DIR.rglob("*"):
        if not path.is_file() or path.suffix.lower() not in VIDEO_EXTS or path.stat().st_size <= 1000:
            continue
        if path.name.lower() == lower_fn or path.stem.lower() == lower_stem:
            try:
                return path.relative_to(VIDEO_FAQ_DIR).as_posix()
            except ValueError:
                continue
    return None


def _build_video_fragment(v_url: str, v_title: str, faq_slug: str, for_export: bool = False) -> str:
    safe_title = html.escape((v_title or "Vídeo Tutorial").strip())
    safe_url = html.escape(v_url, quote=True)
    local_rel = _find_local_video_rel(v_url, faq_slug)

    if for_export:
        vlc_btn = (
            f' <a class="attach-btn" style="background:#334155;" '
            f'href="bancada://run?tool=vlc&target={quote(local_rel)}">▶️ VLC</a>'
            if local_rel
            else ""
        )
        return (
            f'<div class="attach-card"><div class="attach-info">'
            f'<span class="attach-badge">VÍDEO</span><strong>🎬 {safe_title}</strong>'
            f'</div><div><a class="attach-btn" href="{safe_url}" target="_blank" rel="noopener noreferrer">Assistir no SharePoint ↗</a>{vlc_btn}</div></div>'
        )

    if local_rel:
        src = f"/api/v1/faqs/media/video?path={quote(local_rel)}"
        return (
            f'<div class="faq-video-card">'
            f'<div class="faq-video-title">🎬 {safe_title}</div>'
            f'<video class="faq-video" controls preload="metadata" src="{src}"></video>'
            f'<div class="faq-video-actions">'
            f'<a class="btn btn-sm" href="bancada://run?tool=vlc&target={quote(local_rel)}">▶️ Abrir no VLC</a>'
            f'<a class="btn btn-sm" href="{safe_url}" target="_blank" rel="noopener noreferrer">🔗 SharePoint ↗</a>'
            f"</div></div>"
        )

    return (
        f'<div class="faq-sp-card">'
        f'<div><strong>🎬 {safe_title}</strong></div>'
        f'<div class="muted" style="font-size:0.8rem;margin:4px 0 8px;">Vídeo disponível no SharePoint Stream (não está em cache local).</div>'
        f'<a class="btn btn-sm btn-primary" href="{safe_url}" target="_blank" rel="noopener noreferrer">▶️ Assistir no SharePoint Stream ↗</a>'
        f"</div>"
    )


def _build_image_fragment(img_url: str, caption: str, faq_slug: str, for_export: bool = False) -> str:
    safe_cap = html.escape((caption or "").strip())
    alt_txt = safe_cap or "Imagem do tutorial"
    local_rel = _find_local_image_rel(img_url, faq_slug)

    if local_rel:
        if for_export:
            b64_uri = _image_to_base64_data_uri(IMAGE_FAQ_DIR / local_rel)
            if b64_uri:
                cap_html = f"<figcaption>{safe_cap}</figcaption>" if safe_cap else ""
                return f'<figure class="img-card"><img src="{b64_uri}" alt="{alt_txt}" />{cap_html}</figure>'
        else:
            cap_html = f'<figcaption class="faq-caption">{safe_cap}</figcaption>' if safe_cap else ""
            return (
                f'<figure class="faq-img-card">'
                f'<img class="faq-img" src="/api/v1/faqs/media/image?path={quote(local_rel)}" alt="{alt_txt}" loading="lazy" />'
                f"{cap_html}</figure>"
            )

    safe_url = html.escape(img_url, quote=True)
    if for_export:
        return (
            f'<div class="attach-card"><div class="attach-info">'
            f'<span class="attach-badge">IMAGEM</span><strong>🖼️ {alt_txt}</strong>'
            f'</div><a class="attach-btn" href="{safe_url}" target="_blank" rel="noopener noreferrer">Abrir no SharePoint ↗</a></div>'
        )
    return (
        f'<div class="faq-sp-card">'
        f'<div><strong>🖼️ {alt_txt}</strong></div>'
        f'<div class="muted" style="font-size:0.8rem;margin:4px 0 8px;">Imagem hospedada no SharePoint Online (intranet).</div>'
        f'<a class="btn btn-sm btn-primary" href="{safe_url}" target="_blank" rel="noopener noreferrer">🔗 Abrir no SharePoint ↗</a>'
        f"</div>"
    )


def _find_local_image_rel(img_url: str, faq_slug: str = "Geral") -> Optional[str]:
    """Localiza imagem já baixada em uploads/faq/imagens e retorna caminho relativo."""
    if not IMAGE_FAQ_DIR.exists():
        return None
    clean_fn = unquote(html.unescape(str(img_url or "")).split("/")[-1].split("?")[0]).strip()
    if not clean_fn:
        return None
    slug_folder = slugify_faq_title(faq_slug)
    candidates = [
        IMAGE_FAQ_DIR / slug_folder / clean_fn,
        IMAGE_FAQ_DIR / faq_slug / clean_fn,
    ]
    for cand in candidates:
        if cand.is_file():
            try:
                return cand.relative_to(IMAGE_FAQ_DIR).as_posix()
            except ValueError:
                pass
    # Fallback: busca pelo nome do arquivo na galeria local
    lower_fn = clean_fn.lower()
    for path in IMAGE_FAQ_DIR.rglob("*"):
        if path.is_file() and path.name.lower() == lower_fn:
            try:
                return path.relative_to(IMAGE_FAQ_DIR).as_posix()
            except ValueError:
                continue
    return None


def parse_sharepoint_html_clean(html_str: str, faq_slug: str = "Geral", for_export: bool = False) -> str:
    """Limpa HTML exportado do SharePoint para exibição escura segura no PWA ou exportação offline."""
    if not html_str or not isinstance(html_str, str):
        return ""

    cleaned = re.sub(
        r"[\w\s]+Published \d{2}/\d{2}/\d{4}",
        "",
        html_str,
        flags=re.DOTALL | re.IGNORECASE,
    )

    if BeautifulSoup is None:
        return cleaned

    soup = BeautifulSoup(cleaned, "html.parser")

    for bad in soup.find_all(["script", "style", "iframe", "object", "embed", "i"]):
        bad.decompose()

    for tag in list(soup.find_all("span")):
        classes = tag.get("class") or []
        if "ms-Icon" in classes:
            tag.decompose()

    # Remove banner de título/autor duplicado do SharePoint
    for banner in list(soup.find_all(attrs={"data-sp-feature-tag": re.compile("PageTitle", re.I)})):
        banner.decompose()

    for img in list(soup.find_all("img")):
        src = html.unescape(img.get("src") or img.get("data-sp-originalimgsrc") or "")
        if (
            "userphoto.jpg" in src
            or "fabric-cdn-prod" in src
            or img.get("data-automation-id") == "lowQualityImagePlaceholder"
        ):
            parent = img.parent
            img.decompose()
            if (
                parent
                and parent.name in ("div", "span", "figure")
                and not parent.get_text(strip=True)
                and not parent.find_all(["img", "video"])
            ):
                parent.decompose()

    for div in list(soup.find_all("div", class_="imagePlugin")):
        img_url = _normalize_sp_url(div.get("data-imageurl") or "")
        caption = (div.get("data-captiontext") or "").strip()
        if not img_url:
            div.decompose()
            continue
        frag = _build_image_fragment(img_url, caption, faq_slug, for_export=for_export)
        div.replace_with(BeautifulSoup(frag, "html.parser"))

    for img in list(soup.find_all("img")):
        src = _normalize_sp_url(img.get("src") or img.get("data-sp-originalimgsrc") or "")
        if not src:
            img.decompose()
            continue
        alt_txt = (img.get("alt") or "Imagem do tutorial").strip()
        if "sharepoint.com" in src:
            frag = _build_image_fragment(src, alt_txt, faq_slug, for_export=for_export)
            img.replace_with(BeautifulSoup(frag, "html.parser"))
        else:
            img.attrs = {"src": src, "alt": alt_txt, "class": "faq-img", "loading": "lazy"}

    for v_embed in list(soup.find_all("div", class_="sp-video-embed")):
        v_url = _normalize_sp_url(v_embed.get("data-videourl") or "")
        v_title = (v_embed.get("data-videotitle") or "Vídeo Tutorial").strip()
        if v_url:
            frag = _build_video_fragment(v_url, v_title, faq_slug, for_export=for_export)
            v_embed.replace_with(BeautifulSoup(frag, "html.parser"))

    # Extração adicional de vídeos em controldata cru do SharePoint
    for div in list(soup.find_all(lambda t: t.name == "div" and any(k.endswith("controldata") for k in t.attrs))):
        raw_control = next((v for k, v in div.attrs.items() if k.endswith("controldata")), None)
        if not raw_control:
            continue
        try:
            cdata = json.loads(html.unescape(raw_control))
        except Exception:
            continue
        file_url = None
        v_title = "Vídeo do Tutorial"
        props = cdata.get("properties") if isinstance(cdata.get("properties"), dict) else {}
        file_url = props.get("file") or props.get("serverRelativeUrl") or props.get("url")
        v_title = props.get("title") or v_title
        if not file_url:
            spc = cdata.get("serverProcessedContent") if isinstance(cdata.get("serverProcessedContent"), dict) else {}
            links = spc.get("links") if isinstance(spc.get("links"), dict) else {}
            file_url = links.get("serverRelativeUrl") or links.get("baseUrl")
            texts = spc.get("searchablePlainTexts") if isinstance(spc.get("searchablePlainTexts"), dict) else {}
            v_title = texts.get("title") or v_title
        if file_url and any(str(file_url).lower().split("?")[0].endswith(ext) for ext in VIDEO_EXTS):
            norm_v = _normalize_sp_url(str(file_url))
            frag = _build_video_fragment(norm_v, str(v_title), faq_slug, for_export=for_export)
            div.replace_with(BeautifulSoup(frag, "html.parser"))

    # Remove atributos inline pesados de layout/tema claro do SharePoint
    keep_attrs_tags = ("img", "figure", "figcaption", "video", "source")
    keep_class_tags = ("img", "figure", "figcaption", "a", "video", "div", "span")
    for el in soup.find_all(True):
        if el.name == "a":
            href = str(el.get("href") or "").strip()
            if href and not href.lower().startswith(("http://", "https://", "mailto:", "#", "bancada://")):
                del el["href"]
            else:
                el["target"] = "_blank"
                el["rel"] = "noopener noreferrer"
        for attr in list(el.attrs.keys()):
            if attr.startswith("data-") or attr in ("style", "id", "dir", "role"):
                if el.name not in keep_attrs_tags:
                    del el[attr]
        if el.get("class") and el.name in keep_class_tags:
            keep = [c for c in el["class"] if c.startswith(("faq-", "img-", "attach-", "btn"))]
            if keep:
                el["class"] = keep
            else:
                del el["class"]
        elif el.get("class"):
            del el["class"]

    return str(soup)


def _parse_cookies_json(raw_text: str) -> Dict[str, str]:
    try:
        parsed = json.loads(raw_text)
    except (TypeError, json.JSONDecodeError):
        return {}
    if isinstance(parsed, dict):
        return {str(k): str(v) for k, v in parsed.items() if v}
    if isinstance(parsed, list):
        return {
            str(c["name"]): str(c["value"])
            for c in parsed
            if isinstance(c, dict) and c.get("name") and c.get("value")
        }
    return {}


def _load_sharepoint_cookie_sources() -> List[Tuple[str, Dict[str, str]]]:
    """
    Retorna fontes de cookies SharePoint ordenadas por prioridade:
    1) system_settings['SHAREPOINT_SESSION_COOKIES'] (descriptografado via Fernet — mais recente)
    2) uploads/faq/sharepoint_cookies.json (fallback local)
    """
    sources: List[Tuple[str, Dict[str, str]]] = []
    try:
        from src.crypto_utils import decrypt_value
        from src.database.settings_db import get_setting

        saved = get_setting("SHAREPOINT_SESSION_COOKIES", "")
        if saved:
            dec = decrypt_value(saved) if str(saved).startswith("gAAAA") else str(saved)
            db_cks = _parse_cookies_json(dec)
            if db_cks:
                sources.append(("db", db_cks))
    except Exception:
        pass

    ck_file = PROJECT_ROOT / "uploads" / "faq" / "sharepoint_cookies.json"
    if ck_file.is_file():
        try:
            f_cks = _parse_cookies_json(ck_file.read_text(encoding="utf-8"))
            if f_cks:
                sources.append(("file", f_cks))
        except OSError:
            pass
    return sources


def download_faq_media_from_sharepoint(item: Dict[str, Any]) -> Dict[str, Any]:
    """Baixa imagens e vídeos pendentes de um FAQ usando cookies SharePoint (DB -> arquivo)."""
    import requests

    cookie_sources = _load_sharepoint_cookie_sources()
    if not cookie_sources:
        return {"ok": False, "error": "Sessão SharePoint ausente (configure/renove cookies do SharePoint).", "images_downloaded": 0, "videos_downloaded": 0}

    title = str(item.get("titulo") or "Geral")
    slug = slugify_faq_title(title)
    raw = str(item.get("conteudo") or "")
    url = str(item.get("url") or "")
    img_urls: List[str] = []
    vid_urls: List[str] = []

    if is_html_faq_content(raw) and BeautifulSoup is not None:
        soup = BeautifulSoup(raw, "html.parser")
        for d in soup.find_all("div", class_="imagePlugin"):
            u = _normalize_sp_url(d.get("data-imageurl") or "")
            if u and "sharepoint.com" in u:
                img_urls.append(u)
        for im in soup.find_all("img"):
            u = _normalize_sp_url(im.get("src") or im.get("data-sp-originalimgsrc") or "")
            if u and "sharepoint.com" in u and "userphoto.jpg" not in u and "fabric-cdn-prod" not in u:
                img_urls.append(u)
        for ve in soup.find_all("div", class_="sp-video-embed"):
            u = _normalize_sp_url(ve.get("data-videourl") or "")
            if u and "sharepoint.com" in u:
                vid_urls.append(u)
    else:
        img_urls, vid_urls = extract_markdown_media_references(raw, md_server_rel_url=url)

    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    img_dl = 0
    vid_dl = 0
    failed = 0
    last_error = ""

    def _sp_get(target_url: str, stream: bool = False):
        nonlocal last_error
        for _src_name, cks in cookie_sources:
            r = requests.get(
                target_url,
                cookies=cks,
                headers=headers,
                timeout=60 if stream else 20,
                stream=stream,
                allow_redirects=True,
            )
            final_url = (r.url or "").lower()
            ct = (r.headers.get("Content-Type") or "").lower()
            if r.status_code == 200 and "authenticate.aspx" not in final_url and "login.microsoftonline.com" not in final_url and "text/html" not in ct:
                return r
            last_error = f"HTTP {r.status_code} ({ct or 'sem content-type'})"
            r.close()
        return None

    for u in dict.fromkeys(img_urls):
        if _find_local_image_rel(u, title):
            continue
        clean_fn = unquote(u.split("/")[-1].split("?")[0]).strip()
        if not clean_fn:
            continue
        try:
            r = _sp_get(u, stream=False)
            if r is not None and r.content:
                dest_dir = IMAGE_FAQ_DIR / slug
                dest_dir.mkdir(parents=True, exist_ok=True)
                (dest_dir / clean_fn).write_bytes(r.content)
                img_dl += 1
            else:
                failed += 1
        except Exception as exc:
            last_error = str(exc)
            failed += 1

    for u in dict.fromkeys(vid_urls):
        if _find_local_video_rel(u, title):
            continue
        clean_fn = unquote(u.split("/")[-1].split("?")[0]).strip()
        if not clean_fn:
            continue
        try:
            r = _sp_get(u, stream=True)
            if r is not None:
                with r:
                    dest_dir = VIDEO_FAQ_DIR / slug
                    dest_dir.mkdir(parents=True, exist_ok=True)
                    dest = dest_dir / clean_fn
                    with dest.open("wb") as fh:
                        for chunk in r.iter_content(chunk_size=65536):
                            if chunk:
                                fh.write(chunk)
                    if dest.stat().st_size > 1000:
                        vid_dl += 1
                    else:
                        dest.unlink(missing_ok=True)
                        failed += 1
            else:
                failed += 1
        except Exception as exc:
            last_error = str(exc)
            failed += 1

    return {
        "ok": True,
        "images_downloaded": img_dl,
        "videos_downloaded": vid_dl,
        "failed": failed,
        "last_error": last_error if failed else "",
        "total_images": len(dict.fromkeys(img_urls)),
        "total_videos": len(dict.fromkeys(vid_urls)),
    }


def scan_local_videos(dir_path: Path = VIDEO_FAQ_DIR) -> List[Dict[str, Any]]:
    """Lista vídeos locais disponíveis em uploads/faq/videos/."""
    videos: List[Dict[str, Any]] = []
    if not dir_path.exists():
        return videos
    for f in sorted(dir_path.rglob("*")):
        if f.is_file() and f.suffix.lower() in VIDEO_EXTS and f.stat().st_size > 1000:
            rel = f.relative_to(dir_path).as_posix()
            cat = f.parent.name if f.parent != dir_path else "Geral"
            st_size = f.stat().st_size
            videos.append(
                {
                    "titulo": f.stem,
                    "nome_arquivo": f.name,
                    "categoria": cat.replace("_", " "),
                    "local_rel": rel,
                    "has_local": True,
                    "tamanho_bytes": st_size,
                    "tamanho": format_file_size(st_size),
                    "extensao": f.suffix.lower(),
                    "origem": "Servidor Local",
                    "url": "",
                }
            )
    return videos


def scan_local_images(dir_path: Path = IMAGE_FAQ_DIR) -> List[Dict[str, Any]]:
    """Lista imagens locais disponíveis em uploads/faq/imagens/."""
    imgs: List[Dict[str, Any]] = []
    if not dir_path.exists():
        return imgs
    for f in sorted(dir_path.rglob("*")):
        if f.is_file() and f.suffix.lower() in IMAGE_EXTS and f.stat().st_size > 200:
            rel = f.relative_to(dir_path).as_posix()
            cat = f.parent.name if f.parent != dir_path else "Geral"
            st_size = f.stat().st_size
            imgs.append(
                {
                    "titulo": f.stem,
                    "nome_arquivo": f.name,
                    "categoria": cat,
                    "local_rel": rel,
                    "has_local": True,
                    "tamanho_bytes": st_size,
                    "tamanho": format_file_size(st_size),
                    "extensao": f.suffix.lower(),
                    "origem": "Servidor Local",
                    "url": "",
                }
            )
    return imgs


def _build_sp_img_folder_url(folder_name: str) -> str:
    base_url = get_faq_settings()["image_faq_url"]
    if not folder_name:
        return base_url
    folder_part = folder_name.replace(" > ", "/")
    encoded = quote(f"/sites/dit-manutencao/Shared Documents/Tutoriais-FAQs/Imagens FAQ/{folder_part}")
    return (
        "https://ministeriopublicoms.sharepoint.com/sites/dit-manutencao/Shared%20Documents/"
        f"Forms/AllItems.aspx?id={encoded}&viewid=fa6fa6a3%2Dc035%2D4588%2Da4c8%2D6df7e448e42d"
    )


def load_links_uteis() -> List[Dict[str, str]]:
    """Carrega links úteis rápidos de temp/links_uteis_template.json."""
    if not LINKS_JSON_PATH.exists():
        return []
    try:
        data = json.loads(LINKS_JSON_PATH.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except (OSError, json.JSONDecodeError):
        return []


def _fetch_db_rows_safe(sql: str) -> List[Tuple[Any, ...]]:
    from src.database.connection import get_connection

    conn = None
    try:
        conn = get_connection()
        cur = conn.cursor()
        cur.execute(sql)
        return cur.fetchall()
    except Exception:
        return []
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def load_faqs_list(include_content: bool = True) -> List[Dict[str, Any]]:
    """
    Carrega FAQs priorizando .md locais (pasta configurada → uploads/faq/manuais_markdown),
    com fallback automático para a tabela `faqs` do banco de dados.
    """
    kind, md_dir, _ = resolve_markdown_faq_source()
    if kind in ("local_path", "local_cache") and md_dir is not None:
        local_md = scan_local_markdown_faqs(md_dir)
        if local_md:
            src_tag = "markdown_local" if kind == "local_path" else "markdown_cache"
            items: List[Dict[str, Any]] = []
            for idx, item in enumerate(local_md, start=1):
                raw = str(item.get("conteudo") or "")
                items.append(
                    {
                        "id": idx,
                        "titulo": str(item.get("titulo") or "Sem Título"),
                        "tipo_faq": str(item.get("tipo_faq") or "Geral"),
                        "url": str(item.get("url") or ""),
                        "sp_open_url": extract_sharepoint_origin_url(raw, fallback_url=str(item.get("url") or "")),
                        "is_html": False,
                        "source": src_tag,
                        "data_atualizacao": "",
                        "conteudo": raw if include_content else "",
                    }
                )
            return items

    rows = _fetch_db_rows_safe(
        "SELECT id, titulo, tipo_faq, url, data_atualizacao, conteudo "
        "FROM faqs ORDER BY tipo_faq, titulo"
    )
    items = []
    for r in rows:
        raw = str(r[5] or "")
        is_html = is_html_faq_content(raw)
        slug = str(r[1] or "Geral")
        content_out = ""
        if include_content:
            content_out = parse_sharepoint_html_clean(raw, faq_slug=slug) if is_html else raw
        items.append(
            {
                "id": int(r[0]),
                "titulo": str(r[1] or "Sem Título"),
                "tipo_faq": str(r[2] or "Geral"),
                "url": str(r[3] or ""),
                "sp_open_url": extract_sharepoint_origin_url(raw, fallback_url=str(r[3] or "")),
                "is_html": is_html,
                "source": "db_html" if is_html else "db_markdown",
                "data_atualizacao": str(r[4] or ""),
                "conteudo": content_out,
            }
        )
    return items


def load_faq_raw_by_id(faq_id: int) -> Optional[Dict[str, Any]]:
    """Retorna registro bruto de um FAQ (para exportação offline HTML)."""
    kind, md_dir, _ = resolve_markdown_faq_source()
    if kind in ("local_path", "local_cache") and md_dir is not None:
        local_md = scan_local_markdown_faqs(md_dir)
        if local_md and 1 <= faq_id <= len(local_md):
            it = local_md[faq_id - 1]
            return {
                "id": faq_id,
                "titulo": str(it.get("titulo") or "Tutorial"),
                "tipo_faq": str(it.get("tipo_faq") or "Geral"),
                "url": str(it.get("url") or ""),
                "conteudo": str(it.get("conteudo") or ""),
            }
    rows = _fetch_db_rows_safe(
        f"SELECT id, titulo, tipo_faq, url, conteudo FROM faqs WHERE id = {int(faq_id)}"
    )
    if not rows:
        return None
    r = rows[0]
    return {
        "id": int(r[0]),
        "titulo": str(r[1] or "Tutorial"),
        "tipo_faq": str(r[2] or "Geral"),
        "url": str(r[3] or ""),
        "conteudo": str(r[4] or ""),
    }


def export_faq_to_standalone_html(item: Dict[str, Any]) -> Tuple[str, str]:
    """
    Gera HTML autocontido offline idêntico ao exportador oficial do Streamlit (AmbientesHub):
    - Topbar fixa com `☰ Índice`, título e `↑ Topo`
    - Drawer lateral com Índice automático (`h1`/`h2`/`h3`) e ScrollSpy
    - Imagens locais embutidas em base64 com Lightbox ao clicar
    - Blocos de código com botão `📋 Copiar` e tabelas responsivas
    """
    title = str(item.get("titulo") or "Tutorial")
    category = str(item.get("tipo_faq") or "Geral")
    url = str(item.get("url") or "")
    raw = str(item.get("conteudo") or "")
    fname = f"{slugify_faq_title(title)}_offline.html"

    def _local_b64_loader(img_url: str, faq_title: str) -> str:
        rel = _find_local_image_rel(img_url, faq_title)
        if not rel:
            return ""
        return _image_to_base64_data_uri(IMAGE_FAQ_DIR / rel)

    if raw.strip() and not is_html_faq_content(raw):
        html_doc = export_markdown_to_standalone_html(
            md_text=raw,
            title=title,
            category=category,
            md_server_rel_url=url,
            image_loader=_local_b64_loader,
        )
        return fname, html_doc

    cleaned_body = parse_sharepoint_html_clean(raw, faq_slug=title, for_export=True)
    if url:
        safe_url = html.escape(url, quote=True)
        cleaned_body = (
            f'<div class="attach-card" style="margin-top:0;"><div class="attach-info">'
            f'<span class="attach-badge">ORIGEM</span><strong>Página original no SharePoint</strong>'
            f'</div><a class="attach-btn" href="{safe_url}" target="_blank" rel="noopener noreferrer">Abrir no SharePoint ↗</a></div>'
            + cleaned_body
        )
    return fname, wrap_html_in_ambienteshub_shell(cleaned_body, title=title, category=category)


def load_faqs_full_payload() -> Dict[str, Any]:
    """Payload consolidado para as 4 subabas da página FAQ & Tutoriais."""
    cfg = get_faq_settings()
    md_kind, md_dir, md_setting = resolve_markdown_faq_source()
    faqs = load_faqs_list(include_content=True)
    local_videos = scan_local_videos(VIDEO_FAQ_DIR)
    local_by_name = {v["nome_arquivo"].lower(): v for v in local_videos}
    local_by_title = {v["titulo"].lower(): v for v in local_videos}

    cat_video_rows = _fetch_db_rows_safe(
        "SELECT id, titulo, categoria, nome_arquivo, url, caminho_relativo, tamanho_bytes "
        "FROM faq_videos ORDER BY categoria, titulo"
    )
    videos: List[Dict[str, Any]] = []
    used_local_rels = set()
    for r in cat_video_rows:
        fname = str(r[3] or "")
        ftitle = str(r[1] or fname)
        matched = local_by_name.get(fname.lower()) or local_by_title.get(ftitle.lower())
        local_rel = matched["local_rel"] if matched else None
        if local_rel:
            used_local_rels.add(local_rel)
        sz_bytes = matched["tamanho_bytes"] if matched else int(r[6] or 0)
        videos.append(
            {
                "id": int(r[0]),
                "titulo": ftitle,
                "categoria": str(r[2] or "Geral"),
                "nome_arquivo": fname,
                "url": str(r[4] or cfg["video_faq_url"] or ""),
                "local_rel": local_rel,
                "has_local": bool(local_rel),
                "tamanho_bytes": sz_bytes,
                "tamanho": format_file_size(sz_bytes),
                "extensao": Path(fname).suffix.lower() if fname else ".mp4",
                "origem": "Servidor Local" if local_rel else "SharePoint Online",
            }
        )
    # Adiciona vídeos enviados localmente que não estão no catálogo do SharePoint
    for lv in local_videos:
        if lv["local_rel"] not in used_local_rels:
            videos.append(lv)

    local_images = scan_local_images(IMAGE_FAQ_DIR)
    local_img_by_folder: Dict[str, List[Dict[str, Any]]] = {}
    for im in local_images:
        local_img_by_folder.setdefault(im["categoria"], []).append(im)

    cat_img_rows = _fetch_db_rows_safe(
        "SELECT id, titulo, categoria, nome_arquivo, url, caminho_relativo, tamanho_bytes "
        "FROM faq_imagens ORDER BY categoria, titulo"
    )
    cat_img_by_cat: Dict[str, List[Dict[str, Any]]] = {}
    for r in cat_img_rows:
        c_cat = str(r[2] or "Geral")
        cat_img_by_cat.setdefault(c_cat, []).append(
            {
                "id": int(r[0]),
                "titulo": str(r[1] or Path(str(r[3] or "")).stem),
                "categoria": c_cat,
                "nome_arquivo": str(r[3] or ""),
                "url": str(r[4] or cfg["image_faq_url"] or ""),
                "tamanho_bytes": int(r[6] or 0),
                "tamanho": format_file_size(int(r[6] or 0)),
            }
        )

    folders_list: List[Dict[str, Any]] = []
    seen_slugs = set()
    total_imagens = 0
    total_imagens_local = 0

    for cat_name, c_imgs in cat_img_by_cat.items():
        cat_slug = slugify_faq_title(cat_name)
        seen_slugs.add(cat_slug)
        seen_slugs.add(cat_name)
        local_imgs = local_img_by_folder.get(cat_slug, []) or local_img_by_folder.get(cat_name, [])
        combined = list(local_imgs)
        local_names = {x["nome_arquivo"].lower() for x in local_imgs}
        for ci in c_imgs:
            if ci["nome_arquivo"].lower() not in local_names:
                combined.append(
                    {
                        "titulo": ci["titulo"],
                        "nome_arquivo": ci["nome_arquivo"],
                        "categoria": cat_name,
                        "local_rel": None,
                        "has_local": False,
                        "url": ci["url"],
                        "tamanho_bytes": ci["tamanho_bytes"],
                        "tamanho": ci["tamanho"],
                        "extensao": Path(ci["nome_arquivo"]).suffix.lower() if ci["nome_arquivo"] else ".png",
                        "origem": "SharePoint Online",
                    }
                )
        combined.sort(key=lambda x: x["titulo"].lower())
        local_count = sum(1 for x in combined if x.get("has_local"))
        total_imagens += len(combined)
        total_imagens_local += local_count
        folder_group = cat_name.split(" > ")[0] if " > " in cat_name else "Imagens FAQ"
        folders_list.append(
            {
                "titulo": cat_name,
                "categoria": folder_group,
                "slug": cat_slug,
                "imagens": combined,
                "total": len(combined),
                "local_count": local_count,
                "url": _build_sp_img_folder_url(cat_name),
            }
        )

    for cat, imgs in local_img_by_folder.items():
        cat_slug = slugify_faq_title(cat)
        if cat not in seen_slugs and cat_slug not in seen_slugs:
            imgs_sorted = sorted(imgs, key=lambda x: x["titulo"].lower())
            total_imagens += len(imgs_sorted)
            total_imagens_local += len(imgs_sorted)
            folders_list.append(
                {
                    "titulo": cat.replace("_", " "),
                    "categoria": "Upload Local",
                    "slug": cat_slug,
                    "imagens": imgs_sorted,
                    "total": len(imgs_sorted),
                    "local_count": len(imgs_sorted),
                    "url": _build_sp_img_folder_url(cat.replace("_", " ")),
                }
            )
            seen_slugs.add(cat)
            seen_slugs.add(cat_slug)

    folders_list.sort(key=lambda x: (x["categoria"].lower(), x["titulo"].lower()))
    links = load_links_uteis()

    return {
        "faqs": faqs,
        "videos": videos,
        "imagens_folders": folders_list,
        "links_uteis": links,
        "config": {
            "video_faq_url": cfg["video_faq_url"],
            "image_faq_url": cfg["image_faq_url"],
            "markdown_faq_url": cfg["markdown_faq_path"],
            "markdown_faq_path": cfg["markdown_faq_path"],
            "markdown_source_kind": md_kind,
            "markdown_source_label": _markdown_source_label(md_kind, md_dir, md_setting),
        },
        "counts": {
            "faqs": len(faqs),
            "faqs_markdown": sum(1 for f in faqs if not f.get("is_html")),
            "videos": len(videos),
            "videos_local": sum(1 for v in videos if v.get("has_local")),
            "imagens": total_imagens,
            "imagens_local": total_imagens_local,
            "pastas": len(folders_list),
            "links": len(links),
        },
    }
