# -*- coding: utf-8 -*-
import sys
from pathlib import Path

# Adiciona o diretório raiz e o diretório src ao sys.path para suportar importações diretas
root_dir = Path(__file__).resolve().parent.parent.parent
src_dir = Path(__file__).resolve().parent.parent
if str(root_dir) not in sys.path:
    sys.path.insert(0, str(root_dir))
if str(src_dir) not in sys.path:
    sys.path.insert(0, str(src_dir))

from datetime import datetime
import time
import pandas as pd
import re
import logging
import json
import html
import hashlib
from urllib.parse import urljoin
from ldap3 import SUBTREE
from config import (
    CITSMART_URL, CITSMART_NOVA_FILA, CITSMART_EMAIL, PASSWORD,
    HEADLESS, EXPLICIT_WAIT, DEBUG_DIR_CITSMART, INPUT_DIR_BRUTOS, DATA_DIR,
    setup_logging, save_df_to_excel_formatted,
    setup_ad_connection, fetch_ad_department, cleanup_old_files
)
from src.terminal import log, print_header, CYAN, GREEN, RED, YELLOW, WHITE

# ---------------------------
# Filtros e Constantes
# ---------------------------
GRUPO_MANUTENCAO = "[N1] Manutenção"
USUARIOS_AUTOMATICOS_IGNORAR = {
    "monitoramento adm mpms",
    "adm ticket por email"
}

logger = setup_logging(DEBUG_DIR_CITSMART / "citsmart_scraper.log", __name__)

logging.getLogger('urllib3.connectionpool').setLevel(logging.WARNING)

def salvar_screenshot(page, nome_etapa):
    ts = datetime.now().strftime("%H-%M-%S")
    filename = f"debug_citsmart_{ts}_{nome_etapa}.png"
    
    if any(k in nome_etapa.lower() for k in ["erro", "falha", "timeout"]):
        error_dir = DEBUG_DIR_CITSMART / "errors"
        error_dir.mkdir(parents=True, exist_ok=True)
        filepath = error_dir / filename
    else:
        filepath = DEBUG_DIR_CITSMART / filename
        
    try:
        page.screenshot(path=str(filepath))
        logger.debug(f"📸 Screenshot salvo: {filepath.name}")
    except Exception as e:
        logger.warning(f"Não foi possível salvar screenshot: {e}")

def fetch_setor_temp(conn, query_val, is_username=False):
    return fetch_ad_department(conn, query_val, is_username=is_username)


def _resolve_citsmart_user_and_device(
    ad_conn,
    cid: str,
    solicitante_nome: str,
    id_cliente: str,
    descricao: str,
    comments_list: list,
    cached_ip: str = "",
    cached_hostname: str = "",
) -> tuple[str, str, str]:
    """
    Resolve sAMAccountName (ID do Cliente), IP_Origem e Hostname para chamados CitSmart
    combinando e-mail/AD/SCCM/texto/histórico e sanitizando sentinelas inválidos.
    """
    from src.services.ticket_enrichment import (
        resolve_ticket_device_and_user,
        resolve_user_sam_account_name,
        sanitize_network_value,
    )

    clean_id = sanitize_network_value(id_cliente)
    if not clean_id and solicitante_nome:
        user_info = resolve_user_sam_account_name(
            usuario=solicitante_nome,
            id_cliente="",
            allow_ldap=bool(ad_conn),
        )
        clean_id = user_info.get("sam_account_name", "")

    resolved = resolve_ticket_device_and_user(
        {
            "id": cid,
            "usuario": solicitante_nome,
            "id_cliente": clean_id,
            "descricao": descricao,
            "ip_origem": sanitize_network_value(cached_ip),
            "hostname": sanitize_network_value(cached_hostname),
        },
        comments=comments_list,
        allow_network_fallbacks=True,
    )
    final_id = resolved.get("sam_account_name") or clean_id
    final_ip = resolved.get("ip_origem", "")
    final_host = resolved.get("hostname", "")
    return final_id, final_ip, final_host

def navigate_to_caixa_entrada(page):
    logger.info("Acessando portal inicial CitSmart e autenticando via Microsoft Entra ID...")
    page.goto(CITSMART_URL, wait_until="domcontentloaded", timeout=60000)

    try:
        login_input = page.locator("input[name='loginfmt'], input[type='email']").first
        login_input.wait_for(state="visible", timeout=30000)
        login_input.fill(CITSMART_EMAIL)
        
        btn_next = page.locator("#idSIButton9, input[type='submit']").first
        btn_next.click()
        
        pwd_input = page.locator("input[name='passwd'], input[type='password']").first
        pwd_input.wait_for(state="visible", timeout=30000)
        time.sleep(1)
        pwd_input.fill(PASSWORD or "")
        time.sleep(1)
        
        btn_submit = page.locator("#idSIButton9, input[type='submit']").first
        btn_submit.click()

        # Aguarda a tela KMSI ("Mantenha-se conectado" / "Stay signed in?") e clica
        time.sleep(2)
        try:
            kmsi_btn = page.locator("#idSIButton9").first
            if kmsi_btn.is_visible():
                logger.info("Pulando tela KMSI de manter conectado...")
                kmsi_btn.click()
        except Exception:
            pass

        logger.info("Aguardando carregamento da sessão do portal inicial...")
        citsmart_domain = CITSMART_URL.split("://")[-1].split("/")[0] if "://" in CITSMART_URL else CITSMART_URL
        for _ in range(15):
            time.sleep(1)
            if citsmart_domain and citsmart_domain in page.url and any("experienceCenter" in f.url or "portalservicos" in f.url for f in page.frames):
                logger.info("Sessão do portal CitSmart confirmada.")
                break

    except Exception as login_err:
        logger.info(f"ℹ️ Fluxo de login concluído ou sessão ativa detectada: {login_err}")

    # Navegação SPA usando window.location.href (compatibilidade total com o roteador AngularJS do CitSmart)
    nova_fila = CITSMART_NOVA_FILA or f"{CITSMART_URL.rstrip('/')}/inbox/lowcode/form/copilot_novo/default"
    logger.info(f"Navegando via SPA para: {nova_fila}")
    try:
        page.evaluate(f"window.location.href = '{nova_fila}';")
    except Exception:
        page.goto(nova_fila, wait_until="domcontentloaded", timeout=60000)
    time.sleep(4)

def expand_all_records_lowcode(target):
    logger.info("Tentando expandir registros (LowCode)...")
    try:
        time.sleep(2)
        dropdown = target.locator("#pageSize").first
        dropdown.wait_for(state="visible", timeout=30000)
        
        try:
            current = dropdown.input_value()
        except Exception:
            current = ""

        if "100" in current:
            logger.info("Já está exibindo 100 registros. Forçando toggle (100 -> 50 -> 100)...")
            dropdown.select_option("50")
            time.sleep(1)
            dropdown.select_option("100")
            time.sleep(1)
        else:
            dropdown.select_option("100")
            logger.info("Sucesso! Paginação alterada para 100 itens.")
            time.sleep(2)

        try:
            pager_info = target.locator("div[ng-if='totalTickets']").first
            if pager_info.count() > 0:
                text = (pager_info.text_content() or "").strip()
                logger.info(f"Paginação atualizada: {text}")
                match = re.search(r"de\s+(\d+)", text)
                if match:
                    return int(match.group(1))
        except Exception as e:
            logger.error(f"Aviso: Não consegui ler o texto da paginação. Erro: {e}")

        return 0
    except Exception as e:
        logger.error(f"Aviso ao expandir registros: {e}")
        return 0

def clean_html_comment(html_str, preserve_blank_lines: bool = False):
    if not html_str:
        return ""
    # Preserva quebras de linha semânticas antes de remover as tags HTML
    txt = re.sub(r'(?i)<\s*br\s*/?\s*>', '\n', html_str)
    txt = re.sub(r'(?i)</\s*(?:p|div|li|tr)\s*>', '\n', txt)
    txt = re.sub(r'<[^>]*>', ' ', txt)
    txt = html.unescape(txt)
    if preserve_blank_lines:
        lines = [line.strip() for line in txt.splitlines()]
        joined = "\n".join(lines).strip()
        return re.sub(r'\n{3,}', '\n\n', joined)
    lines = [line.strip() for line in txt.splitlines() if line.strip()]
    return "\n".join(lines)


def _format_citsmart_note_datetime(data_str: str, hora_str: str) -> str:
    """Converte dataRegistroStr ('YYYY-MM-DD') + horaregistro ('HH:MM') para 'DD/MM/YYYY HH:MM'."""
    d = str(data_str or "").strip()
    h = str(hora_str or "").strip()
    if d and re.match(r'^\d{4}-\d{2}-\d{2}$', d):
        y, m, day = d.split("-")
        d = f"{day}/{m}/{y}"
    if d and h:
        return f"{d} {h}"
    return d or h


def fetch_citsmart_ticket_details(
    browser_context,
    cid: str,
    assignment_id=None,
    base_url: str = "",
) -> tuple[str, list[dict]]:
    """
    Busca a descrição completa (com quebras de linha originais) e o histórico completo
    de comentários de um chamado CitSmart usando a sessão autenticada do Playwright.
    Retorna (descricao_formatada, lista_comentarios). Em caso de erro, retorna ("", []).
    """
    if not browser_context or not cid:
        return "", []

    base = (base_url or CITSMART_URL or "").rstrip("/")
    if not base:
        return "", []

    headers = {
        "Content-Type": "application/json;charset=UTF-8",
        "Accept": "application/json, text/plain, */*",
    }
    real_url = "/citsmart/serviceRequestIncident/serviceRequestIncident.load"
    detailed_desc = ""
    detailed_comments: list[dict] = []

    # 1. Descrição detalhada (preserva <br><br> e parágrafos originais)
    try:
        detail_url = f"{base}/citsmart/rest/citajax/ticket/serviceRequestIncident/checkExecutionPermissionAndRestoreRequest"
        detail_payload = {
            "object": {
                "idSolicitacaoServico": str(cid),
                "idItemTrabalho": str(assignment_id) if assignment_id is not None else "",
                "view": False,
                "advancedSearch": False,
                "reclassificar": "N",
                "commentMode": False,
            },
            "realUrl": real_url,
        }
        resp = browser_context.request.post(detail_url, data=json.dumps(detail_payload), headers=headers, timeout=15000)
        if resp.ok:
            data = resp.json()
            if isinstance(data, dict) and data.get("descricao"):
                detailed_desc = clean_html_comment(data.get("descricao", ""), preserve_blank_lines=True)
    except Exception as det_err:
        logger.debug(f"Aviso ao buscar descrição detalhada do chamado {cid}: {det_err}")

    # 2. Histórico completo de comentários (findOccurrenceNotes)
    try:
        notes_url = f"{base}/citsmart/rest/citajax/ticket/serviceRequestIncident/findOccurrenceNotes"
        cid_int = int(cid) if str(cid).isdigit() else cid
        item_int = int(assignment_id) if assignment_id is not None and str(assignment_id).isdigit() else assignment_id
        notes_payload = {
            "object": {
                "id": cid_int,
                "idItemTrabalho": item_int,
            },
            "realUrl": real_url,
        }
        resp_notes = browser_context.request.post(notes_url, data=json.dumps(notes_payload), headers=headers, timeout=15000)
        if resp_notes.ok:
            notes = resp_notes.json()
            if isinstance(notes, list):
                # CitSmart retorna do mais recente para o mais antigo; invertemos para ordem cronológica
                for note in reversed(notes):
                    if not isinstance(note, dict):
                        continue
                    raw_html = note.get("ocorrencia") or ""
                    if not raw_html or not str(raw_html).strip():
                        continue
                    texto_limpo = clean_html_comment(raw_html)
                    img_urls = extract_comment_image_urls(raw_html, base)
                    saved_imgs = download_comment_images(browser_context, cid, img_urls) if img_urls else []
                    if not texto_limpo and not saved_imgs:
                        continue
                    dt_fmt = _format_citsmart_note_datetime(
                        note.get("dataRegistroStr") or "",
                        note.get("horaregistro") or "",
                    )
                    autor = (
                        note.get("registradoPorNomeUsuario")
                        or note.get("registradopor")
                        or "Sistema"
                    )
                    item_comm = {
                        "data": dt_fmt or datetime.now().strftime("%d/%m/%Y %H:%M"),
                        "autor": str(autor).strip(),
                        "texto": texto_limpo,
                    }
                    if saved_imgs:
                        item_comm["imagens"] = saved_imgs
                    detailed_comments.append(item_comm)
    except Exception as notes_err:
        logger.debug(f"Aviso ao buscar histórico de comentários do chamado {cid}: {notes_err}")

    return detailed_desc, detailed_comments


def extract_comment_image_urls(html_str: str, base_url: str = "") -> list[str]:
    """Extrai URLs de tags <img> em comentários HTML do CitSmart."""
    if not html_str:
        return []
    raw_srcs = re.findall(r'(?i)<img\b[^>]*\bsrc=["\']([^"\']+)["\']', html_str)
    urls = []
    base = (base_url or CITSMART_URL or "").strip()
    for src in raw_srcs:
        clean_src = html.unescape(src).strip()
        if not clean_src or clean_src.lower().startswith("data:"):
            continue
        full_url = clean_src if clean_src.lower().startswith(("http://", "https://")) else urljoin(base.rstrip("/") + "/", clean_src)
        if full_url not in urls:
            urls.append(full_url)
    return urls


def download_comment_images(browser_context, cid: str, image_urls: list[str], output_root: Path = None) -> list[str]:
    """
    Baixa imagens embutidas em comentários do CitSmart usando a sessão autenticada do Playwright.
    Retorna caminhos relativos à raiz do projeto (ex.: data/anexos_chamados/129071/img_xxxx.png).
    """
    if not browser_context or not image_urls:
        return []

    safe_cid = re.sub(r'[^a-zA-Z0-9_-]', '', str(cid or ""))
    if not safe_cid:
        return []

    base_dir = Path(output_root) if output_root else (DATA_DIR / "anexos_chamados")
    ticket_dir = base_dir / safe_cid
    ticket_dir.mkdir(parents=True, exist_ok=True)

    ext_map = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/jpg": ".jpg",
        "image/gif": ".gif",
        "image/webp": ".webp",
        "image/bmp": ".bmp",
    }
    max_bytes = 10 * 1024 * 1024  # 10 MB por imagem
    saved_paths = []

    for url in image_urls:
        try:
            digest = hashlib.sha256(url.encode("utf-8")).hexdigest()[:12]
            existing = list(ticket_dir.glob(f"img_{digest}.*"))
            if existing:
                try:
                    rel = existing[0].resolve().relative_to(root_dir.resolve()).as_posix()
                except ValueError:
                    rel = str(existing[0].resolve())
                saved_paths.append(rel)
                continue

            resp = browser_context.request.get(url, timeout=15000)
            if not resp.ok:
                logger.warning(f"⚠️ Falha HTTP {resp.status} ao baixar imagem do chamado {safe_cid}: {url}")
                continue

            ctype = (resp.headers.get("content-type") or "").split(";")[0].strip().lower()
            if ctype and not ctype.startswith("image/"):
                logger.warning(f"⚠️ Conteúdo ignorado (não é imagem: {ctype}) no chamado {safe_cid}")
                continue

            body = resp.body()
            if not body or len(body) > max_bytes:
                logger.warning(f"⚠️ Imagem vazia ou acima do limite (10 MB) no chamado {safe_cid}")
                continue

            ext = ext_map.get(ctype, ".png")
            out_file = ticket_dir / f"img_{digest}{ext}"
            out_file.write_bytes(body)
            try:
                rel = out_file.resolve().relative_to(root_dir.resolve()).as_posix()
            except ValueError:
                rel = str(out_file.resolve())
            saved_paths.append(rel)
        except Exception as img_err:
            logger.warning(f"⚠️ Não foi possível baixar imagem do comentário do chamado {safe_cid}: {img_err}")

    return saved_paths


def process_page(frame, captured_tickets, ad_conn=None, cache=None, browser_context=None):
    # 1. Obtém os IDs realmente exibidos na tabela da tela para evitar chamados de outras filas/páginas
    dom_cids = set()
    try:
        rows = frame.locator("#table tbody tr")
        row_count = rows.count()
        for idx in range(row_count):
            try:
                el = rows.nth(idx).locator("xpath=.//div[@ng-switch-when='1']").first
                if el.count() > 0:
                    text_c = el.text_content() or ""
                    m = re.search(r'\d+', text_c)
                    if m:
                        dom_cids.add(m.group(0))
            except Exception:
                pass
        if dom_cids:
            logger.info(f"🎯 IDs legítimos detectados na tabela DOM da tela ({len(dom_cids)}): {sorted(list(dom_cids))}")
    except Exception as dom_err:
        logger.debug(f"Aviso ao ler IDs do DOM: {dom_err}")

    # Processamento a partir de tickets interceptados pela rede JSON (Processo Ultra-Rápido)
    if captured_tickets and isinstance(captured_tickets, list) and len(captured_tickets) > 0:
        candidates = captured_tickets
        if dom_cids:
            filtered = [t for t in candidates if str(t.get("ticket_id", "") or t.get("id", "")) in dom_cids]
            if filtered:
                candidates = filtered
                logger.info(f"⚡ [PROCESSO ULTRA-RÁPIDO] Filtrado para {len(candidates)} chamados correspondentes à tabela da fila!")
            else:
                logger.info(f"⚡ [PROCESSO ULTRA-RÁPIDO] Processando {len(candidates)} chamados capturados diretamente via JSON de rede!")
        
        collected = []
        for idx, ticket in enumerate(candidates):
            try:
                cid = str(ticket.get("ticket_id", "") or ticket.get("id", ""))
                if not cid:
                    continue

                # Filtro estrito de Grupo Atual (Fail-Closed: exige confirmação de Manutenção)
                grupo_atual = str(
                    ticket.get("assignments_groupname")
                    or ticket.get("grupo_atual")
                    or ticket.get("current_group")
                    or ticket.get("ticket_group")
                    or ticket.get("nome_grupo")
                    or ticket.get("group_name")
                    or ticket.get("sigla_grupo")
                    or ticket.get("grupo")
                    or ticket.get("group")
                    or ticket.get("equipe")
                    or ticket.get("fila")
                    or ticket.get("responsavel_grupo")
                    or ""
                ).strip()
                import unicodedata as _ud
                grupo_norm = "".join(
                    c for c in _ud.normalize("NFKD", grupo_atual.lower()) if not _ud.combining(c)
                )
                if not grupo_norm or "manutencao" not in grupo_norm:
                    logger.info(f"⏭️ [IGNORADO GRUPO] Chamado {cid} fora do grupo Manutenção: '{grupo_atual or 'VAZIO'}'")
                    continue

                solicitante_nome = ticket.get("ticket_requester", "") or ticket.get("solicitante", "")
                if solicitante_nome and solicitante_nome.strip().lower() in USUARIOS_AUTOMATICOS_IGNORAR:
                    logger.info(f"⏭️ [IGNORADO AUTOMÁTICO] Chamado {cid} criado pelo usuário automático '{solicitante_nome}'")
                    continue

                id_cliente = ""
                email_solicitante = ticket.get("email_solicitante", "")
                if email_solicitante and "@" in email_solicitante:
                    id_cliente = email_solicitante.split("@")[0].strip()

                data_criacao = ""
                iso_str = ticket.get("ticket_creationdate_str", "") or ticket.get("data_criacao", "")
                if iso_str:
                    try:
                        clean_iso = iso_str.split(".")[0].replace("Z", "")
                        dt = datetime.strptime(clean_iso, "%Y-%m-%dT%H:%M:%S")
                        data_criacao = dt.strftime("%d/%m/%Y %H:%M")
                    except Exception:
                        data_criacao = iso_str

                comments_list = []
                if cache and cid in cache:
                    cached_comments_str = cache[cid].get('Comentários', '[]')
                    try:
                        comments_list = json.loads(cached_comments_str)
                    except Exception:
                        pass

                # Busca descrição completa (com quebras de linha) e todos os comentários via API de detalhe
                detailed_desc = ""
                if browser_context is not None:
                    detailed_desc, detailed_comments = fetch_citsmart_ticket_details(
                        browser_context,
                        cid,
                        assignment_id=ticket.get("assignments_id"),
                        base_url=CITSMART_URL,
                    )
                    for det_comm in detailed_comments:
                        existing_match = next(
                            (e for e in comments_list if e.get("data") == det_comm["data"] and e.get("texto") == det_comm["texto"]),
                            None,
                        )
                        if existing_match is None:
                            comments_list.append(det_comm)
                        elif det_comm.get("imagens") and not existing_match.get("imagens"):
                            existing_match["imagens"] = det_comm["imagens"]

                # Captura ocorrências/comentários do CitSmart (fallback/complemento do JSON da fila)
                ticket_ocorrencia = ticket.get("ticket_ocorrencia")
                if ticket_ocorrencia and ticket_ocorrencia.strip():
                    texto_limpo = clean_html_comment(ticket_ocorrencia)
                    img_urls = extract_comment_image_urls(ticket_ocorrencia, CITSMART_URL)
                    saved_imgs = download_comment_images(browser_context, cid, img_urls) if img_urls else []
                    if texto_limpo or saved_imgs:
                        data_reg = ticket.get("ticket_ocorrencia_dataregistro_br") or ticket.get("ticket_ocorrencia_dataregistro")
                        autor = ticket.get("responsible_ocorrencia") or "Sistema"
                        new_comment = {
                            "data": str(data_reg).strip() if data_reg else datetime.now().strftime("%d/%m/%Y %H:%M"),
                            "autor": str(autor).strip(),
                            "texto": texto_limpo
                        }
                        if saved_imgs:
                            new_comment["imagens"] = saved_imgs
                        existing_match = next(
                            (e for e in comments_list if e.get("data") == new_comment["data"] and e.get("texto") == new_comment["texto"]),
                            None,
                        )
                        if existing_match is None:
                            comments_list.append(new_comment)
                        elif saved_imgs and not existing_match.get("imagens"):
                            existing_match["imagens"] = saved_imgs

                raw_comments = ticket.get("comentarios") or ticket.get("comments") or []
                if isinstance(raw_comments, list):
                    for comm in raw_comments:
                        texto_limpo = clean_html_comment(comm.get("texto") or comm.get("comment") or "")
                        if not texto_limpo:
                            continue
                        new_comment = {
                            "data": comm.get("data") or comm.get("date") or "",
                            "autor": comm.get("autor") or comm.get("author") or "",
                            "texto": texto_limpo
                        }
                        if not any(e.get("data") == new_comment["data"] and e.get("texto") == new_comment["texto"] for e in comments_list):
                            comments_list.append(new_comment)

                comments_json = json.dumps(comments_list, ensure_ascii=False)

                if cache and cid in cache:
                    cached_ip = cache[cid].get('IP_Origem') or ""
                    cached_unidade = cache[cid].get('Unidade') or ""
                    cached_desc = detailed_desc or cache[cid].get('Descrição') or ""
                    cached_hostname = cache[cid].get('Hostname') or ""
                    cached_id_cliente = cache[cid].get('ID do Cliente') or ""
                    citsmart_base = (CITSMART_URL).rstrip('/')
                    id_cliente = id_cliente or cached_id_cliente
                    if cached_ip and cached_hostname and id_cliente:
                        collected.append({
                            "Chamado#": cid,
                            "ID do Cliente": id_cliente,
                            "Nome do Usuário": solicitante_nome,
                            "Unidade": cached_unidade or "Não encontrada no AD",
                            "Descrição": cached_desc,
                            "Data Criação": data_criacao,
                            "IP_Origem": cached_ip,
                            "Hostname": cached_hostname,
                            "Link": f"{citsmart_base}/citsmart/pages/serviceRequestIncident/serviceRequestIncident.load?iframe=true&language=pt-BR#/request?idRequest={cid}",
                            "Comentários": comments_json
                        })
                        logger.info(f"[{idx+1}/{len(candidates)}] ⚡ [CACHE MATCH] Chamado {cid} recuperado do cache!")
                        continue
                    else:
                        resolved_id, resolved_ip, resolved_host = _resolve_citsmart_user_and_device(
                            ad_conn, cid, solicitante_nome, id_cliente, cached_desc, comments_list,
                            cached_ip=cached_ip, cached_hostname=cached_hostname
                        )
                        collected.append({
                            "Chamado#": cid,
                            "ID do Cliente": resolved_id,
                            "Nome do Usuário": solicitante_nome,
                            "Unidade": cached_unidade or "Não encontrada no AD",
                            "Descrição": cached_desc,
                            "Data Criação": data_criacao,
                            "IP_Origem": resolved_ip,
                            "Hostname": resolved_host,
                            "Link": f"{citsmart_base}/citsmart/pages/serviceRequestIncident/serviceRequestIncident.load?iframe=true&language=pt-BR#/request?idRequest={cid}",
                            "Comentários": comments_json
                        })
                        continue

                desc_text = detailed_desc or ticket.get("ticket_description_long", "") or ticket.get("ticket_description", "")
                resolved_id, resolved_ip, resolved_host = _resolve_citsmart_user_and_device(
                    ad_conn, cid, solicitante_nome, id_cliente, desc_text, comments_list
                )
                id_cliente = resolved_id or id_cliente

                localidade = "Não encontrada no AD"
                if ad_conn:
                    if id_cliente:
                        localidade = fetch_setor_temp(ad_conn, id_cliente, is_username=True)
                    elif solicitante_nome:
                        localidade = fetch_setor_temp(ad_conn, solicitante_nome, is_username=False)
                else:
                    localidade = ticket.get("ticket_unit", "") or ticket.get("nome_unidade", "Não encontrada")

                citsmart_base = (CITSMART_URL).rstrip('/')
                collected.append({
                    "Chamado#": cid,
                    "ID do Cliente": id_cliente,
                    "Nome do Usuário": solicitante_nome,
                    "Unidade": localidade,
                    "Descrição": desc_text,
                    "Data Criação": data_criacao,
                    "IP_Origem": resolved_ip,
                    "Hostname": resolved_host,
                    "Link": f"{citsmart_base}/citsmart/pages/serviceRequestIncident/serviceRequestIncident.load?iframe=true&language=pt-BR#/request?idRequest={cid}",
                    "Comentários": comments_json
                })
                logger.info(f"[{idx+1}/{len(candidates)}] Processado JSON: {cid} (Login: {id_cliente})")
            except Exception as row_err:
                logger.error(f"Erro ao parsear ticket do JSON: {row_err}")
                continue

        if collected:
            return collected

    # 2. Fallback: Extração via DOM
    rows = frame.locator("#table tbody tr")
    row_count = rows.count()
    logger.info(f"Linhas detectadas no DOM: {row_count}")
    collected = []

    for idx in range(row_count):
        try:
            row = rows.nth(idx)
            def get_val(key, is_description=False):
                try:
                    el = row.locator(f"xpath=.//div[@ng-switch-when='{key}']").first
                    if el.count() > 0:
                        if is_description:
                            span = el.locator("span").first
                            if span.count() > 0:
                                return span.get_attribute("title") or (span.text_content() or "").strip()
                        return (el.text_content() or "").strip()
                except Exception:
                    pass
                return ""

            num_bruto = get_val("1")
            num_match = re.search(r'\d+', num_bruto)
            cid = num_match.group(0) if num_match else ""

            solicitante_full = get_val("6")
            data_criacao = get_val("9")

            solicitante_nome = solicitante_full
            id_cliente = ""
            if "(" in solicitante_full:
                try:
                    partes = solicitante_full.split("(")
                    solicitante_nome = partes[0].strip()
                    id_cliente = partes[1].replace(")", "").strip()
                except Exception:
                    pass

            grupo_atual = ""
            for switch_key in ["11", "12", "13", "14", "15", "16", "17", "18"]:
                val_td = get_val(switch_key)
                if val_td and ("[n1]" in val_td.lower() or "manutenção" in val_td.lower()):
                    grupo_atual = val_td
                    break

            if grupo_atual and "[n1] manutenção" not in grupo_atual.lower() and "manutenção" not in grupo_atual.lower():
                continue

            if solicitante_nome and solicitante_nome.strip().lower() in USUARIOS_AUTOMATICOS_IGNORAR:
                continue

            comments_json = cache[cid].get('Comentários', '[]') if (cache and cid in cache) else '[]'

            if cache and cid in cache:
                cached_ip = cache[cid].get('IP_Origem') or ""
                cached_unidade = cache[cid].get('Unidade') or ""
                cached_desc = cache[cid].get('Descrição') or ""
                cached_hostname = cache[cid].get('Hostname') or ""
                cached_id_cliente = cache[cid].get('ID do Cliente') or ""
                id_cliente = id_cliente or cached_id_cliente
                citsmart_base = (CITSMART_URL).rstrip('/')
                if cached_ip and cached_hostname and id_cliente:
                    collected.append({
                        "Chamado#": cid,
                        "ID do Cliente": id_cliente,
                        "Nome do Usuário": solicitante_nome,
                        "Unidade": cached_unidade or "Não encontrada no AD",
                        "Descrição": cached_desc,
                        "Data Criação": data_criacao,
                        "IP_Origem": cached_ip,
                        "Hostname": cached_hostname,
                        "Link": f"{citsmart_base}/citsmart/pages/serviceRequestIncident/serviceRequestIncident.load?iframe=true&language=pt-BR#/request?idRequest={cid}",
                        "Comentários": comments_json
                    })
                    continue

            descricao = get_val("10", is_description=True)
            resolved_id, resolved_ip, resolved_host = _resolve_citsmart_user_and_device(
                ad_conn,
                cid,
                solicitante_nome,
                id_cliente,
                descricao,
                [],
                cached_ip=cache[cid].get('IP_Origem', '') if (cache and cid in cache) else "",
                cached_hostname=cache[cid].get('Hostname', '') if (cache and cid in cache) else "",
            )
            id_cliente = resolved_id or id_cliente

            localidade = "Não encontrada no AD"
            if ad_conn:
                if id_cliente:
                    localidade = fetch_setor_temp(ad_conn, id_cliente, is_username=True)
                else:
                    localidade = fetch_setor_temp(ad_conn, solicitante_nome, is_username=False)

            citsmart_base = (CITSMART_URL).rstrip('/')
            collected.append({
                "Chamado#": cid,
                "ID do Cliente": id_cliente,
                "Nome do Usuário": solicitante_nome,
                "Unidade": localidade,
                "Descrição": descricao,
                "Data Criação": data_criacao,
                "IP_Origem": resolved_ip,
                "Hostname": resolved_host,
                "Link": f"{citsmart_base}/citsmart/pages/serviceRequestIncident/serviceRequestIncident.load?iframe=true&language=pt-BR#/request?idRequest={cid}",
                "Comentários": comments_json
            })
            logger.info(f"[{idx+1}/{row_count}] Lido DOM: {cid} (Login: {id_cliente})")
        except Exception:
            continue

    return collected

def ir_para_proxima_pagina(frame):
    try:
        btn_next = frame.locator("li.pagination-next").first
        if btn_next.count() == 0:
            return False
            
        cls = btn_next.get_attribute("class") or ""
        if "disabled" in cls:
            logger.info("Paginação encerrada: Botão 'Próximo' está desabilitado.")
            return False

        link_next = btn_next.locator("a").first
        if link_next.count() > 0:
            link_next.click()
            logger.info("Navegando para a próxima página...")
            time.sleep(3)
            return True
        return False
    except Exception as e:
        logger.error(f"Fim da paginação ou erro: {e}")
        return False

def scrape_citsmart():
    print_header("SCRAPER CITSMART - COLETA DE CHAMADOS", color=CYAN)
    logger.info("🤖 Iniciando processo de raspagem do CitSmart...")
    
    cache = {}
    try:
        out_dir = INPUT_DIR_BRUTOS
        existing_files = sorted(out_dir.glob("Chamados_CitSmart_*.xlsx"))
        if existing_files:
            latest_file = existing_files[-1]
            logger.info(f"📂 Carregando cache de descrições e comentários do arquivo mais recente: {latest_file.name}")
            df_old = pd.read_excel(latest_file, dtype=str)
            for _, row_old in df_old.iterrows():
                cid = str(row_old.get('Chamado#', '')).strip()
                desc = row_old.get('Descrição', '')
                ip = row_old.get('IP_Origem', '')
                link = row_old.get('Link', '')
                comments = row_old.get('Comentários', '[]')
                hostname = row_old.get('Hostname', '')
                id_cli = row_old.get('ID do Cliente', '')
                if cid:
                    clean_ip = str(ip).strip() if pd.notna(ip) and str(ip).strip().lower() not in ["nan", "none", "null"] else ''
                    clean_host = str(hostname).strip() if pd.notna(hostname) and str(hostname).strip().lower() not in ["nan", "none", "null"] else ''
                    clean_id_cli = str(id_cli).strip() if pd.notna(id_cli) and str(id_cli).strip().lower() not in ["nan", "none", "null"] else ''
                    clean_desc = str(desc).strip() if pd.notna(desc) and str(desc).strip().lower() not in ["nan", "none", "null"] else ''
                    clean_unid = str(row_old.get('Unidade', '')).strip() if pd.notna(row_old.get('Unidade')) and str(row_old.get('Unidade')).strip().lower() not in ["nan", "none", "null"] else ''
                    clean_link = str(link).strip() if pd.notna(link) and str(link).strip().lower() not in ["nan", "none", "null"] else ''
                    clean_comm = str(comments).strip() if pd.notna(comments) and str(comments).strip().lower() not in ["nan", "none", "null"] else '[]'
                    
                    cache[cid] = {
                        'ID do Cliente': clean_id_cli,
                        'Descrição': clean_desc,
                        'Unidade': clean_unid,
                        'IP_Origem': clean_ip,
                        'Hostname': clean_host,
                        'Link': clean_link,
                        'Comentários': clean_comm
                    }
            logger.info(f"⚡ Sucesso! {len(cache)} chamados carregados no cache do CitSmart.")
    except Exception as cache_err:
        logger.warning(f"⚠️ Aviso: Não foi possível carregar cache do CitSmart: {cache_err}")

    ad_conn = None
    try:
        ad_conn = setup_ad_connection()
        logger.info("Conexão AD estabelecida.")
    except Exception as e:
        logger.error(f"AD indisponível: {e}")

    todos_os_dados = []

    try:
        from playwright.sync_api import sync_playwright

        with sync_playwright() as p:
            browser = p.chromium.launch(
                headless=HEADLESS,
                args=["--no-sandbox", "--disable-dev-shm-usage", "--ignore-certificate-errors"]
            )
            context = browser.new_context(ignore_https_errors=True)
            page = context.new_page()

            captured_network_tickets = []
            def on_response(response):
                try:
                    url = response.url.lower()
                    if "tb_ticket_queue/list" in url:
                        ct = response.headers.get("content-type", "")
                        if "json" in ct or "text" in ct:
                            data = response.json()
                            candidate = data if isinstance(data, list) else (data.get("list", []) if isinstance(data, dict) else [])
                            if candidate:
                                captured_network_tickets.extend(candidate)
                                logger.info(f"🔥 [PLAYWRIGHT NETWORK] {len(candidate)} chamados interceptados da API CitSmart!")
                except Exception:
                    pass

            page.on("response", on_response)

            logger.info("🔑 Navegando até a caixa de entrada do CitSmart via Playwright...")
            navigate_to_caixa_entrada(page)

            # O CitSmart monta o aplicativo Copilot LowCode dentro de iframe[title='App']
            logger.info("Aguardando carregamento da fila de chamados no contexto do CitSmart...")
            target_context = None
            for _ in range(30):
                # Verifica no iframe App
                app_frame = page.frame_locator("iframe[title='App']").first
                try:
                    if app_frame.locator("#pageSize").count() > 0 or app_frame.locator("#table").count() > 0:
                        target_context = app_frame
                        logger.info("🎯 Contexto da fila CitSmart detectado: iframe[title='App'].")
                        break
                except Exception:
                    pass

                # Verifica na página principal como fallback
                try:
                    if page.locator("#pageSize").count() > 0 or page.locator("#table").count() > 0:
                        target_context = page
                        logger.info("🎯 Contexto da fila CitSmart detectado: Página Principal.")
                        break
                except Exception:
                    pass
                time.sleep(1)

            if target_context is None:
                target_context = page.frame_locator("iframe[title='App']").first

            expand_all_records_lowcode(target_context)

            pagina = 1
            while True:
                logger.info(f"📄 --- Processando Página {pagina} do CitSmart ---")
                
                dados_pagina = process_page(
                    target_context,
                    captured_network_tickets,
                    ad_conn=ad_conn,
                    cache=cache,
                    browser_context=context,
                )
                if dados_pagina:
                    todos_os_dados.extend(dados_pagina)
                    logger.info(f"Coletados {len(dados_pagina)} registros nesta página.")
                else:
                    logger.info("Aviso: Página retornou 0 registros.")

                if not ir_para_proxima_pagina(target_context):
                    break
                
                pagina += 1

            browser.close()
            logger.info("Navegador Playwright encerrado com sucesso.")

        if todos_os_dados:
            out_dir = INPUT_DIR_BRUTOS
            out_dir.mkdir(parents=True, exist_ok=True)
            ts = datetime.now().strftime("%Y-%m-%d-%H-%M-%S")
            file = out_dir / f"Chamados_CitSmart_{ts}.xlsx"

            df = pd.DataFrame(todos_os_dados)
            df = df.fillna("")
            widths = {
                'Chamado#': 15,
                'ID do Cliente': 20,
                'Nome do Usuário': 25,
                'Unidade': 40,
                'Descrição': 100,
                'Data Criação': 20,
                'IP_Origem': 15,
                'Hostname': 20,
                'Link': 40,
                'Comentários': 50
            }
            save_df_to_excel_formatted(
                df, file, sheet_name="Chamados",
                widths=widths, wrap_cols=['Descrição', 'Comentários'], height_col='Descrição'
            )

            logger.info(f"✅ SUCESSO! Total de {len(todos_os_dados)} chamados salvos em: {file.name}")
            cleanup_old_files(out_dir, "Chamados_CitSmart_*.xlsx", keep_count=10)
            return True
        else:
            logger.warning("⚠️ Nenhum dado foi coletado do CitSmart.")
            return False

    except Exception as e:
        logger.error(f"❌ Erro crítico no Scraper CitSmart: {e}", exc_info=True)
        return False

if __name__ == "__main__":
    if scrape_citsmart():
        sys.exit(0)
    else:
        sys.exit(1)
