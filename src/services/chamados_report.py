# -*- coding: utf-8 -*-
"""Gerador puro de relatório HTML interativo de chamados (sem dependência do Streamlit)."""

from datetime import datetime
import pandas as pd

from src.services.ticket_enrichment import format_br_datetime


def build_chamados_html_report(df: pd.DataFrame, comments_by_ticket: dict | None = None) -> str:
    """Gera relatório HTML interativo dos chamados filtrados (com descrição, andamento e comentários)."""
    import html as html_lib

    comments_map = comments_by_ticket or {}
    total = len(df) if df is not None else 0
    now_br = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    def _safe(val) -> str:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return ""
        s = str(val).strip()
        return "" if s.lower() in ("nan", "none", "null", "<na>") else s

    def _fmt_br_dt(val) -> str:
        return format_br_datetime(val, fallback="-")

    cards_html: list[str] = []
    loc_options: set[str] = set()
    user_options: set[str] = set()
    base_options: set[str] = set()
    tag_options: set[str] = set()

    if df is not None and not df.empty:
        for _, row in df.iterrows():
            cid = _safe(row.get("id", ""))
            if cid.endswith(".0"):
                cid = cid[:-2]
            base = _safe(row.get("base", "")) or "N/D"
            status = _safe(row.get("status", "")) or "Aberto"
            tag = _safe(row.get("tag", "")) or "SEM TAG"
            titulo = _safe(row.get("titulo", "")) or f"Chamado #{cid}"
            cidade_predio = _safe(row.get("cidade_predio", ""))
            unidade = _safe(row.get("unidade", ""))
            localidade = _safe(row.get("localidade_fisica", ""))
            loc_parts = list(dict.fromkeys([p for p in (cidade_predio, unidade, localidade) if p]))
            loc_display = " • ".join(loc_parts) if loc_parts else "Localidade não informada"

            usuario = _safe(row.get("usuario", "")) or _safe(row.get("id_cliente", "")) or "Não informado"
            loc_options.add(loc_display)
            user_options.add(usuario)
            base_options.add(base.upper())
            tag_options.add(tag.upper())
            criado = _fmt_br_dt(row.get("data_criacao", ""))
            atualizado = _fmt_br_dt(row.get("data_atualizacao", ""))
            hostname = _safe(row.get("hostname", "")) or "-"
            ip_origem = _safe(row.get("ip_origem", "")) or "-"
            link = _safe(row.get("link", ""))
            descricao = _safe(row.get("descricao", ""))
            andamento = _safe(row.get("andamento", ""))

            base_cls = "badge-otrs" if "otrs" in base.lower() else ("badge-cit" if "citsmart" in base.lower() else "")
            status_cls = "badge-open" if status.lower() == "aberto" else ""
            search_blob = html_lib.escape(
                f"{cid} {titulo} {loc_display} {usuario} {tag} {hostname}".lower(),
                quote=True,
            )

            link_html = ""
            if link.lower().startswith(("http://", "https://")):
                safe_link = html_lib.escape(link, quote=True)
                link_html = f"<div class='info-item no-print'><b>🔗 Link:</b> <a href='{safe_link}' target='_blank' rel='noopener'>Abrir no sistema</a></div>"

            desc_html = f"<div class='sec'><div class='sec-title'>Descrição</div>{html_lib.escape(descricao)}</div>" if descricao else ""
            and_html = f"<div class='sec'><div class='sec-title'>Andamento / Anotações</div>{html_lib.escape(andamento)}</div>" if andamento else ""

            ticket_comments = comments_map.get(cid, [])
            comments_html = ""
            if ticket_comments:
                c_blocks = []
                for c in ticket_comments:
                    c_data = html_lib.escape(_safe(c.get("data", "")))
                    c_autor = html_lib.escape(_safe(c.get("autor", "")) or "Sistema")
                    c_texto = html_lib.escape(_safe(c.get("texto", "")))
                    c_blocks.append(
                        f"<div class='comment'><div class='comment-meta'>{c_autor} • {c_data}</div>{c_texto}</div>"
                    )
                comments_html = f"<div class='sec'><div class='sec-title'>Comentários ({len(ticket_comments)})</div>{''.join(c_blocks)}</div>"

            cards_html.append(
                f"""<details class='card' open data-id='{html_lib.escape(cid, quote=True)}' data-search='{search_blob}' data-loc='{html_lib.escape(loc_display, quote=True)}' data-user='{html_lib.escape(usuario, quote=True)}' data-base='{html_lib.escape(base.upper(), quote=True)}' data-tag='{html_lib.escape(tag.upper(), quote=True)}'>
<summary class='card-head'>
<div class='head-top'>
<div class='badges'><span class='badge {base_cls}'>{html_lib.escape(base.upper())}</span><span class='badge {status_cls}'>{html_lib.escape(status)}</span><span class='badge'>{html_lib.escape(tag.upper())}</span><span class='id-tag'>#{html_lib.escape(cid)}</span></div>
<label class='done-wrap no-print' onclick='event.stopPropagation()'><input type='checkbox' onchange='toggleDone("{html_lib.escape(cid, quote=True)}", this)' /> Concluído</label>
</div>
<div class='title'>{html_lib.escape(titulo)}</div>
<div class='loc-banner'>📍 Localidade: {html_lib.escape(loc_display)}</div>
</summary>
<div class='card-body'>
<div class='info-grid'>
<div class='info-item'><b>👤 Solicitante:</b> {html_lib.escape(usuario)}</div>
<div class='info-item'><b>🕒 Criado:</b> {html_lib.escape(criado)}</div>
<div class='info-item'><b>🔄 Atualizado:</b> {html_lib.escape(atualizado)}</div>
<div class='info-item'><b>💻 Hostname:</b> {html_lib.escape(hostname)}</div>
<div class='info-item'><b>🌐 IP:</b> {html_lib.escape(ip_origem)}</div>
{link_html}
</div>
{desc_html}
{and_html}
{comments_html}
</div></details>"""
            )

    def _build_select_options(values: set[str]) -> str:
        return "".join(
            f"<option value='{html_lib.escape(v, quote=True)}'>{html_lib.escape(v)}</option>"
            for v in sorted(values, key=lambda x: x.lower())
        )

    loc_opts_html = _build_select_options(loc_options)
    user_opts_html = _build_select_options(user_options)
    base_opts_html = _build_select_options(base_options)
    tag_opts_html = _build_select_options(tag_options)

    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Relatório de Chamados - Bancada STI</title>
<style>
  :root {{ --bg: #f1f5f9; --card: #ffffff; --border: #cbd5e1; --text: #0f172a; --muted: #475569; --accent: #0284c7; --loc-bg: #fef3c7; --loc-border: #f59e0b; --loc-text: #92400e; }}
  * {{ box-sizing: border-box; }}
  body {{ font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; background: var(--bg); color: var(--text); margin: 0; padding: 14px; line-height: 1.45; }}
  .container {{ max-width: 1020px; margin: 0 auto; }}
  .header {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px; margin-bottom: 14px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }}
  h1 {{ font-size: 1.25rem; margin: 0 0 4px 0; }}
  .meta {{ color: var(--muted); font-size: 0.85rem; }}
  .toolbar {{ display: flex; flex-wrap: wrap; gap: 8px; margin-top: 12px; }}
  .toolbar input {{ flex: 1 1 220px; padding: 8px 12px; border: 1px solid var(--border); border-radius: 8px; font-size: 0.9rem; }}
  .filters-row {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 8px; margin-top: 10px; }}
  .filters-row select {{ width: 100%; padding: 8px 10px; border: 1px solid var(--border); border-radius: 8px; font-size: 0.85rem; background: #fff; color: var(--text); }}
  .btn {{ border: 1px solid var(--border); background: #fff; color: var(--text); padding: 8px 12px; border-radius: 8px; font-size: 0.85rem; font-weight: 600; cursor: pointer; }}
  .btn-primary {{ background: var(--accent); color: #fff; border-color: var(--accent); }}
  details.card {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; margin-bottom: 12px; overflow: hidden; box-shadow: 0 1px 2px rgba(0,0,0,0.04); transition: opacity 0.2s ease; }}
  details.card.done {{ opacity: 0.58; border-left: 5px solid #10b981; }}
  summary.card-head {{ list-style: none; padding: 14px 16px; cursor: pointer; display: flex; flex-direction: column; gap: 8px; user-select: none; }}
  summary.card-head::-webkit-details-marker {{ display: none; }}
  .head-top {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 10px; }}
  .badges {{ display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }}
  .badge {{ font-size: 0.72rem; font-weight: 700; padding: 3px 8px; border-radius: 6px; background: #e2e8f0; color: #1e293b; text-transform: uppercase; }}
  .badge-otrs {{ background: #dbeafe; color: #1e40af; }}
  .badge-cit {{ background: #ccfbf1; color: #0f766e; }}
  .badge-open {{ background: #dcfce7; color: #166534; }}
  .id-tag {{ font-weight: 800; color: var(--accent); font-size: 0.95rem; }}
  .done-wrap {{ display: inline-flex; align-items: center; gap: 5px; font-size: 0.8rem; font-weight: 600; color: #047857; background: #ecfdf5; border: 1px solid #a7f3d0; padding: 4px 8px; border-radius: 8px; white-space: nowrap; }}
  .title {{ font-size: 1.05rem; font-weight: 700; color: var(--text); word-break: break-word; }}
  .loc-banner {{ background: var(--loc-bg); border: 1px solid var(--loc-border); color: var(--loc-text); padding: 7px 11px; border-radius: 8px; font-size: 0.88rem; font-weight: 700; display: flex; align-items: center; gap: 6px; word-break: break-word; }}
  .card-body {{ padding: 0 16px 16px 16px; border-top: 1px solid #e2e8f0; }}
  .info-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 8px 14px; margin: 12px 0; font-size: 0.84rem; color: #334155; }}
  .info-item b {{ color: #0f172a; }}
  .sec {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px 12px; margin-top: 10px; font-size: 0.86rem; white-space: pre-wrap; word-break: break-word; }}
  .sec-title {{ font-size: 0.78rem; font-weight: 700; text-transform: uppercase; color: var(--accent); margin-bottom: 4px; letter-spacing: 0.03em; }}
  .comment {{ background: #ffffff; border: 1px solid #cbd5e1; border-left: 4px solid #10b981; border-radius: 8px; padding: 9px 12px; margin-top: 8px; font-size: 0.85rem; white-space: pre-wrap; word-break: break-word; }}
  .comment-meta {{ font-size: 0.76rem; font-weight: 700; color: #047857; margin-bottom: 4px; }}
  @media print {{
    @page {{ margin: 10mm; }}
    body {{ background: #fff; padding: 0; font-size: 11px; }}
    .container {{ max-width: 100%; }}
    .no-print {{ display: none !important; }}
    details.card {{ box-shadow: none; break-inside: avoid; page-break-inside: avoid; border: 1px solid #94a3b8; margin-bottom: 8px; }}
    details.card.done {{ display: none; }}
  }}
</style>
</head>
<body>
<div class="container">
<div class='header'>
<h1>Relatório de Chamados (<span id='visibleCount'>{total}</span> de {total})</h1>
<div class='meta'>Gerado em {now_br} • Toque em qualquer chamado para expandir/recolher</div>
  <div class="toolbar no-print">
    <input id="quickSearch" type="search" placeholder="Filtrar rápido por localidade, nome, ID ou título..." oninput="filterCards()" />
    <button class="btn" onclick="clearFilters()">Limpar Filtros</button>
    <button class="btn" onclick="toggleAll(true)">Expandir Todos</button>
    <button class="btn" onclick="toggleAll(false)">Recolher Todos</button>
    <button class="btn btn-primary" onclick="window.print()">🖨️ Imprimir / PDF</button>
  </div>
  <div class="filters-row no-print">
    <select id="filterLoc" onchange="filterCards()">
      <option value="">📍 Todas as Localidades</option>
      {loc_opts_html}
    </select>
    <select id="filterUser" onchange="filterCards()">
      <option value="">👤 Todos os Usuários</option>
      {user_opts_html}
    </select>
    <select id="filterBase" onchange="filterCards()">
      <option value="">🖥️ Todos os Sistemas</option>
      {base_opts_html}
    </select>
    <select id="filterTag" onchange="filterCards()">
      <option value="">🏷️ Todas as Tags</option>
      {tag_opts_html}
    </select>
  </div>
</div>
{''.join(cards_html)}
</div>
<script>
function filterCards() {{
  const q = (document.getElementById('quickSearch').value || '').toLowerCase().trim();
  const loc = document.getElementById('filterLoc').value || '';
  const user = document.getElementById('filterUser').value || '';
  const base = document.getElementById('filterBase').value || '';
  const tag = document.getElementById('filterTag').value || '';
  const cards = document.querySelectorAll('details.card');
  let vis = 0;
  cards.forEach(c => {{
    const hay = c.getAttribute('data-search') || '';
    const matchQ = !q || hay.includes(q);
    const matchLoc = !loc || (c.getAttribute('data-loc') || '') === loc;
    const matchUser = !user || (c.getAttribute('data-user') || '') === user;
    const matchBase = !base || (c.getAttribute('data-base') || '') === base;
    const matchTag = !tag || (c.getAttribute('data-tag') || '') === tag;
    const show = matchQ && matchLoc && matchUser && matchBase && matchTag;
    c.style.display = show ? '' : 'none';
    if (show) vis++;
  }});
  document.getElementById('visibleCount').innerText = vis;
}}
function clearFilters() {{
  document.getElementById('quickSearch').value = '';
  document.getElementById('filterLoc').value = '';
  document.getElementById('filterUser').value = '';
  document.getElementById('filterBase').value = '';
  document.getElementById('filterTag').value = '';
  filterCards();
}}
function toggleAll(open) {{
  document.querySelectorAll('details.card').forEach(c => c.open = open);
}}
function toggleDone(id, cb) {{
  const card = cb.closest('details.card');
  if (card) card.classList.toggle('done', cb.checked);
}}
</script>
</body>
</html>"""


