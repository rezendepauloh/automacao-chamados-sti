/**
 * View: Painel de Chamados — Sistema Bancada STI PWA.
 * Espelha a experiência completa do Streamlit:
 * - Sidebar esquerda com filtros avançados (Modo Manter/Ocultar, Marcar Todos/Limpar Tudo,
 *   Intervalo de Datas, Status, TAG, Base, Localidade e Busca rápida)
 * - Accordion de atualização ao vivo ao clicar em "↻ Atualizar chamados"
 * - Botões "Exportar Filtrados (HTML)" e "Baixar Tabela em Alta Resolução (PNG)"
 * - Paginação client-side configurável (25 / 50 / 100 / 200)
 * - Botão "Abrir" por linha abrindo modal completo (#ff4b4b) com edição e comentários
 */

import { apiFetch } from "../api.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { renderPagination } from "../components/pagination.js";
import { escapeHtml, formatDateTimeBr, formatRelativeTime } from "../format.js";

const TAG_COLORS = [
  "#e91e63", "#00bcd4", "#4caf50", "#ff9800", "#9c27b0",
  "#3f51b5", "#009688", "#ff5722", "#607d8b", "#f44336",
  "#2196f3", "#8bc34a", "#ffc107", "#795548",
];

function tagColor(tag) {
  const s = String(tag || "").trim().toUpperCase();
  if (!s) return "#64748b";
  let hash = 0;
  for (let i = 0; i < s.length; i += 1) {
    hash = ((hash << 5) - hash + s.charCodeAt(i)) | 0;
  }
  return TAG_COLORS[Math.abs(hash) % TAG_COLORS.length];
}

function isOpenStatus(status) {
  const s = String(status || "").toLowerCase();
  return s.includes("aberto") || s.includes("atendimento") || s.includes("aguardando") || s.includes("pendente");
}

function statusBadge(status) {
  const open = isOpenStatus(status);
  const color = open ? "var(--warning-color)" : "var(--accent-ok)";
  const bg = open ? "rgba(255, 183, 77, 0.14)" : "rgba(0, 230, 118, 0.12)";
  return `<span style="display:inline-block;padding:2px 8px;border-radius:999px;font-size:0.74rem;font-weight:600;white-space:nowrap;color:${color};background:${bg};">${escapeHtml(status || "—")}</span>`;
}

function toIsoDate(raw) {
  if (!raw) return "";
  const s = String(raw).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  const d = new Date(s);
  if (Number.isNaN(d.getTime())) return "";
  return d.toISOString().slice(0, 10);
}

function downloadBlob(filename, blob) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function exportFilteredHtml(rows) {
  const nowStr = new Date().toLocaleString("pt-BR");
  const tableRows = rows
    .map(
      (i) => `
      <tr style="border-left:4px solid ${tagColor(i.tag)};">
        <td style="font-family:monospace;font-weight:700;">${escapeHtml(i.id)}</td>
        <td>${escapeHtml(i.status || "—")}</td>
        <td><span style="padding:2px 6px;border-radius:4px;background:${tagColor(i.tag)}22;color:${tagColor(i.tag)};font-weight:600;">${escapeHtml(i.tag || "—")}</span></td>
        <td>${escapeHtml(i.andamento || "")}</td>
        <td>${escapeHtml(i.localidade_fisica || "—")}</td>
        <td>${escapeHtml(i.cidade_predio || "—")}</td>
        <td>${escapeHtml(i.titulo || "—")}</td>
        <td>${escapeHtml(i.base || "—")}</td>
        <td>${escapeHtml(formatDateTimeBr(i.data_atualizacao || i.data_criacao))}</td>
      </tr>`
    )
    .join("");

  const html = `<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <title>Chamados Filtrados — Bancada STI (${rows.length})</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; background: #0e1117; color: #f1f5f9; padding: 24px; }
    h1 { margin: 0 0 6px; font-size: 1.4rem; }
    .meta { color: #94a3b8; font-size: 0.85rem; margin-bottom: 16px; }
    table { width: 100%; border-collapse: collapse; background: #161b26; border-radius: 8px; overflow: hidden; font-size: 0.82rem; }
    th, td { padding: 8px 10px; border-bottom: 1px solid #262e3d; text-align: left; vertical-align: top; }
    th { background: #1e2534; color: #cbd5e1; font-weight: 600; }
    tr:nth-child(even) td { background: rgba(255,255,255,0.02); }
  </style>
</head>
<body>
  <h1>📋 Lista de Chamados Filtrados (${rows.length} registros)</h1>
  <div class="meta">Exportado em ${escapeHtml(nowStr)} • Sistema Bancada STI</div>
  <table>
    <thead>
      <tr>
        <th>Chamado #</th><th>Status</th><th>TAG</th><th>Andamento</th>
        <th>Localidade Física</th><th>Cidade - Prédio</th><th>Título</th><th>Base</th><th>Atualizado</th>
      </tr>
    </thead>
    <tbody>${tableRows}</tbody>
  </table>
</body>
</html>`;

  const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-");
  downloadBlob(`chamados-filtrados-${stamp}.html`, new Blob([html], { type: "text/html;charset=utf-8" }));
}

function exportFilteredPng(rows) {
  const maxRows = Math.min(rows.length, 100);
  const cols = [
    { key: "id", label: "Chamado #", w: 100 },
    { key: "status", label: "Status", w: 100 },
    { key: "tag", label: "TAG", w: 165 },
    { key: "andamento", label: "Andamento", w: 130 },
    { key: "localidade_fisica", label: "Localidade Física", w: 185 },
    { key: "cidade_predio", label: "Cidade - Prédio", w: 185 },
    { key: "titulo", label: "Título", w: 320 },
  ];
  const padX = 16;
  const headerH = 62;
  const rowH = 30;
  const thH = 32;
  const totalW = cols.reduce((s, c) => s + c.w, 0) + padX * 2;
  const totalH = headerH + thH + maxRows * rowH + 24;

  const dpr = 2;
  const canvas = document.createElement("canvas");
  canvas.width = totalW * dpr;
  canvas.height = totalH * dpr;
  const ctx = canvas.getContext("2d");
  ctx.scale(dpr, dpr);

  ctx.fillStyle = "#0e1117";
  ctx.fillRect(0, 0, totalW, totalH);

  ctx.fillStyle = "#f8fafc";
  ctx.font = "bold 20px system-ui, sans-serif";
  ctx.fillText(`Lista de Chamados (${rows.length} registros)`, padX, 30);

  ctx.fillStyle = "#94a3b8";
  ctx.font = "12px system-ui, sans-serif";
  const note = rows.length > maxRows ? ` • Exibindo os primeiros ${maxRows}` : "";
  ctx.fillText(`Exportado em ${new Date().toLocaleString("pt-BR")}${note} • Bancada STI`, padX, 50);

  let y = headerH;
  ctx.fillStyle = "#1e2534";
  ctx.fillRect(padX, y, totalW - padX * 2, thH);
  ctx.fillStyle = "#e2e8f0";
  ctx.font = "bold 12px system-ui, sans-serif";
  let x = padX + 8;
  for (const col of cols) {
    ctx.fillText(col.label, x, y + 20);
    x += col.w;
  }

  y += thH;
  ctx.font = "11px system-ui, sans-serif";
  for (let r = 0; r < maxRows; r += 1) {
    const item = rows[r];
    ctx.fillStyle = r % 2 === 0 ? "#161b26" : "#121722";
    ctx.fillRect(padX, y, totalW - padX * 2, rowH);
    ctx.fillStyle = tagColor(item.tag);
    ctx.fillRect(padX, y, 4, rowH);

    ctx.fillStyle = "#e2e8f0";
    x = padX + 10;
    for (const col of cols) {
      const raw = String(item[col.key] || "—");
      const maxChars = Math.max(8, Math.floor((col.w - 14) / 6.3));
      const text = raw.length > maxChars ? `${raw.slice(0, maxChars - 1)}…` : raw;
      ctx.fillText(text, x, y + 19);
      x += col.w;
    }
    ctx.strokeStyle = "#262e3d";
    ctx.beginPath();
    ctx.moveTo(padX, y + rowH);
    ctx.lineTo(totalW - padX, y + rowH);
    ctx.stroke();
    y += rowH;
  }

  canvas.toBlob((blob) => {
    if (!blob) return;
    const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-");
    downloadBlob(`chamados-filtrados-${stamp}.png`, blob);
  }, "image/png");
}

function checkboxGroupHtml(name, values, selectedSet) {
  if (!values.length) return `<span class="muted" style="font-size:0.78rem;">Sem opções</span>`;
  return values
    .map(
      (v) => `
      <label style="display:flex;align-items:center;gap:6px;font-size:0.78rem;cursor:pointer;padding:2px 0;">
        <input type="checkbox" data-filter-group="${name}" value="${escapeHtml(v)}" ${selectedSet.has(v) ? "checked" : ""} />
        <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="${escapeHtml(v)}">${escapeHtml(v)}</span>
      </label>`
    )
    .join("");
}

export async function renderChamados(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando chamados...</div>`;

  let allItems = [];
  let fromCache = false;
  let savedAt = null;
  let lastRefreshLog = [];

  async function fetchTickets() {
    const res = await apiFetch("/api/v1/chamados?status=Todos&limit=5000");
    allItems = Array.isArray(res.data?.items) ? res.data.items : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchTickets();
  } catch (err) {
    container.innerHTML = `
      <section class="card">
        <h2 class="section-title" style="margin-top:0;">📋 Painel de Chamados</h2>
        <p class="auth-error">Não foi possível carregar os chamados: ${escapeHtml(err.message)}</p>
        <p class="muted" style="font-size:0.84rem;">Faça login ou clique em <strong>↻ Sincronizar Cache</strong> para consulta offline.</p>
      </section>
    `;
    return;
  }

  const statuses = [...new Set(allItems.map((i) => i.status).filter(Boolean))].sort();
  const tags = [...new Set(allItems.map((i) => i.tag).filter(Boolean))].sort();
  const bases = [...new Set(allItems.map((i) => i.base).filter(Boolean))].sort();
  const localidades = [...new Set(allItems.map((i) => i.localidade_fisica || i.cidade_predio).filter(Boolean))].sort();

  const state = {
    mode: "include", // "include" | "exclude"
    search: "",
    dateStart: "",
    dateEnd: "",
    selectedStatuses: new Set(),
    selectedTags: new Set(),
    selectedBases: new Set(),
    selectedLocalidades: new Set(),
    page: 1,
    pageSize: 50,
  };

  let filteredRows = allItems;

  const sidebarEl = ctx.setSidebarHtml
    ? ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;margin-bottom:4px;">🔍 Filtros de Chamados</div>

        <div style="display:flex;flex-direction:column;gap:4px;font-size:0.8rem;">
          <span class="field-label" style="margin:0;">Modo de Filtragem</span>
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;">
            <input type="radio" name="sb-ch-mode" value="include" checked />
            <span>🟢 Manter Selecionados</span>
          </label>
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;">
            <input type="radio" name="sb-ch-mode" value="exclude" />
            <span>🔴 Ocultar Selecionados</span>
          </label>
        </div>

        <div style="display:flex;gap:6px;">
          <button id="sb-ch-check-all" class="btn" type="button" style="flex:1;padding:6px;font-size:0.76rem;">☑️ Marcar Todos</button>
          <button id="sb-ch-clear-all" class="btn" type="button" style="flex:1;padding:6px;font-size:0.76rem;">🧹 Limpar Tudo</button>
        </div>

        <div>
          <label class="field-label" for="sb-ch-search">Busca rápida</label>
          <input id="sb-ch-search" class="input" type="search" placeholder="ID, título, usuário, TAG..." />
        </div>

        <div>
          <span class="field-label">Intervalo de Datas</span>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;">
            <input id="sb-ch-date-start" class="input" type="date" style="padding:6px;font-size:0.75rem;" />
            <input id="sb-ch-date-end" class="input" type="date" style="padding:6px;font-size:0.75rem;" />
          </div>
        </div>

        <details open style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary id="sb-sum-status" style="cursor:pointer;font-size:0.8rem;font-weight:600;">Status (${statuses.length})</summary>
          <div id="sb-list-status" style="max-height:140px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("status", statuses, state.selectedStatuses)}</div>
        </details>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary id="sb-sum-tag" style="cursor:pointer;font-size:0.8rem;font-weight:600;">TAG / Categoria IA (${tags.length})</summary>
          <div id="sb-list-tag" style="max-height:170px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("tag", tags, state.selectedTags)}</div>
        </details>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary id="sb-sum-base" style="cursor:pointer;font-size:0.8rem;font-weight:600;">Base (${bases.length})</summary>
          <div id="sb-list-base" style="max-height:100px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("base", bases, state.selectedBases)}</div>
        </details>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary id="sb-sum-localidade" style="cursor:pointer;font-size:0.8rem;font-weight:600;">Localidade (${localidades.length})</summary>
          <div id="sb-list-localidade" style="max-height:170px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("localidade", localidades, state.selectedLocalidades)}</div>
        </details>

        <button id="sb-ch-refresh" class="btn btn-primary" type="button">↻ Atualizar chamados</button>
      `)
    : null;

  container.innerHTML = `
    <div id="ch-refresh-accordion-mount"></div>

    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Total (Filtrados / Base)</div>
        <div class="kpi-value"><span id="kpi-filtered">0</span> <span class="muted" style="font-size:0.95rem;font-weight:400;">/ <span id="kpi-total">${allItems.length}</span></span></div>
        <div class="kpi-sub" id="kpi-source">${fromCache ? `Cache offline (${escapeHtml(formatRelativeTime(savedAt))})` : "Atualizado do servidor"}</div>
      </div>
      <div class="card">
        <div class="kpi-label">Abertos (Filtrados)</div>
        <div class="kpi-value" id="kpi-open" style="color:var(--warning-color);">0</div>
        <div class="kpi-sub">Filtro instantâneo client-side</div>
      </div>
      <div class="card">
        <div class="kpi-label">Fechados (Filtrados)</div>
        <div class="kpi-value" id="kpi-closed" style="color:var(--accent-ok);">0</div>
        <div class="kpi-sub">Botão Abrir → Modal completo</div>
      </div>
    </section>

    <section class="card">
      <div class="section-header" style="flex-wrap:wrap;gap:10px;">
        <div>
          <h2 class="section-title" id="ch-heading" style="margin:0;">📋 Lista de Chamados</h2>
          <div class="muted" style="font-size:0.78rem;margin-top:2px;">Clique em <strong>Abrir</strong> para ver detalhes, editar campos ou adicionar comentários.</div>
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
          <details id="ch-cols-menu" style="position:relative;">
            <summary class="btn" style="list-style:none;cursor:pointer;white-space:nowrap;">⚙️ Colunas</summary>
            <div id="ch-cols-list" class="card" style="position:absolute;right:0;top:calc(100% + 6px);z-index:30;min-width:210px;padding:10px 12px;box-shadow:0 12px 32px rgba(0,0,0,0.45);display:flex;flex-direction:column;gap:4px;"></div>
          </details>
          <button id="ch-export-html" class="btn" type="button" style="white-space:nowrap;">📄 Exportar Filtrados (HTML)</button>
          <button id="ch-export-png" class="btn" type="button" style="white-space:nowrap;background:#059669;border-color:#059669;color:#fff;">📸 Baixar Tabela em Alta Resolução (PNG)</button>
        </div>
      </div>

      <div class="table-wrap">
        <table class="data-table">
          <thead id="ch-thead"></thead>
          <tbody id="ch-tbody"></tbody>
        </table>
      </div>
      <div id="ch-pagination"></div>
    </section>
  `;

  const thead = container.querySelector("#ch-thead");
  const tbody = container.querySelector("#ch-tbody");
  const colsListEl = container.querySelector("#ch-cols-list");
  const headingEl = container.querySelector("#ch-heading");
  const kpiFiltered = container.querySelector("#kpi-filtered");
  const kpiTotal = container.querySelector("#kpi-total");
  const kpiSource = container.querySelector("#kpi-source");
  const kpiOpen = container.querySelector("#kpi-open");
  const kpiClosed = container.querySelector("#kpi-closed");
  const paginationEl = container.querySelector("#ch-pagination");
  const refreshAcc = createLiveLogAccordion(
    container.querySelector("#ch-refresh-accordion-mount"),
    { title: "🔄 Status da Atualização de Chamados" }
  );

  async function openTicketModal(item) {
    if (!ctx.openModal) return;

    let comentarios = [];
    try {
      const cRes = await apiFetch(`/api/v1/chamados/${encodeURIComponent(item.id)}/comentarios`);
      comentarios = Array.isArray(cRes.data?.comentarios) ? cRes.data.comentarios : [];
    } catch {
      comentarios = [];
    }

    const allStatuses = [...new Set([...allItems.map((x) => x.status).filter(Boolean), item.status].filter(Boolean))].sort();
    const allTags = [...new Set([...allItems.map((x) => x.tag).filter(Boolean), item.tag].filter(Boolean))].sort();
    const allLocalidades = [...new Set([...allItems.map((x) => x.localidade_fisica).filter(Boolean), item.localidade_fisica].filter(Boolean))].sort();
    const allCidades = [...new Set([...allItems.map((x) => x.cidade_predio).filter(Boolean), item.cidade_predio].filter(Boolean))].sort();
    const allUnidades = [...new Set([...allItems.map((x) => x.unidade).filter(Boolean), item.unidade].filter(Boolean))].sort();

    const optHtml = (list, current) =>
      `<option value="">— Selecione —</option>` +
      list.map((v) => `<option value="${escapeHtml(v)}" ${v === current ? "selected" : ""}>${escapeHtml(v)}</option>`).join("");

    const rawLink = String(item.link || "").trim();
    const safeHref = /^https?:\/\//i.test(rawLink) ? rawLink : "";

    const modalBody = ctx.openModal({
      title: `📋 Chamado #${item.id} — ${item.titulo || ""}`,
      html: `
        <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;justify-content:space-between;margin-bottom:4px;">
          <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;">
            ${statusBadge(item.status)}
            <span style="padding:2px 8px;border-radius:999px;font-size:0.74rem;font-weight:600;background:${tagColor(item.tag)}22;color:${tagColor(item.tag)};">${escapeHtml(item.tag || "Sem TAG")}</span>
            <span class="muted" style="font-size:0.78rem;">Base: <strong>${escapeHtml(item.base || "—")}</strong></span>
          </div>
          ${safeHref ? `<a class="btn" href="${escapeHtml(safeHref)}" target="_blank" rel="noopener noreferrer" style="padding:4px 10px;font-size:0.78rem;text-decoration:none;">🔗 Abrir no ${escapeHtml(item.base || "Sistema")} ↗</a>` : ""}
        </div>

        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(175px,1fr));gap:10px;font-size:0.82rem;">
          <div><span class="muted">Usuário:</span><br/><strong>${escapeHtml(item.usuario || "—")}</strong></div>
          <div><span class="muted">E-mail:</span><br/>${escapeHtml(item.email || "—")}</div>
          <div><span class="muted">Telefone / Ramal:</span><br/>${escapeHtml(item.telefone || item.ramal || "—")}</div>
          <div><span class="muted">Abertura:</span><br/>${escapeHtml(item.data_criacao ? formatDateTimeBr(item.data_criacao) : "—")}</div>
          <div><span class="muted">Última atualização:</span><br/>${escapeHtml(formatDateTimeBr(item.data_atualizacao || item.data_criacao))}</div>
          <div><span class="muted">Unidade atual:</span><br/>${escapeHtml(item.unidade || "—")}</div>
          <div><span class="muted">Cidade - Prédio:</span><br/>${escapeHtml(item.cidade_predio || "—")}</div>
          <div><span class="muted">Localidade Física:</span><br/>${escapeHtml(item.localidade_fisica || "—")}</div>
        </div>

        <div class="card" style="padding:12px;">
          <div class="kpi-label">Descrição</div>
          <div style="font-size:0.85rem;white-space:pre-wrap;max-height:220px;overflow-y:auto;">${escapeHtml(item.descricao || "Sem descrição.")}</div>
        </div>

        <form id="modal-edit-form" class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(185px,1fr));gap:10px;">
          <div style="grid-column:1 / -1;font-weight:700;font-size:0.86rem;">✏️ Editar Dados do Chamado</div>
          <div>
            <label class="field-label">Status</label>
            <select name="status" class="input">${optHtml(allStatuses, item.status || "")}</select>
          </div>
          <div>
            <label class="field-label">TAG (Categoria IA)</label>
            <select name="tag" class="input">${optHtml(allTags, item.tag || "")}</select>
          </div>
          <div>
            <label class="field-label">Localidade Física</label>
            <select name="localidade_fisica" class="input">${optHtml(allLocalidades, item.localidade_fisica || "")}</select>
          </div>
          <div>
            <label class="field-label">Cidade - Prédio</label>
            <select name="cidade_predio" class="input">${optHtml(allCidades, item.cidade_predio || "")}</select>
          </div>
          <div>
            <label class="field-label">Unidade</label>
            <input name="unidade" class="input" list="modal-unidades-list" value="${escapeHtml(item.unidade || "")}" placeholder="Digite ou selecione..." />
            <datalist id="modal-unidades-list">${allUnidades.map((u) => `<option value="${escapeHtml(u)}"></option>`).join("")}</datalist>
          </div>
          <div>
            <label class="field-label">Hostname</label>
            <input name="hostname" class="input mono" value="${escapeHtml(item.hostname || "")}" />
          </div>
          <div>
            <label class="field-label">IP Origem</label>
            <input name="ip_origem" class="input mono" value="${escapeHtml(item.ip_origem || "")}" />
          </div>
          <div style="grid-column:1 / -1;">
            <label class="field-label">Andamento</label>
            <textarea name="andamento" class="input" rows="2">${escapeHtml(item.andamento || "")}</textarea>
          </div>
          <div style="grid-column:1 / -1;display:flex;justify-content:flex-end;gap:8px;">
            <span id="modal-save-msg" class="muted" style="font-size:0.8rem;margin-right:auto;align-self:center;"></span>
            <button type="submit" class="btn btn-primary">💾 Salvar alterações</button>
          </div>
        </form>

        <div class="card" style="padding:12px;">
          <h3 class="section-title" style="margin-bottom:8px;">💬 Comentários &amp; Notas Técnicas (${comentarios.length})</h3>
          <div id="modal-comments-list" style="display:flex;flex-direction:column;gap:8px;margin-bottom:10px;max-height:260px;overflow-y:auto;">
            ${comentarios.length
              ? comentarios
                  .map(
                    (c) => `
                    <div style="padding:8px 10px;border-radius:7px;background:var(--bg-dark);border:1px solid var(--card-border);font-size:0.82rem;">
                      <div class="muted" style="font-size:0.74rem;"><strong>${escapeHtml(c.autor || "Analista")}</strong> • ${escapeHtml(c.data || "")}</div>
                      <div style="margin-top:3px;white-space:pre-wrap;">${escapeHtml(c.texto || "")}</div>
                    </div>`
                  )
                  .join("")
              : `<div class="muted" style="font-size:0.82rem;">Nenhum comentário registrado ainda.</div>`}
          </div>
          <form id="modal-comment-form" style="display:flex;flex-direction:column;gap:8px;">
            <div style="display:grid;grid-template-columns:180px 1fr;gap:8px;">
              <input name="autor" class="input" placeholder="Seu nome (opcional)" value="Bancada STI" />
              <textarea name="texto" class="input" rows="2" placeholder="Adicionar nota técnica ou comentário..." required></textarea>
            </div>
            <div style="display:flex;justify-content:flex-end;">
              <button type="submit" class="btn btn-primary">➕ Adicionar nota</button>
            </div>
          </form>
        </div>
      `,
    });

    const editForm = modalBody.querySelector("#modal-edit-form");
    const saveMsg = modalBody.querySelector("#modal-save-msg");
    editForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(editForm);
      saveMsg.textContent = "Salvando...";
      const payloadUpdate = {
        status: String(fd.get("status") || "").trim(),
        tag: String(fd.get("tag") || "").trim(),
        localidade_fisica: String(fd.get("localidade_fisica") || "").trim(),
        cidade_predio: String(fd.get("cidade_predio") || "").trim(),
        unidade: String(fd.get("unidade") || "").trim(),
        hostname: String(fd.get("hostname") || "").trim(),
        ip_origem: String(fd.get("ip_origem") || "").trim(),
        andamento: String(fd.get("andamento") || "").trim(),
      };
      try {
        await apiFetch(`/api/v1/chamados/${encodeURIComponent(item.id)}`, {
          method: "PATCH",
          requireOnline: true,
          offlineCache: false,
          body: payloadUpdate,
        });
        Object.assign(item, payloadUpdate);
        saveMsg.textContent = "✅ Salvo com sucesso!";
        renderRows();
      } catch (err) {
        saveMsg.textContent = `Erro: ${err.message}`;
      }
    });

    const commentForm = modalBody.querySelector("#modal-comment-form");
    commentForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(commentForm);
      const autor = String(fd.get("autor") || "Bancada STI").trim() || "Bancada STI";
      const texto = String(fd.get("texto") || "").trim();
      if (!texto) return;
      try {
        await apiFetch(`/api/v1/chamados/${encodeURIComponent(item.id)}/comentarios`, {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
          body: { autor, texto },
        });
        await openTicketModal(item);
      } catch (err) {
        saveMsg.textContent = `Erro ao comentar: ${err.message}`;
      }
    });
  }

  function applyFilters() {
    const q = state.search.trim().toLowerCase();
    const exclude = state.mode === "exclude";

    filteredRows = allItems.filter((item) => {
      const loc = item.localidade_fisica || item.cidade_predio || "";
      const rowDate = toIsoDate(item.data_criacao || item.data_atualizacao);

      if (state.dateStart && rowDate && rowDate < state.dateStart) return false;
      if (state.dateEnd && rowDate && rowDate > state.dateEnd) return false;

      if (state.selectedStatuses.size) {
        const hit = state.selectedStatuses.has(item.status);
        if (exclude ? hit : !hit) return false;
      }
      if (state.selectedTags.size) {
        const hit = state.selectedTags.has(item.tag);
        if (exclude ? hit : !hit) return false;
      }
      if (state.selectedBases.size) {
        const hit = state.selectedBases.has(item.base);
        if (exclude ? hit : !hit) return false;
      }
      if (state.selectedLocalidades.size) {
        const hit = state.selectedLocalidades.has(loc);
        if (exclude ? hit : !hit) return false;
      }

      if (!q) return true;
      return [
        item.id, item.titulo, item.usuario, item.tag,
        item.localidade_fisica, item.cidade_predio, item.hostname, item.unidade, item.andamento,
      ].join(" ").toLowerCase().includes(q);
    });
  }

  const COLS_STORAGE_KEY = "bancada_chamados_visible_cols_v1";
  const COLUMNS = [
    {
      key: "acao",
      label: "Ação",
      defaultVisible: true,
      sortable: false,
      locked: true,
      render: (i) => `<td><button class="btn" data-open-id="${escapeHtml(i.id)}" type="button" style="white-space:nowrap;padding:4px 10px;font-size:0.76rem;">👁️ Abrir</button></td>`,
    },
    {
      key: "id",
      label: "Chamado #",
      defaultVisible: true,
      sortable: true,
      type: "number",
      render: (i) => {
        const rawLink = String(i.link || "").trim();
        const safeHref = /^https?:\/\//i.test(rawLink) ? rawLink : "";
        const cell = safeHref
          ? `<a href="${escapeHtml(safeHref)}" target="_blank" rel="noopener noreferrer" title="Abrir chamado #${escapeHtml(i.id)} em nova aba" style="color:#60a5fa;text-decoration:none;font-weight:700;">${escapeHtml(i.id)} ↗</a>`
          : `<strong>${escapeHtml(i.id)}</strong>`;
        return `<td class="mono">${cell}</td>`;
      },
    },
    { key: "status", label: "Status", defaultVisible: true, sortable: true, render: (i) => `<td>${statusBadge(i.status)}</td>` },
    {
      key: "tag",
      label: "TAG",
      defaultVisible: true,
      sortable: true,
      render: (i) => {
        const tc = tagColor(i.tag);
        return `<td><span style="display:inline-block;padding:2px 8px;border-radius:999px;font-size:0.72rem;font-weight:600;white-space:nowrap;color:${tc};background:${tc}22;">${escapeHtml(i.tag || "—")}</span></td>`;
      },
    },
    { key: "andamento", label: "Andamento", defaultVisible: true, sortable: true, render: (i) => `<td style="max-width:160px;font-size:0.78rem;">${escapeHtml(i.andamento || "")}</td>` },
    { key: "localidade_fisica", label: "Localidade Física", defaultVisible: true, sortable: true, render: (i) => `<td style="font-size:0.8rem;">${escapeHtml(i.localidade_fisica || "—")}</td>` },
    { key: "cidade_predio", label: "Cidade - Prédio", defaultVisible: true, sortable: true, render: (i) => `<td style="font-size:0.8rem;">${escapeHtml(i.cidade_predio || "—")}</td>` },
    { key: "titulo", label: "Título", defaultVisible: true, sortable: true, render: (i) => `<td style="min-width:220px;">${escapeHtml(i.titulo || "—")}</td>` },
    { key: "base", label: "Base", defaultVisible: true, sortable: true, render: (i) => `<td style="white-space:nowrap;">${escapeHtml(i.base || "—")}</td>` },
    { key: "usuario", label: "Usuário", defaultVisible: false, sortable: true, render: (i) => `<td style="font-size:0.8rem;white-space:nowrap;">${escapeHtml(i.usuario || "—")}</td>` },
    { key: "hostname", label: "Hostname", defaultVisible: false, sortable: true, render: (i) => `<td class="mono" style="font-size:0.78rem;white-space:nowrap;">${escapeHtml(i.hostname || "—")}</td>` },
    { key: "ip_origem", label: "IP Origem", defaultVisible: false, sortable: true, render: (i) => `<td class="mono" style="font-size:0.78rem;white-space:nowrap;">${escapeHtml(i.ip_origem || "—")}</td>` },
    { key: "unidade", label: "Unidade", defaultVisible: false, sortable: true, render: (i) => `<td style="font-size:0.8rem;">${escapeHtml(i.unidade || "—")}</td>` },
    { key: "data_criacao", label: "Abertura", defaultVisible: false, sortable: true, type: "date", render: (i) => `<td class="muted" style="white-space:nowrap;">${escapeHtml(i.data_criacao ? formatDateTimeBr(i.data_criacao) : "—")}</td>` },
    { key: "data_atualizacao", label: "Atualizado", defaultVisible: true, sortable: true, type: "date", render: (i) => `<td class="muted" style="white-space:nowrap;">${escapeHtml(formatDateTimeBr(i.data_atualizacao || i.data_criacao))}</td>` },
  ];

  let visibleCols;
  try {
    const savedCols = JSON.parse(localStorage.getItem(COLS_STORAGE_KEY) || "null");
    if (Array.isArray(savedCols) && savedCols.length) {
      visibleCols = new Set(savedCols);
    }
  } catch {
    // ignore storage errors
  }
  if (!visibleCols) {
    visibleCols = new Set(COLUMNS.filter((c) => c.defaultVisible).map((c) => c.key));
  }
  visibleCols.add("acao");

  let sortCol = null;
  let sortDir = "asc"; // "asc" | "desc"

  function renderColumnsMenu() {
    colsListEl.innerHTML = COLUMNS.map(
      (col) => `
        <label style="display:flex;align-items:center;gap:8px;font-size:0.8rem;cursor:${col.locked ? "not-allowed" : "pointer"};opacity:${col.locked ? "0.65" : "1"};padding:2px 0;">
          <input type="checkbox" data-col-key="${col.key}" ${visibleCols.has(col.key) ? "checked" : ""} ${col.locked ? "disabled" : ""} />
          <span>${escapeHtml(col.label)}</span>
        </label>`
    ).join("");
    colsListEl.querySelectorAll("input[data-col-key]").forEach((cb) => {
      cb.addEventListener("change", (e) => {
        const key = e.target.dataset.colKey;
        if (e.target.checked) visibleCols.add(key);
        else visibleCols.delete(key);
        try {
          localStorage.setItem(COLS_STORAGE_KEY, JSON.stringify([...visibleCols]));
        } catch {
          // ignore
        }
        renderRows();
      });
    });
  }
  renderColumnsMenu();

  function sortRows(rows) {
    if (!sortCol) return rows;
    const colDef = COLUMNS.find((c) => c.key === sortCol);
    if (!colDef || !colDef.sortable) return rows;
    const dir = sortDir === "desc" ? -1 : 1;
    return [...rows].sort((a, b) => {
      const va = a[sortCol];
      const vb = b[sortCol];
      if (colDef.type === "number") {
        const na = Number(String(va || "").replace(/\D/g, "")) || 0;
        const nb = Number(String(vb || "").replace(/\D/g, "")) || 0;
        return (na - nb) * dir;
      }
      if (colDef.type === "date") {
        const ta = va ? new Date(va).getTime() : 0;
        const tb = vb ? new Date(vb).getTime() : 0;
        return ((Number.isNaN(ta) ? 0 : ta) - (Number.isNaN(tb) ? 0 : tb)) * dir;
      }
      return String(va || "").localeCompare(String(vb || ""), "pt-BR", { sensitivity: "base" }) * dir;
    });
  }

  function renderRows() {
    applyFilters();

    const activeCols = COLUMNS.filter((c) => visibleCols.has(c.key));
    const sortedRows = sortRows(filteredRows);

    thead.innerHTML = `<tr>${activeCols
      .map((c) => {
        if (!c.sortable) return `<th>${escapeHtml(c.label)}</th>`;
        const arrow = sortCol === c.key ? (sortDir === "asc" ? " ▲" : " ▼") : " ⇅";
        const color = sortCol === c.key ? "color:#f8fafc;" : "opacity:0.85;";
        return `<th data-sort-key="${c.key}" style="cursor:pointer;user-select:none;white-space:nowrap;${color}" title="Ordenar por ${escapeHtml(c.label)}">${escapeHtml(c.label)}<span style="font-size:0.72rem;opacity:${sortCol === c.key ? "1" : "0.45"};">${arrow}</span></th>`;
      })
      .join("")}</tr>`;

    thead.querySelectorAll("th[data-sort-key]").forEach((th) => {
      th.addEventListener("click", () => {
        const key = th.dataset.sortKey;
        if (sortCol === key) {
          sortDir = sortDir === "asc" ? "desc" : "asc";
        } else {
          sortCol = key;
          sortDir = "asc";
        }
        state.page = 1;
        renderRows();
      });
    });

    const totalFiltered = sortedRows.length;
    const openCount = sortedRows.filter((i) => isOpenStatus(i.status)).length;
    const closedCount = totalFiltered - openCount;

    kpiFiltered.textContent = String(totalFiltered);
    kpiTotal.textContent = String(allItems.length);
    kpiOpen.textContent = String(openCount);
    kpiClosed.textContent = String(closedCount);
    headingEl.textContent = `📋 Lista de Chamados (${totalFiltered} registros)`;

    const totalPages = Math.max(1, Math.ceil(totalFiltered / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;
    if (state.page < 1) state.page = 1;

    const startIdx = (state.page - 1) * state.pageSize;
    const endIdx = Math.min(totalFiltered, startIdx + state.pageSize);
    const pageRows = sortedRows.slice(startIdx, endIdx);

    renderPagination(paginationEl, {
      totalItems: totalFiltered,
      page: state.page,
      pageSize: state.pageSize,
      onPageChange: (nextPage) => {
        state.page = nextPage;
        renderRows();
        container.querySelector(".table-wrap")?.scrollIntoView({ behavior: "smooth", block: "start" });
      },
      onPageSizeChange: (nextSize) => {
        state.pageSize = nextSize;
        state.page = 1;
        renderRows();
      },
    });

    if (!pageRows.length) {
      tbody.innerHTML = `<tr><td colspan="${activeCols.length}" class="muted">Nenhum chamado encontrado para os filtros aplicados.</td></tr>`;
      return;
    }

    tbody.innerHTML = pageRows
      .map((i) => {
        const tc = tagColor(i.tag);
        return `<tr style="border-left:3px solid ${tc};">${activeCols.map((c) => c.render(i)).join("")}</tr>`;
      })
      .join("");

    tbody.querySelectorAll("button[data-open-id]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const found = allItems.find((x) => String(x.id) === String(btn.dataset.openId));
        if (found) openTicketModal(found);
      });
    });
  }

  // Botões de exportação
  container.querySelector("#ch-export-html").addEventListener("click", async () => {
    const btn = container.querySelector("#ch-export-html");
    const ids = filteredRows.map((r) => String(r.id));
    if (!ids.length) return;
    btn.disabled = true;
    const origText = btn.textContent;
    btn.textContent = "⏳ Gerando HTML...";
    try {
      const resp = await fetch("/api/v1/chamados/export/html", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        credentials: "same-origin",
        body: JSON.stringify({ chamado_ids: ids }),
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const htmlText = await resp.text();
      const cd = resp.headers.get("content-disposition") || "";
      const match = cd.match(/filename="?([^"]+)"?/i);
      const filename = match ? match[1] : `chamados_relatorio_${Date.now()}.html`;
      downloadBlob(filename, new Blob([htmlText], { type: "text/html;charset=utf-8" }));
    } catch {
      // Fallback offline: usa gerador client-side quando o servidor estiver inacessível
      exportFilteredHtml(filteredRows);
    } finally {
      btn.disabled = false;
      btn.textContent = origText;
    }
  });
  container.querySelector("#ch-export-png").addEventListener("click", () => exportFilteredPng(filteredRows));

  // Bind da sidebar
  if (sidebarEl) {
    const getGroupSet = (group) => {
      if (group === "status") return state.selectedStatuses;
      if (group === "tag") return state.selectedTags;
      if (group === "base") return state.selectedBases;
      return state.selectedLocalidades;
    };

    sidebarEl.querySelectorAll('input[name="sb-ch-mode"]').forEach((radio) => {
      radio.addEventListener("change", (e) => {
        state.mode = e.target.value;
        state.page = 1;
        renderRows();
      });
    });

    sidebarEl.querySelector("#sb-ch-search").addEventListener("input", (e) => {
      state.search = e.target.value;
      state.page = 1;
      renderRows();
    });

    sidebarEl.querySelector("#sb-ch-date-start").addEventListener("change", (e) => {
      state.dateStart = e.target.value;
      state.page = 1;
      renderRows();
    });

    sidebarEl.querySelector("#sb-ch-date-end").addEventListener("change", (e) => {
      state.dateEnd = e.target.value;
      state.page = 1;
      renderRows();
    });

    function filterItems(excludeGroup = null) {
      const q = state.search.trim().toLowerCase();
      const exclude = state.mode === "exclude";

      return allItems.filter((item) => {
        const loc = item.localidade_fisica || item.cidade_predio || "";
        const rowDate = toIsoDate(item.data_criacao || item.data_atualizacao);

        if (state.dateStart && rowDate && rowDate < state.dateStart) return false;
        if (state.dateEnd && rowDate && rowDate > state.dateEnd) return false;

        if (excludeGroup !== "status" && state.selectedStatuses.size) {
          const hit = state.selectedStatuses.has(item.status);
          if (exclude ? hit : !hit) return false;
        }
        if (excludeGroup !== "tag" && state.selectedTags.size) {
          const hit = state.selectedTags.has(item.tag);
          if (exclude ? hit : !hit) return false;
        }
        if (excludeGroup !== "base" && state.selectedBases.size) {
          const hit = state.selectedBases.has(item.base);
          if (exclude ? hit : !hit) return false;
        }
        if (excludeGroup !== "localidade" && state.selectedLocalidades.size) {
          const hit = state.selectedLocalidades.has(loc);
          if (exclude ? hit : !hit) return false;
        }

        if (!q) return true;
        return [
          item.id, item.titulo, item.usuario, item.tag,
          item.localidade_fisica, item.cidade_predio, item.hostname, item.unidade, item.andamento,
        ].join(" ").toLowerCase().includes(q);
      });
    }

    function updateFacetGroup(group, label, selectedSet, getter) {
      const listEl = sidebarEl.querySelector(`#sb-list-${group}`);
      const sumEl = sidebarEl.querySelector(`#sb-sum-${group}`);
      if (!listEl || !sumEl) return;
      const subset = filterItems(group);
      const values = [...new Set([
        ...subset.map(getter).filter(Boolean),
        ...selectedSet,
      ])].sort((a, b) => String(a).localeCompare(String(b), "pt-BR", { sensitivity: "base" }));
      sumEl.textContent = `${label} (${values.length})`;
      listEl.innerHTML = checkboxGroupHtml(group, values, selectedSet);
      listEl.querySelectorAll("input[data-filter-group]").forEach((cb) => {
        cb.addEventListener("change", (e) => {
          if (e.target.checked) selectedSet.add(e.target.value);
          else selectedSet.delete(e.target.value);
          state.page = 1;
          refreshFacetOptions();
          renderRows();
        });
      });
    }

    function refreshFacetOptions() {
      updateFacetGroup("status", "Status", state.selectedStatuses, (i) => i.status);
      updateFacetGroup("tag", "TAG / Categoria IA", state.selectedTags, (i) => i.tag);
      updateFacetGroup("base", "Base", state.selectedBases, (i) => i.base);
      updateFacetGroup("localidade", "Localidade", state.selectedLocalidades, (i) => i.localidade_fisica || i.cidade_predio);
    }

    sidebarEl.querySelectorAll('input[name="sb-ch-mode"]').forEach((radio) => {
      radio.addEventListener("change", (e) => {
        state.mode = e.target.value;
        state.page = 1;
        refreshFacetOptions();
        renderRows();
      });
    });

    sidebarEl.querySelector("#sb-ch-search").addEventListener("input", (e) => {
      state.search = e.target.value;
      state.page = 1;
      refreshFacetOptions();
      renderRows();
    });

    sidebarEl.querySelector("#sb-ch-date-start").addEventListener("change", (e) => {
      state.dateStart = e.target.value;
      state.page = 1;
      refreshFacetOptions();
      renderRows();
    });

    sidebarEl.querySelector("#sb-ch-date-end").addEventListener("change", (e) => {
      state.dateEnd = e.target.value;
      state.page = 1;
      refreshFacetOptions();
      renderRows();
    });

    refreshFacetOptions();

    sidebarEl.querySelector("#sb-ch-check-all").addEventListener("click", () => {
      sidebarEl.querySelectorAll("input[data-filter-group]").forEach((cb) => {
        cb.checked = true;
        getGroupSet(cb.dataset.filterGroup).add(cb.value);
      });
      state.page = 1;
      renderRows();
    });

    sidebarEl.querySelector("#sb-ch-clear-all").addEventListener("click", () => {
      state.search = "";
      state.dateStart = "";
      state.dateEnd = "";
      state.selectedStatuses.clear();
      state.selectedTags.clear();
      state.selectedBases.clear();
      state.selectedLocalidades.clear();
      sidebarEl.querySelector("#sb-ch-search").value = "";
      sidebarEl.querySelector("#sb-ch-date-start").value = "";
      sidebarEl.querySelector("#sb-ch-date-end").value = "";
      sidebarEl.querySelectorAll("input[data-filter-group]").forEach((cb) => {
        cb.checked = false;
      });
      state.page = 1;
      renderRows();
    });

    sidebarEl.querySelector("#sb-ch-refresh").addEventListener("click", () => {
      const btn = sidebarEl.querySelector("#sb-ch-refresh");
      btn.disabled = true;
      const t0 = performance.now();
      refreshAcc.runStream("/api/v1/chamados/orquestrador/stream", {
        startMessage: "Conectando ao stream de execução do orquestrador.py...",
        autoHideMs: 1500,
        onDone: async (rc) => {
          try {
            refreshAcc.append("Recarregando lista de chamados do banco...");
            await fetchTickets();
            const elapsed = ((performance.now() - t0) / 1000).toFixed(2);
            refreshAcc.append(`Concluído (exit=${rc}) em ${elapsed}s — ${allItems.length} registros carregados.`);
            kpiSource.textContent = fromCache
              ? `Cache offline (${formatRelativeTime(savedAt)})`
              : "Atualizado do servidor";
            refreshFacetOptions();
            renderRows();
          } catch (err) {
            refreshAcc.append(`ERRO ao recarregar chamados: ${err.message}`);
          } finally {
            btn.disabled = false;
          }
        },
      });
    });
  }

  renderRows();
}
