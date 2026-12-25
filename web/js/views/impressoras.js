/**
 * View dedicada: Impressoras (PaperCut) — Sistema Bancada STI PWA.
 * Exibe exclusivamente impressoras com filtros na sidebar, KPIs e paginação.
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

export async function renderImpressoras(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Impressoras (PaperCut)...</div>`;

  let items = [];
  let fromCache = false;
  let savedAt = null;
  try {
    const res = await apiFetch("/api/v1/impressoras");
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar Impressoras: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const statuses = [...new Set(items.map((p) => p.status).filter(Boolean))].sort();
  const totalPages = items.reduce((acc, p) => acc + (Number(p.total_paginas) || 0), 0);
  let search = "";
  let statusFilter = "Todos";

  const sidebarEl = ctx.setSidebarHtml
    ? ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;">🖨️ Filtros Impressoras</div>
        <div>
          <label class="field-label" for="sb-imp-search">Busca rápida</label>
          <input id="sb-imp-search" class="input" type="search" placeholder="Nome, modelo, local, IP..." />
        </div>
        <div>
          <label class="field-label" for="sb-imp-status">Status</label>
          <select id="sb-imp-status" class="input">
            <option value="Todos">Todos (${statuses.length})</option>
            ${statuses.map((s) => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`).join("")}
          </select>
        </div>
        <button id="sb-imp-clear" class="btn" type="button">🧹 Limpar filtros</button>
      `)
    : null;

  container.innerHTML = `
    ${buildKpiGridHtml([
      {
        label: "Impressoras (Filtradas / Total)",
        valueHtml: `<span id="imp-kpi-filt">${items.length}</span> <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${items.length}</span>`,
        sub: fromCache ? `Cache offline (${formatRelativeTime(savedAt)})` : "Atualizado do servidor",
      },
      { label: "Status Distintos", value: statuses.length, sub: "PaperCut / SNMP" },
      { label: "Total de Páginas", value: totalPages.toLocaleString("pt-BR"), sub: "Contador acumulado" },
    ])}

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">🖨️ Impressoras (PaperCut)</h2>
        <span id="imp-count" class="nav-badge">${items.length} registros</span>
      </div>
      <div id="imp-table-mount"></div>
    </section>
  `;

  const tableMount = container.querySelector("#imp-table-mount");
  const countEl = container.querySelector("#imp-count");
  const kpiFiltEl = container.querySelector("#imp-kpi-filt");

  function draw() {
    const q = search.trim().toLowerCase();
    const filtered = items.filter((p) => {
      if (statusFilter !== "Todos" && p.status !== statusFilter) return false;
      if (!q) return true;
      return [p.nome, p.modelo, p.localizacao, p.ip_host, p.status].join(" ").toLowerCase().includes(q);
    });
    countEl.textContent = `${filtered.length} registros`;
    if (kpiFiltEl) kpiFiltEl.textContent = String(filtered.length);

    mountPaginatedTable(tableMount, {
      rows: filtered,
      emptyMessage: "Nenhuma impressora encontrada.",
      pageSize: 50,
      columns: [
        { label: "Nome", render: (p) => `<td class="mono"><strong>${escapeHtml(p.nome || "—")}</strong></td>` },
        { label: "Modelo", render: (p) => `<td>${escapeHtml(p.modelo || "—")}</td>` },
        { label: "Localização", render: (p) => `<td>${escapeHtml(p.localizacao || "—")}</td>` },
        { label: "IP", render: (p) => `<td class="mono">${escapeHtml(p.ip_host || "—")}</td>` },
        { label: "Status", render: (p) => `<td><span class="nav-badge">${escapeHtml(p.status || "—")}</span></td>` },
        { label: "Páginas", render: (p) => `<td class="mono">${escapeHtml(p.total_paginas ?? "—")}</td>` },
      ],
    });
  }

  if (sidebarEl) {
    sidebarEl.querySelector("#sb-imp-search").addEventListener("input", (e) => {
      search = e.target.value;
      draw();
    });
    sidebarEl.querySelector("#sb-imp-status").addEventListener("change", (e) => {
      statusFilter = e.target.value;
      draw();
    });
    sidebarEl.querySelector("#sb-imp-clear").addEventListener("click", () => {
      search = "";
      statusFilter = "Todos";
      sidebarEl.querySelector("#sb-imp-search").value = "";
      sidebarEl.querySelector("#sb-imp-status").value = "Todos";
      draw();
    });
  }

  draw();
}
