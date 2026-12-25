/**
 * View dedicada: Inventário SCCM — Sistema Bancada STI PWA.
 * Exibe exclusivamente estações SCCM em cache com filtros na sidebar, KPIs e paginação.
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

export async function renderSccm(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Inventário SCCM...</div>`;

  let items = [];
  let fromCache = false;
  let savedAt = null;
  try {
    const res = await apiFetch("/api/v1/sccm?limit=1000");
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar SCCM: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const osList = [...new Set(items.map((d) => d.operating_system).filter(Boolean))].sort();
  const modelosCount = new Set(items.map((d) => d.model).filter(Boolean)).size;
  let search = "";
  let osFilter = "Todos";

  const sidebarEl = ctx.setSidebarHtml
    ? ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;">💻 Filtros SCCM</div>
        <div>
          <label class="field-label" for="sb-sccm-search">Busca rápida</label>
          <input id="sb-sccm-search" class="input" type="search" placeholder="Hostname, usuário, IP, modelo..." />
        </div>
        <div>
          <label class="field-label" for="sb-sccm-os">Sistema Operacional</label>
          <select id="sb-sccm-os" class="input">
            <option value="Todos">Todos (${osList.length})</option>
            ${osList.map((os) => `<option value="${escapeHtml(os)}">${escapeHtml(os)}</option>`).join("")}
          </select>
        </div>
        <button id="sb-sccm-clear" class="btn" type="button">🧹 Limpar filtros</button>
      `)
    : null;

  container.innerHTML = `
    ${buildKpiGridHtml([
      {
        label: "Estações SCCM (Filtradas / Total)",
        valueHtml: `<span id="sccm-kpi-filt">${items.length}</span> <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${items.length}</span>`,
        sub: fromCache ? `Cache offline (${formatRelativeTime(savedAt)})` : "Snapshot do servidor",
      },
      { label: "Sistemas Operacionais", value: osList.length, sub: "Versões distintas no inventário" },
      { label: "Modelos de Hardware", value: modelosCount, sub: "Modelos catalogados" },
    ])}

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">💻 Inventário de Estações SCCM</h2>
        <span id="sccm-count" class="nav-badge">${items.length} registros</span>
      </div>
      <div id="sccm-table-mount"></div>
    </section>
  `;

  const tableMount = container.querySelector("#sccm-table-mount");
  const countEl = container.querySelector("#sccm-count");
  const kpiFiltEl = container.querySelector("#sccm-kpi-filt");

  function draw() {
    const q = search.trim().toLowerCase();
    const filtered = items.filter((d) => {
      if (osFilter !== "Todos" && d.operating_system !== osFilter) return false;
      if (!q) return true;
      return [d.name, d.last_logon_user, d.ip_addresses, d.model, d.operating_system]
        .join(" ")
        .toLowerCase()
        .includes(q);
    });
    countEl.textContent = `${filtered.length} registros`;
    if (kpiFiltEl) kpiFiltEl.textContent = String(filtered.length);

    mountPaginatedTable(tableMount, {
      rows: filtered,
      emptyMessage: "Nenhuma estação SCCM encontrada.",
      pageSize: 50,
      columns: [
        { label: "Hostname", render: (d) => `<td class="mono"><strong>${escapeHtml(d.name || "—")}</strong></td>` },
        { label: "Último Usuário", render: (d) => `<td>${escapeHtml(d.last_logon_user || "—")}</td>` },
        { label: "IP", render: (d) => `<td class="mono">${escapeHtml(d.ip_addresses || "—")}</td>` },
        { label: "Modelo", render: (d) => `<td>${escapeHtml(d.model || "—")}</td>` },
        { label: "SO", render: (d) => `<td>${escapeHtml(d.operating_system || "—")}</td>` },
      ],
    });
  }

  if (sidebarEl) {
    sidebarEl.querySelector("#sb-sccm-search").addEventListener("input", (e) => {
      search = e.target.value;
      draw();
    });
    sidebarEl.querySelector("#sb-sccm-os").addEventListener("change", (e) => {
      osFilter = e.target.value;
      draw();
    });
    sidebarEl.querySelector("#sb-sccm-clear").addEventListener("click", () => {
      search = "";
      osFilter = "Todos";
      sidebarEl.querySelector("#sb-sccm-search").value = "";
      sidebarEl.querySelector("#sb-sccm-os").value = "Todos";
      draw();
    });
  }

  draw();
}
