/**
 * View dedicada: Controle de Garantia — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/garantia.py:
 * - 5 subabas:
 *   1) 📜 Contratos de Garantia
 *   2) 🛠️ Chamados de Garantia
 *   3) 🕒 Agendamentos de Atendimento
 *   4) 📅 Calendário de Garantias (FullCalendar v6)
 *   5) 📊 Gráficos & Estatísticas
 * - Sidebar contextual por subaba com 🔄 Sincronizar Planilha (SSE),
 *   ⚙️ Configurar / Enviar Planilha e filtros específicos de cada subaba
 * - Paginação completa + exportação CSV
 */

import { apiFetch } from "../api.js";
import { mountCalendar } from "../components/calendar.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

function formatDateBr(iso) {
  const m = String(iso || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso || "—");
}

function downloadCsv(filename, headers, rows) {
  const esc = (v) => `"${String(v ?? "").replace(/"/g, '""')}"`;
  const lines = [headers.map(esc).join(";"), ...rows.map((r) => r.map(esc).join(";"))];
  const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function buildBarChartHtml(title, entries, barColor = "#3b82f6") {
  if (!entries.length) return "";
  const maxVal = Math.max(1, ...entries.map(([, v]) => v));
  return `
    <div class="card" style="background:var(--bg-dark);padding:14px;">
      <div style="font-weight:700;font-size:0.86rem;margin-bottom:10px;">${escapeHtml(title)}</div>
      <div style="display:flex;flex-direction:column;gap:7px;">
        ${entries
          .slice(0, 12)
          .map(([label, val]) => {
            const pct = Math.max(2, Math.round((val / maxVal) * 100));
            return `
              <div style="display:grid;grid-template-columns:150px 1fr 42px;gap:8px;align-items:center;font-size:0.78rem;">
                <span style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="${escapeHtml(label)}">${escapeHtml(label)}</span>
                <div style="height:14px;border-radius:5px;background:rgba(255,255,255,0.06);overflow:hidden;">
                  <div style="height:100%;width:${pct}%;background:${barColor};border-radius:5px;"></div>
                </div>
                <strong class="mono" style="text-align:right;">${val}</strong>
              </div>`;
          })
          .join("")}
      </div>
    </div>
  `;
}

export async function renderGarantia(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Controle de Garantia...</div>`;

  let contratos = [];
  let chamados = [];
  let agendamentos = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/garantia?limit=5000");
    contratos = Array.isArray(res.data?.contratos) ? res.data.contratos : [];
    chamados = Array.isArray(res.data?.chamados) ? res.data.chamados : [];
    agendamentos = Array.isArray(res.data?.agendamentos) ? res.data.agendamentos : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar garantia: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const state = {
    activeTab: "contratos", // "contratos" | "chamados" | "agendamentos" | "calendario" | "graficos"
    // Contratos
    cForn: "Todos",
    cStatus: "Todos",
    cSearch: "",
    // Chamados
    chStatus: "Todos",
    chItem: "Todos",
    chSearch: "",
    // Agendamentos
    agTec: "Todos",
    agData: "Todas",
    agSearch: "",
    // Calendário
    calTipo: "Todos",
    calForn: "Todos",
  };

  container.innerHTML = `
    <div id="ga-sync-log-mount"></div>
    <div id="ga-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-gatab="contratos" id="ga-tab-contratos">📜 Contratos</button>
        <button class="btn" data-gatab="chamados" id="ga-tab-chamados">🛠️ Chamados</button>
        <button class="btn" data-gatab="agendamentos" id="ga-tab-agend">🕒 Agendamentos</button>
        <button class="btn" data-gatab="calendario" id="ga-tab-cal">📅 Calendário</button>
        <button class="btn" data-gatab="graficos" id="ga-tab-graf">📊 Gráficos</button>
      </div>
    </section>

    <section class="card" id="ga-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#ga-sync-log-mount"), {
    title: "🔄 Sincronização da Planilha de Garantia",
  });
  const kpiMount = container.querySelector("#ga-kpi-mount");
  const bodyEl = container.querySelector("#ga-body");
  const tabBtns = container.querySelectorAll("button[data-gatab]");

  function runSyncStream() {
    syncAcc.runStream("/api/v1/garantia/sync/stream", {
      startMessage: "Sincronizando planilha de Controle de Garantia...",
      autoHideMs: 1500,
      onDone: async () => {
        await fetchData();
        renderSidebar();
        renderAll();
      },
    });
  }

  async function openConfigModal() {
    if (!ctx.openModal) return;
    let spUrl = "";
    try {
      const cfg = await apiFetch("/api/v1/garantia/config", { requireOnline: true, offlineCache: false });
      spUrl = cfg.data?.sharepoint_url || "";
    } catch {
      spUrl = "";
    }
    const safeSp = /^https?:\/\//i.test(spUrl) ? spUrl : "";

    const modalBody = ctx.openModal({
      title: "⚙️ Configurar / Enviar Planilha de Garantia",
      html: `
        <form id="ga-cfg-link-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">🌐 Link SharePoint / Atualizar Online</div>
          <input name="sharepoint_url" class="input" value="${escapeHtml(spUrl)}" placeholder="https://...sharepoint.com/..." />
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
            <span id="ga-cfg-link-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            ${safeSp ? `<a class="btn" href="${escapeHtml(safeSp)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">Abrir SharePoint ↗</a>` : ""}
            <button type="submit" class="btn">💾 Salvar Link</button>
            <button type="button" id="ga-cfg-sync-now" class="btn btn-primary">🚀 Salvar e Sincronizar</button>
          </div>
        </form>

        <form id="ga-cfg-up-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">📥 Envio Direto de Planilha (.xlsx / .xls)</div>
          <input name="file" class="input" type="file" accept=".xlsx,.xls" required />
          <div style="display:flex;gap:8px;align-items:center;">
            <span id="ga-cfg-up-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            <button type="submit" class="btn btn-primary">⚡ Processar e Gravar no Banco</button>
          </div>
        </form>
      `,
    });

    const linkForm = modalBody.querySelector("#ga-cfg-link-form");
    const linkMsg = modalBody.querySelector("#ga-cfg-link-msg");
    linkForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        await apiFetch("/api/v1/garantia/config", {
          method: "PUT",
          requireOnline: true,
          offlineCache: false,
          body: { sharepoint_url: new FormData(linkForm).get("sharepoint_url") || "" },
        });
        linkMsg.textContent = "✅ Link salvo!";
      } catch (err) {
        linkMsg.textContent = `Erro: ${err.message}`;
      }
    });
    modalBody.querySelector("#ga-cfg-sync-now").addEventListener("click", async () => {
      try {
        await apiFetch("/api/v1/garantia/config", {
          method: "PUT",
          requireOnline: true,
          offlineCache: false,
          body: { sharepoint_url: new FormData(linkForm).get("sharepoint_url") || "" },
        });
        ctx.closeModal?.();
        runSyncStream();
      } catch (err) {
        linkMsg.textContent = `Erro: ${err.message}`;
      }
    });

    const upForm = modalBody.querySelector("#ga-cfg-up-form");
    const upMsg = modalBody.querySelector("#ga-cfg-up-msg");
    upForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      upMsg.textContent = "Processando planilha...";
      try {
        const res = await fetch("/api/v1/garantia/upload", {
          method: "POST",
          credentials: "same-origin",
          body: new FormData(upForm),
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
        upMsg.textContent = `✅ ${data.message || "Planilha importada!"}`;
        await fetchData();
        renderSidebar();
        renderAll();
      } catch (err) {
        upMsg.textContent = `Erro: ${err.message}`;
      }
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const uniq = (list, fn, first = "Todos") => [first, ...new Set(list.map(fn).filter(Boolean))].sort((a, b) => (a === first ? -1 : b === first ? 1 : a.localeCompare(b, "pt-BR")));

    const topHtml = `
      <div style="font-weight:700;font-size:0.9rem;">🛡️ Controle de Garantia</div>
      <button id="sb-ga-sync" class="btn btn-primary" type="button">🔄 Sincronizar Planilha</button>
      <button id="sb-ga-cfg" class="btn" type="button">⚙️ Configurar / Enviar Planilha</button>
    `;

    let filtersHtml = "";
    if (state.activeTab === "contratos") {
      const forns = uniq(contratos, (r) => r.fornecedor);
      const statuses = ["Todos", "Garantia Ativa", "A Vencer (≤ 30 dias)", "Garantia Vencida", "Não Informada"];
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Contratos</div>
        <div><label class="field-label">Fornecedor / Empresa</label><select id="sb-ga-c-forn" class="input">${forns.map((v) => `<option value="${escapeHtml(v)}" ${v === state.cForn ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Status da Vigência</label><select id="sb-ga-c-status" class="input">${statuses.map((v) => `<option value="${escapeHtml(v)}" ${v === state.cStatus ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">🔎 Buscar (Contrato, SAJ, Item, NF)</label><input id="sb-ga-c-search" class="input" type="search" value="${escapeHtml(state.cSearch)}" /></div>
      `;
    } else if (state.activeTab === "chamados") {
      const statuses = uniq(chamados, (r) => r.status);
      const itens = uniq(chamados, (r) => r.item);
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Chamados</div>
        <div><label class="field-label">Status</label><select id="sb-ga-ch-status" class="input">${statuses.map((v) => `<option value="${escapeHtml(v)}" ${v === state.chStatus ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Tipo de Item</label><select id="sb-ga-ch-item" class="input">${itens.map((v) => `<option value="${escapeHtml(v)}" ${v === state.chItem ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">🔎 Buscar (Patrimônio, Serial, Defeito)</label><input id="sb-ga-ch-search" class="input" type="search" value="${escapeHtml(state.chSearch)}" /></div>
      `;
    } else if (state.activeTab === "agendamentos") {
      const tecs = uniq(agendamentos, (r) => r.tecnico);
      const datas = uniq(agendamentos, (r) => r.data_prevista, "Todas");
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Agendamentos</div>
        <div><label class="field-label">Técnico</label><select id="sb-ga-ag-tec" class="input">${tecs.map((v) => `<option value="${escapeHtml(v)}" ${v === state.agTec ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Data Prevista</label><select id="sb-ga-ag-data" class="input">${datas.map((v) => `<option value="${escapeHtml(v)}" ${v === state.agData ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">🔎 Buscar (Técnico, Chamado, Hora)</label><input id="sb-ga-ag-search" class="input" type="search" value="${escapeHtml(state.agSearch)}" /></div>
      `;
    } else if (state.activeTab === "calendario") {
      const forns = uniq(contratos, (r) => r.fornecedor);
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros do Calendário</div>
        <div><label class="field-label">Tipo de Evento</label><select id="sb-ga-cal-tipo" class="input">
          <option value="Todos" ${state.calTipo === "Todos" ? "selected" : ""}>Todos</option>
          <option value="vencimento" ${state.calTipo === "vencimento" ? "selected" : ""}>Vencimento de Contrato</option>
          <option value="agendamento" ${state.calTipo === "agendamento" ? "selected" : ""}>Agendamento Técnico</option>
        </select></div>
        <div><label class="field-label">Fornecedor</label><select id="sb-ga-cal-forn" class="input">${forns.map((v) => `<option value="${escapeHtml(v)}" ${v === state.calForn ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
      `;
    }

    const sb = ctx.setSidebarHtml(`${topHtml}${filtersHtml}`);
    sb.querySelector("#sb-ga-sync")?.addEventListener("click", runSyncStream);
    sb.querySelector("#sb-ga-cfg")?.addEventListener("click", openConfigModal);

    sb.querySelector("#sb-ga-c-forn")?.addEventListener("change", (e) => { state.cForn = e.target.value; renderAll(); });
    sb.querySelector("#sb-ga-c-status")?.addEventListener("change", (e) => { state.cStatus = e.target.value; renderAll(); });
    sb.querySelector("#sb-ga-c-search")?.addEventListener("input", (e) => { state.cSearch = e.target.value; renderAll(); });

    sb.querySelector("#sb-ga-ch-status")?.addEventListener("change", (e) => { state.chStatus = e.target.value; renderAll(); });
    sb.querySelector("#sb-ga-ch-item")?.addEventListener("change", (e) => { state.chItem = e.target.value; renderAll(); });
    sb.querySelector("#sb-ga-ch-search")?.addEventListener("input", (e) => { state.chSearch = e.target.value; renderAll(); });

    sb.querySelector("#sb-ga-ag-tec")?.addEventListener("change", (e) => { state.agTec = e.target.value; renderAll(); });
    sb.querySelector("#sb-ga-ag-data")?.addEventListener("change", (e) => { state.agData = e.target.value; renderAll(); });
    sb.querySelector("#sb-ga-ag-search")?.addEventListener("input", (e) => { state.agSearch = e.target.value; renderAll(); });

    sb.querySelector("#sb-ga-cal-tipo")?.addEventListener("change", (e) => { state.calTipo = e.target.value; renderAll(); });
    sb.querySelector("#sb-ga-cal-forn")?.addEventListener("change", (e) => { state.calForn = e.target.value; renderAll(); });
  }

  function renderAll() {
    tabBtns.forEach((b) => b.classList.toggle("btn-primary", b.dataset.gatab === state.activeTab));

    const ativos = contratos.filter((c) => String(c.status_garantia || "").toLowerCase().includes("ativa")).length;
    const vencidos = contratos.filter((c) => String(c.status_garantia || "").toLowerCase().includes("vencida")).length;

    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "Contratos", value: contratos.length, sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : `${ativos} ativos • ${vencidos} vencidos` },
      { label: "Chamados de Garantia", value: chamados.length, color: "var(--warning-color)", sub: "Ocorrências abertas/concluídas" },
      { label: "Agendamentos", value: agendamentos.length, color: "var(--info-color)", sub: "Atendimentos técnicos" },
    ]);

    if (state.activeTab === "contratos") {
      const q = state.cSearch.trim().toLowerCase();
      const filtered = contratos.filter((c) => {
        if (state.cForn !== "Todos" && c.fornecedor !== state.cForn) return false;
        if (state.cStatus !== "Todos") {
          const dias = Number(c.dias_restantes);
          if (state.cStatus === "A Vencer (≤ 30 dias)") {
            if (!Number.isFinite(dias) || dias < 0 || dias > 30) return false;
          } else if (c.status_garantia !== state.cStatus) {
            return false;
          }
        }
        if (!q) return true;
        return [c.contrato, c.pu_saj, c.item, c.fornecedor, c.nota_fiscal].join(" ").toLowerCase().includes(q);
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">📋 Relação de Contratos de Garantia (${filtered.length})</h2>
          <button id="ga-csv-c" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="ga-c-tbl"></div>
      `;
      bodyEl.querySelector("#ga-csv-c").addEventListener("click", () => {
        downloadCsv(
          `garantia_contratos_${Date.now()}.csv`,
          ["Contrato", "Item", "Fornecedor", "Início", "Fim", "Status", "Dias Restantes", "Suporte"],
          filtered.map((c) => [c.contrato, c.item, c.fornecedor, c.garantia_inicio, c.garantia_fim, c.status_garantia, c.dias_restantes, c.link_suporte])
        );
      });
      mountPaginatedTable(bodyEl.querySelector("#ga-c-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhum contrato encontrado.",
        pageSize: 25,
        columns: [
          { label: "Contrato", render: (c) => `<td class="mono"><strong>${escapeHtml(c.contrato || "—")}</strong></td>` },
          { label: "Item", render: (c) => `<td>${escapeHtml(c.item || "—")}</td>` },
          { label: "Fornecedor", render: (c) => `<td>${escapeHtml(c.fornecedor || "—")}</td>` },
          { label: "Fim Vigência", render: (c) => `<td class="mono">${escapeHtml(formatDateBr(c.garantia_fim))}</td>` },
          { label: "Status", render: (c) => `<td><span class="nav-badge">${escapeHtml(c.status_garantia || "—")}</span></td>` },
          { label: "Dias Rest.", render: (c) => `<td class="mono"><strong>${escapeHtml(c.dias_restantes ?? "—")}</strong></td>` },
          {
            label: "Suporte",
            render: (c) => {
              const safe = /^https?:\/\//i.test(String(c.link_suporte || "").trim()) ? String(c.link_suporte).trim() : "";
              return `<td>${safe ? `<a href="${escapeHtml(safe)}" target="_blank" rel="noopener noreferrer" style="color:#60a5fa;text-decoration:none;">Abrir ↗</a>` : "—"}</td>`;
            },
          },
        ],
      });
    } else if (state.activeTab === "chamados") {
      const q = state.chSearch.trim().toLowerCase();
      const filtered = chamados.filter((c) => {
        if (state.chStatus !== "Todos" && c.status !== state.chStatus) return false;
        if (state.chItem !== "Todos" && c.item !== state.chItem) return false;
        if (!q) return true;
        return [c.patrimonio, c.numero_serie, c.chamado_mpm, c.chamado_externo, c.defeito, c.solucao, c.item].join(" ").toLowerCase().includes(q);
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">🛠️ Chamados de Garantia (${filtered.length})</h2>
          <button id="ga-csv-ch" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="ga-ch-tbl"></div>
      `;
      bodyEl.querySelector("#ga-csv-ch").addEventListener("click", () => {
        downloadCsv(
          `garantia_chamados_${Date.now()}.csv`,
          ["Item", "Status", "Patrimônio", "Serial", "Chamado MPM", "Chamado Ext.", "Defeito", "Solução", "Abertura"],
          filtered.map((c) => [c.item, c.status, c.patrimonio, c.numero_serie, c.chamado_mpm, c.chamado_externo, c.defeito, c.solucao, c.data_abertura])
        );
      });
      mountPaginatedTable(bodyEl.querySelector("#ga-ch-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhum chamado de garantia encontrado.",
        pageSize: 25,
        columns: [
          { label: "Item", render: (c) => `<td>${escapeHtml(c.item || "—")}</td>` },
          { label: "Status", render: (c) => `<td><span class="nav-badge">${escapeHtml(c.status || "—")}</span></td>` },
          { label: "Patrimônio", render: (c) => `<td class="mono"><strong>${escapeHtml(c.patrimonio || "—")}</strong></td>` },
          { label: "Serial", render: (c) => `<td class="mono" style="font-size:0.76rem;white-space:pre-line;">${escapeHtml(c.numero_serie || "—")}</td>` },
          { label: "Chamado MPMS", render: (c) => `<td class="mono">${escapeHtml(c.chamado_mpm || "—")}</td>` },
          { label: "Chamado Ext.", render: (c) => `<td class="mono">${escapeHtml(c.chamado_externo || "—")}</td>` },
          { label: "Defeito", render: (c) => `<td style="max-width:200px;font-size:0.78rem;">${escapeHtml(c.defeito || "—")}</td>` },
          { label: "Solução", render: (c) => `<td style="max-width:180px;font-size:0.78rem;">${escapeHtml(c.solucao || "—")}</td>` },
        ],
      });
    } else if (state.activeTab === "agendamentos") {
      const q = state.agSearch.trim().toLowerCase();
      const filtered = agendamentos.filter((a) => {
        if (state.agTec !== "Todos" && a.tecnico !== state.agTec) return false;
        if (state.agData !== "Todas" && a.data_prevista !== state.agData) return false;
        if (!q) return true;
        return [a.tecnico, a.chamado_a_atender, a.hora_prevista, a.data_prevista].join(" ").toLowerCase().includes(q);
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">🕒 Agendamentos de Atendimento Técnico (${filtered.length})</h2>
          <button id="ga-csv-ag" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="ga-ag-tbl"></div>
      `;
      bodyEl.querySelector("#ga-csv-ag").addEventListener("click", () => {
        downloadCsv(
          `garantia_agendamentos_${Date.now()}.csv`,
          ["Técnico", "Data Prevista", "Hora Prevista", "Chamado"],
          filtered.map((a) => [a.tecnico, a.data_prevista, a.hora_prevista, a.chamado_a_atender])
        );
      });
      mountPaginatedTable(bodyEl.querySelector("#ga-ag-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhum agendamento encontrado.",
        pageSize: 25,
        columns: [
          { label: "Técnico", render: (a) => `<td><strong>${escapeHtml(a.tecnico || "—")}</strong></td>` },
          { label: "Data Prevista", render: (a) => `<td class="mono">${escapeHtml(formatDateBr(a.data_prevista))}</td>` },
          { label: "Hora", render: (a) => `<td class="mono">${escapeHtml(a.hora_prevista || "—")}</td>` },
          { label: "Chamado", render: (a) => `<td class="mono">${escapeHtml(a.chamado_a_atender || "—")}</td>` },
        ],
      });
    } else if (state.activeTab === "calendario") {
      const events = [];
      if (state.calTipo === "Todos" || state.calTipo === "vencimento") {
        for (const c of contratos) {
          if (state.calForn !== "Todos" && c.fornecedor !== state.calForn) continue;
          if (!c.garantia_fim) continue;
          const vencida = String(c.status_garantia || "").toLowerCase().includes("vencida");
          events.push({
            title: `📜 Venc: ${c.contrato || c.item}`,
            start: c.garantia_fim,
            allDay: true,
            backgroundColor: vencida ? "#ef4444" : "#10b981",
            borderColor: vencida ? "#dc2626" : "#059669",
            extendedProps: { tipo: "Vencimento de Contrato", detalhes: `${c.fornecedor || ""} — ${c.item || ""} (${c.status_garantia || ""})` },
          });
        }
      }
      if (state.calTipo === "Todos" || state.calTipo === "agendamento") {
        for (const a of agendamentos) {
          if (!a.data_prevista) continue;
          events.push({
            title: `🛠️ ${a.tecnico || "Técnico"} (#${a.chamado_a_atender || "—"})`,
            start: a.data_prevista,
            allDay: true,
            backgroundColor: "#0284c7",
            borderColor: "#0369a1",
            extendedProps: { tipo: "Agendamento de Atendimento", detalhes: `Hora: ${a.hora_prevista || "—"} • Chamado: ${a.chamado_a_atender || "—"}` },
          });
        }
      }

      bodyEl.innerHTML = `<div id="ga-cal-mount"></div>`;
      mountCalendar(bodyEl.querySelector("#ga-cal-mount"), {
        events,
        legend: [
          { label: "📜 Garantia Ativa", color: "#10b981" },
          { label: "⚠️ Garantia Vencida", color: "#ef4444" },
          { label: "🛠️ Agendamento Técnico", color: "#0284c7" },
        ],
        onEventClick: (ev) => {
          if (!ctx.openModal) return;
          ctx.openModal({
            title: ev.title,
            html: `<div class="card" style="padding:12px;font-size:0.84rem;"><div><strong>${escapeHtml(ev.extendedProps?.tipo || "")}</strong></div><div class="muted" style="margin-top:6px;">${escapeHtml(ev.extendedProps?.detalhes || "")}</div></div>`,
          });
        },
      });
    } else {
      const countBy = (list, fn) => {
        const m = new Map();
        for (const r of list) {
          const k = fn(r) || "Não informado";
          m.set(k, (m.get(k) || 0) + 1);
        }
        return [...m.entries()].sort((a, b) => b[1] - a[1]);
      };

      bodyEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">📊 Análise Gráfica do Controle de Garantia</h2>
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px;margin-top:12px;">
          ${buildBarChartHtml("Contratos por Status", countBy(contratos, (c) => c.status_garantia), "#10b981")}
          ${buildBarChartHtml("Contratos por Fornecedor", countBy(contratos, (c) => c.fornecedor), "#3b82f6")}
          ${buildBarChartHtml("Chamados por Status", countBy(chamados, (c) => c.status), "#f59e0b")}
          ${buildBarChartHtml("Chamados por Item", countBy(chamados, (c) => c.item), "#8b5cf6")}
        </div>
      `;
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.gatab;
      renderSidebar();
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
