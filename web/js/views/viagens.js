/**
 * View dedicada: Viagens da Bancada — Sistema Bancada STI PWA.
 * Separada de Plantões/Férias/Eventos, espelhando src/tabs/viagens.py:
 * - Subaba 1: 📅 Calendário de Viagens (FullCalendar v6)
 * - Subaba 2: 📋 Histórico de Viagens (tabela paginada + CSV)
 * - Sidebar contextual com 🔄 Sincronizar Viagens (SSE), Ano, Técnico, Localidade e Busca
 */

import { apiFetch } from "../api.js";
import { mountCalendar } from "../components/calendar.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

function addOneDayIso(ymd) {
  const m = String(ymd || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return ymd;
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + 1));
  return d.toISOString().slice(0, 10);
}

function getYearFromRow(r) {
  const m = String(r.saida_iso || r.retorno_iso || "").match(/^(\d{4})/);
  return m ? m[1] : "";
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

export async function renderViagens(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Viagens da Bancada...</div>`;

  let items = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/viagens?limit=2000");
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar viagens: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const anosSet = new Set([...items.map(getYearFromRow).filter(Boolean), String(new Date().getFullYear())]);
  const anos = ["Todos", ...[...anosSet].sort((a, b) => Number(b) - Number(a))];
  const defaultAno = anosSet.has(String(new Date().getFullYear())) ? String(new Date().getFullYear()) : anos[1] || "Todos";

  const state = {
    activeTab: "calendario", // "calendario" | "tabela"
    ano: defaultAno,
    tecnico: "Todos",
    localidade: "Todas",
    search: "",
  };

  container.innerHTML = `
    <div id="vi-sync-log-mount"></div>
    <div id="vi-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-vitab="calendario" id="vi-tab-cal">📅 Calendário de Viagens</button>
        <button class="btn" data-vitab="tabela" id="vi-tab-tbl">📋 Histórico de Viagens</button>
      </div>
    </section>

    <section class="card" id="vi-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#vi-sync-log-mount"), {
    title: "🔄 Sincronização de Viagens",
  });
  const kpiMount = container.querySelector("#vi-kpi-mount");
  const bodyEl = container.querySelector("#vi-body");
  const tabCalBtn = container.querySelector("#vi-tab-cal");
  const tabTblBtn = container.querySelector("#vi-tab-tbl");

  function openViagemModal(r) {
    if (!ctx.openModal) return;
    ctx.openModal({
      title: `✈️ Viagem — ${r.localidade || "Comarca"}`,
      html: `
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">Técnico(s):</span><br/><strong>${escapeHtml(r.quem_foi || "—")}</strong></div>
          <div><span class="muted">Localidade:</span><br/><strong>${escapeHtml(r.localidade || "—")}</strong></div>
          <div><span class="muted">Saída:</span><br/><span class="mono">${escapeHtml(r.saida_br || r.saida_iso || "—")}</span></div>
          <div><span class="muted">Retorno:</span><br/><span class="mono">${escapeHtml(r.retorno_br || r.retorno_iso || "—")}</span></div>
          <div><span class="muted">Chamado:</span><br/><span class="mono">${escapeHtml(r.chamado || "—")}</span></div>
          <div><span class="muted">Chamado Diária:</span><br/><span class="mono">${escapeHtml(r.chamado_diaria || "—")}</span></div>
        </div>
      `,
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const tecnicos = ["Todos", ...new Set(items.map((r) => r.quem_foi).filter(Boolean))].sort((a, b) => (a === "Todos" ? -1 : a.localeCompare(b, "pt-BR")));
    const localidades = ["Todas", ...new Set(items.map((r) => r.localidade).filter(Boolean))].sort((a, b) => (a === "Todas" ? -1 : a.localeCompare(b, "pt-BR")));

    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">✈️ Viagens da Bancada</div>
      <button id="sb-vi-sync" class="btn btn-primary" type="button">🔄 Sincronizar Viagens</button>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros</div>
      <div>
        <label class="field-label" for="sb-vi-ano">📅 Ano</label>
        <select id="sb-vi-ano" class="input">
          ${anos.map((a) => `<option value="${escapeHtml(a)}" ${a === state.ano ? "selected" : ""}>${escapeHtml(a)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-vi-tec">👤 Técnico</label>
        <select id="sb-vi-tec" class="input">
          ${tecnicos.map((t) => `<option value="${escapeHtml(t)}" ${t === state.tecnico ? "selected" : ""}>${escapeHtml(t)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-vi-loc">📍 Localidade</label>
        <select id="sb-vi-loc" class="input">
          ${localidades.map((l) => `<option value="${escapeHtml(l)}" ${l === state.localidade ? "selected" : ""}>${escapeHtml(l)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-vi-search">🔎 Busca rápida</label>
        <input id="sb-vi-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Localidade, técnico, chamado..." />
      </div>
      <button id="sb-vi-clear" class="btn" type="button">🧹 Limpar filtros</button>
    `);

    sb.querySelector("#sb-vi-sync")?.addEventListener("click", () => {
      const btn = sb.querySelector("#sb-vi-sync");
      btn.disabled = true;
      syncAcc.runStream("/api/v1/viagens/sync/stream", {
        startMessage: "Sincronizando planilha de Viagens...",
        autoHideMs: 1500,
        onDone: async () => {
          try {
            await fetchData();
            renderSidebar();
            renderAll();
          } finally {
            btn.disabled = false;
          }
        },
      });
    });

    sb.querySelector("#sb-vi-ano")?.addEventListener("change", (e) => {
      state.ano = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-vi-tec")?.addEventListener("change", (e) => {
      state.tecnico = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-vi-loc")?.addEventListener("change", (e) => {
      state.localidade = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-vi-search")?.addEventListener("input", (e) => {
      state.search = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-vi-clear")?.addEventListener("click", () => {
      state.ano = defaultAno;
      state.tecnico = "Todos";
      state.localidade = "Todas";
      state.search = "";
      renderSidebar();
      renderAll();
    });
  }

  function renderAll() {
    const q = state.search.trim().toLowerCase();
    const filtered = items.filter((r) => {
      if (state.ano !== "Todos" && getYearFromRow(r) !== state.ano) return false;
      if (state.tecnico !== "Todos" && r.quem_foi !== state.tecnico) return false;
      if (state.localidade !== "Todas" && r.localidade !== state.localidade) return false;
      if (!q) return true;
      return [r.quem_foi, r.localidade, r.chamado, r.chamado_diaria, r.saida_br, r.retorno_br]
        .join(" ")
        .toLowerCase()
        .includes(q);
    });

    const locCount = new Set(filtered.map((r) => r.localidade).filter(Boolean)).size;
    const tecCount = new Set(filtered.map((r) => r.quem_foi).filter(Boolean)).size;

    kpiMount.innerHTML = buildKpiGridHtml([
      {
        label: "Viagens (Filtradas / Total)",
        valueHtml: `${filtered.length} <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${items.length}</span>`,
        sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : `Ano: ${state.ano}`,
      },
      { label: "Comarcas / Localidades", value: locCount, color: "var(--info-color)", sub: "Destinos atendidos" },
      { label: "Técnicos", value: tecCount, color: "var(--accent-ok)", sub: "Com viagens no período" },
    ]);

    [tabCalBtn, tabTblBtn].forEach((b) => b.classList.toggle("btn-primary", b.dataset.vitab === state.activeTab));
    tabTblBtn.textContent = `📋 Histórico de Viagens (${filtered.length})`;

    if (state.activeTab === "calendario") {
      const events = filtered
        .filter((r) => r.saida_iso)
        .map((r) => ({
          title: `✈️ ${r.localidade || "Viagem"} — ${r.quem_foi || ""}`,
          start: r.saida_iso,
          end: r.retorno_iso ? addOneDayIso(r.retorno_iso) : undefined,
          allDay: true,
          backgroundColor: "#0284c7",
          borderColor: "#0369a1",
          extendedProps: { _raw: r },
        }));

      bodyEl.innerHTML = `<div id="vi-cal-mount"></div>`;
      mountCalendar(bodyEl.querySelector("#vi-cal-mount"), {
        events,
        legend: [{ label: "✈️ Viagens da Bancada", color: "#0284c7" }],
        onEventClick: (ev) => {
          if (ev.extendedProps?._raw) openViagemModal(ev.extendedProps._raw);
        },
      });
    } else {
      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">📋 Histórico de Viagens (${filtered.length})</h2>
          <button id="vi-csv-btn" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="vi-tbl-mount"></div>
      `;
      bodyEl.querySelector("#vi-csv-btn").addEventListener("click", () => {
        downloadCsv(
          `viagens_bancada_${state.ano}.csv`,
          ["Saída", "Retorno", "Localidade", "Técnico", "Chamado", "Chamado Diária"],
          filtered.map((r) => [r.saida_br, r.retorno_br, r.localidade, r.quem_foi, r.chamado, r.chamado_diaria])
        );
      });
      mountPaginatedTable(bodyEl.querySelector("#vi-tbl-mount"), {
        rows: filtered,
        emptyMessage: "Nenhuma viagem encontrada para os filtros selecionados.",
        pageSize: 25,
        columns: [
          { label: "Saída", render: (r) => `<td class="mono"><strong>${escapeHtml(r.saida_br || r.saida_iso || "—")}</strong></td>` },
          { label: "Retorno", render: (r) => `<td class="mono">${escapeHtml(r.retorno_br || r.retorno_iso || "—")}</td>` },
          { label: "Localidade", render: (r) => `<td><strong>${escapeHtml(r.localidade || "—")}</strong></td>` },
          { label: "Técnico", render: (r) => `<td>${escapeHtml(r.quem_foi || "—")}</td>` },
          { label: "Chamado", render: (r) => `<td class="mono">${escapeHtml(r.chamado || "—")}</td>` },
          { label: "Chamado Diária", render: (r) => `<td class="mono">${escapeHtml(r.chamado_diaria || "—")}</td>` },
        ],
      });
    }
  }

  [tabCalBtn, tabTblBtn].forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.vitab;
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
