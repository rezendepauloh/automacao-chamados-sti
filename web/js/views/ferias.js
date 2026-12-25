/**
 * View dedicada: Férias da Bancada — Sistema Bancada STI PWA.
 * Separada de Plantões/Viagens/Eventos, espelhando src/tabs/ferias.py:
 * - Subaba 1: 📅 Calendário de Férias (FullCalendar v6)
 * - Subaba 2: 📋 Relação de Férias & Recessos (tabela paginada + CSV)
 * - Alerta automático de sobreposição de datas entre membros
 * - Sidebar contextual com 🔄 Sincronizar Férias (SSE), Ano, Membro, Tipo e Busca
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

function detectOverlaps(rows) {
  const overlaps = [];
  const valid = rows.filter((r) => r.data_inicio_iso && r.data_fim_iso && r.membro);
  for (let i = 0; i < valid.length; i += 1) {
    for (let j = i + 1; j < valid.length; j += 1) {
      const a = valid[i];
      const b = valid[j];
      if (a.membro === b.membro) continue;
      if (a.data_inicio_iso <= b.data_fim_iso && b.data_inicio_iso <= a.data_fim_iso) {
        const s = a.data_inicio_iso > b.data_inicio_iso ? a.data_inicio_iso : b.data_inicio_iso;
        const e = a.data_fim_iso < b.data_fim_iso ? a.data_fim_iso : b.data_fim_iso;
        overlaps.push({ a: a.membro, b: b.membro, start: s, end: e });
      }
    }
  }
  return overlaps;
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

export async function renderFerias(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Férias da Bancada...</div>`;

  let items = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/ferias?limit=2000");
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar férias: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const anosSet = new Set([...items.map((r) => String(r.ano || "").trim()).filter(Boolean), String(new Date().getFullYear())]);
  const anos = ["Todos", ...[...anosSet].sort((a, b) => Number(b) - Number(a))];
  const defaultAno = anosSet.has(String(new Date().getFullYear())) ? String(new Date().getFullYear()) : anos[1] || "Todos";

  const state = {
    activeTab: "calendario", // "calendario" | "tabela"
    ano: defaultAno,
    membro: "Todos",
    tipo: "Todos",
    search: "",
  };

  container.innerHTML = `
    <div id="fe-sync-log-mount"></div>
    <div id="fe-kpi-mount"></div>
    <div id="fe-overlap-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-fetab="calendario" id="fe-tab-cal">📅 Calendário de Férias</button>
        <button class="btn" data-fetab="tabela" id="fe-tab-tbl">📋 Relação de Férias &amp; Recessos</button>
      </div>
    </section>

    <section class="card" id="fe-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#fe-sync-log-mount"), {
    title: "🔄 Sincronização de Férias",
  });
  const kpiMount = container.querySelector("#fe-kpi-mount");
  const overlapMount = container.querySelector("#fe-overlap-mount");
  const bodyEl = container.querySelector("#fe-body");
  const tabCalBtn = container.querySelector("#fe-tab-cal");
  const tabTblBtn = container.querySelector("#fe-tab-tbl");

  function openFeriasModal(r) {
    if (!ctx.openModal) return;
    ctx.openModal({
      title: `🏖️ ${r.membro || "Membro"} — ${r.status || r.tipo_escala || "Férias"}`,
      html: `
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">Membro:</span><br/><strong>${escapeHtml(r.membro || "—")}</strong></div>
          <div><span class="muted">Tipo / Status:</span><br/>${escapeHtml(r.status || r.tipo_escala || "—")}</div>
          <div><span class="muted">Período:</span><br/><span class="mono">${escapeHtml(r.data_inicio_br || r.data_inicio_iso || "—")} → ${escapeHtml(r.data_fim_br || r.data_fim_iso || "—")}</span></div>
          <div><span class="muted">Dias:</span><br/><strong class="mono">${escapeHtml(r.dias || "—")}</strong></div>
          <div><span class="muted">Mês / Referência:</span><br/>${escapeHtml(r.mes_nome || r.mes || "—")}</div>
          <div><span class="muted">Descrição:</span><br/>${escapeHtml(r.periodo_bruto || "—")}</div>
        </div>
      `,
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const membros = ["Todos", ...new Set(items.map((r) => r.membro).filter(Boolean))].sort((a, b) => (a === "Todos" ? -1 : a.localeCompare(b, "pt-BR")));
    const tipos = ["Todos", ...new Set(items.map((r) => r.status || r.tipo_escala).filter(Boolean))].sort((a, b) => (a === "Todos" ? -1 : a.localeCompare(b, "pt-BR")));

    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">🏖️ Férias da Bancada</div>
      <button id="sb-fe-sync" class="btn btn-primary" type="button">🔄 Sincronizar Férias</button>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros</div>
      <div>
        <label class="field-label" for="sb-fe-ano">📅 Ano</label>
        <select id="sb-fe-ano" class="input">
          ${anos.map((a) => `<option value="${escapeHtml(a)}" ${a === state.ano ? "selected" : ""}>${escapeHtml(a)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-fe-membro">👤 Membro</label>
        <select id="sb-fe-membro" class="input">
          ${membros.map((m) => `<option value="${escapeHtml(m)}" ${m === state.membro ? "selected" : ""}>${escapeHtml(m)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-fe-tipo">🏷️ Tipo / Status</label>
        <select id="sb-fe-tipo" class="input">
          ${tipos.map((t) => `<option value="${escapeHtml(t)}" ${t === state.tipo ? "selected" : ""}>${escapeHtml(t)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-fe-search">🔎 Busca rápida</label>
        <input id="sb-fe-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Membro, período, mês..." />
      </div>
      <button id="sb-fe-clear" class="btn" type="button">🧹 Limpar filtros</button>
    `);

    sb.querySelector("#sb-fe-sync")?.addEventListener("click", () => {
      const btn = sb.querySelector("#sb-fe-sync");
      btn.disabled = true;
      syncAcc.runStream("/api/v1/ferias/sync/stream", {
        startMessage: "Sincronizando planilha de Férias...",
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

    sb.querySelector("#sb-fe-ano")?.addEventListener("change", (e) => {
      state.ano = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-fe-membro")?.addEventListener("change", (e) => {
      state.membro = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-fe-tipo")?.addEventListener("change", (e) => {
      state.tipo = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-fe-search")?.addEventListener("input", (e) => {
      state.search = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-fe-clear")?.addEventListener("click", () => {
      state.ano = defaultAno;
      state.membro = "Todos";
      state.tipo = "Todos";
      state.search = "";
      renderSidebar();
      renderAll();
    });
  }

  function renderAll() {
    const q = state.search.trim().toLowerCase();
    const filtered = items.filter((r) => {
      if (state.ano !== "Todos" && String(r.ano || "").trim() !== state.ano) return false;
      if (state.membro !== "Todos" && r.membro !== state.membro) return false;
      if (state.tipo !== "Todos" && (r.status || r.tipo_escala) !== state.tipo) return false;
      if (!q) return true;
      return [r.membro, r.status, r.tipo_escala, r.mes_nome, r.periodo_bruto, r.data_inicio_br, r.data_fim_br]
        .join(" ")
        .toLowerCase()
        .includes(q);
    });

    const totalDias = filtered.reduce((s, r) => s + (Number(r.dias) || 0), 0);
    const membrosUnicos = new Set(filtered.map((r) => r.membro).filter(Boolean)).size;
    const overlaps = detectOverlaps(filtered);

    kpiMount.innerHTML = buildKpiGridHtml([
      {
        label: "Períodos de Férias / Recesso",
        value: filtered.length,
        sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : `Ano: ${state.ano}`,
      },
      { label: "Membros", value: membrosUnicos, color: "var(--info-color)", sub: "Com períodos no filtro" },
      { label: "Total de Dias", value: totalDias, color: "var(--accent-ok)", sub: "Soma dos períodos filtrados" },
      { label: "Sobreposições", value: overlaps.length, color: overlaps.length ? "var(--warning-color)" : "var(--accent-ok)", sub: "Conflitos de datas entre membros" },
    ]);

    overlapMount.innerHTML = overlaps.length
      ? `<div class="card" style="padding:10px 14px;border-color:rgba(255,183,77,0.45);background:rgba(255,183,77,0.08);font-size:0.8rem;">
          <strong>⚠️ ${overlaps.length} sobreposição(ões) detectada(s):</strong>
          ${overlaps.slice(0, 4).map((o) => `${escapeHtml(o.a)} × ${escapeHtml(o.b)} (${escapeHtml(o.start)} → ${escapeHtml(o.end)})`).join(" • ")}
          ${overlaps.length > 4 ? ` • +${overlaps.length - 4} outras` : ""}
        </div>`
      : "";

    [tabCalBtn, tabTblBtn].forEach((b) => b.classList.toggle("btn-primary", b.dataset.fetab === state.activeTab));
    tabTblBtn.textContent = `📋 Relação de Férias & Recessos (${filtered.length})`;

    if (state.activeTab === "calendario") {
      const legendMap = new Map();
      const events = filtered
        .filter((r) => r.data_inicio_iso)
        .map((r) => {
          const color = r.cor_hex || "#10b981";
          const key = r.membro || "Férias";
          if (!legendMap.has(key)) legendMap.set(key, { label: key, color });
          return {
            title: `🏖️ ${r.membro || "Membro"} (${r.status || "Férias"})`,
            start: r.data_inicio_iso,
            end: r.data_fim_iso ? addOneDayIso(r.data_fim_iso) : undefined,
            allDay: true,
            backgroundColor: color,
            borderColor: color,
            extendedProps: { _raw: r },
          };
        });

      bodyEl.innerHTML = `<div id="fe-cal-mount"></div>`;
      mountCalendar(bodyEl.querySelector("#fe-cal-mount"), {
        events,
        legend: [...legendMap.values()].slice(0, 12),
        onEventClick: (ev) => {
          if (ev.extendedProps?._raw) openFeriasModal(ev.extendedProps._raw);
        },
      });
    } else {
      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">📋 Relação de Férias &amp; Recessos (${filtered.length})</h2>
          <button id="fe-csv-btn" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="fe-tbl-mount"></div>
      `;
      bodyEl.querySelector("#fe-csv-btn").addEventListener("click", () => {
        downloadCsv(
          `ferias_bancada_${state.ano}.csv`,
          ["Ano", "Membro", "Status", "Mês / Referência", "Início", "Fim", "Dias", "Descrição"],
          filtered.map((r) => [r.ano, r.membro, r.status || r.tipo_escala, r.mes_nome || r.mes, r.data_inicio_br, r.data_fim_br, r.dias, r.periodo_bruto])
        );
      });
      mountPaginatedTable(bodyEl.querySelector("#fe-tbl-mount"), {
        rows: filtered,
        emptyMessage: "Nenhum período de férias encontrado.",
        pageSize: 25,
        columns: [
          { label: "Membro", render: (r) => `<td><span style="display:inline-flex;align-items:center;gap:6px;"><span style="width:9px;height:9px;border-radius:50%;background:${escapeHtml(r.cor_hex || "#10b981")};display:inline-block;"></span><strong>${escapeHtml(r.membro || "—")}</strong></span></td>` },
          { label: "Status / Tipo", render: (r) => `<td><span class="nav-badge">${escapeHtml(r.status || r.tipo_escala || "—")}</span></td>` },
          { label: "Mês / Ref.", render: (r) => `<td>${escapeHtml(r.mes_nome || r.mes || "—")}</td>` },
          { label: "Início", render: (r) => `<td class="mono">${escapeHtml(r.data_inicio_br || r.data_inicio_iso || "—")}</td>` },
          { label: "Fim", render: (r) => `<td class="mono">${escapeHtml(r.data_fim_br || r.data_fim_iso || "—")}</td>` },
          { label: "Dias", render: (r) => `<td class="mono"><strong>${escapeHtml(r.dias || "—")}</strong></td>` },
          { label: "Descrição", render: (r) => `<td class="muted" style="font-size:0.78rem;">${escapeHtml(r.periodo_bruto || "—")}</td>` },
        ],
      });
    }
  }

  [tabCalBtn, tabTblBtn].forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.fetab;
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
