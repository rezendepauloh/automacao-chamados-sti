/**
 * View dedicada: Plantões da Bancada — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/plantoes.py:
 * - 3 subabas:
 *   1) 📅 Agenda / Calendário Interativo (componente calendar.js com Matutino + Semanal)
 *   2) ☀️ Plantão Matutino PGJ (08h-15h)
 *   3) 🌃 Plantão Semanal SIMP
 * - Sidebar contextual por subaba com ações (🔄 Sincronizar Tudo via SSE + 📥 Importar Planilha Matutino)
 *   e filtros específicos (Servidores Bancada/Todos, Ano, Dia da Semana, Mês e Busca)
 * - Modais de detalhe ao clicar em eventos do calendário + Importação Excel (.xlsx/.xls)
 * - Paginação completa + Exportação CSV
 */

import { apiFetch } from "../api.js";
import { mountCalendar } from "../components/calendar.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

function formatPhoneBr(raw) {
  const s = String(raw || "").trim();
  if (!s) return "—";
  const d = s.replace(/\D/g, "");
  if (d.length === 13 && d.startsWith("55")) {
    return `+${d.slice(0, 2)} ${d.slice(2, 4)} ${d.slice(4, 9)}-${d.slice(9)}`;
  }
  if (d.length === 11) {
    return `(${d.slice(0, 2)}) ${d.slice(2, 7)}-${d.slice(7)}`;
  }
  if (d.length === 9) {
    return `${d.slice(0, 5)}-${d.slice(5)}`;
  }
  return s;
}

function formatDateBrOnly(iso) {
  const m = String(iso || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso || "—");
}

function formatDateTimeBrStr(raw) {
  const m = String(raw || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}:\d{2}(?::\d{2})?))?/);
  if (!m) return String(raw || "—");
  return m[4] ? `${m[3]}/${m[2]}/${m[1]} ${m[4]}` : `${m[3]}/${m[2]}/${m[1]}`;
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

export async function renderPlantoes(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Escala de Plantões da Bancada...</div>`;

  let matutino = [];
  let semanal = [];
  let sharepointUrl = "";
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/plantoes?limit=2000");
    matutino = Array.isArray(res.data?.matutino) ? res.data.matutino : [];
    semanal = Array.isArray(res.data?.semanal) ? res.data.semanal : [];
    sharepointUrl = res.data?.sharepoint_matutino_url || "";
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar plantões: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const anosSet = new Set([
    ...matutino.map((r) => String(r.ano || "").trim()).filter(Boolean),
    ...semanal.map((r) => String(r.ano || "").trim()).filter(Boolean),
    String(new Date().getFullYear()),
  ]);
  const anosDisponiveis = ["Todos", ...[...anosSet].sort((a, b) => Number(b) - Number(a))];
  const defaultAno = anosSet.has(String(new Date().getFullYear()))
    ? String(new Date().getFullYear())
    : anosDisponiveis[1] || "Todos";

  const state = {
    activeTab: "agenda", // "agenda" | "matutino" | "semanal"
    bancadaOnly: false,
    ano: defaultAno,
    search: "",
    // Específicos por subaba
    matDiaSemana: "Todos",
    semMes: "Todos",
  };

  container.innerHTML = `
    <div id="pl-sync-log-mount"></div>
    <div id="pl-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-pltab="agenda" id="pl-tab-agenda">📅 Agenda / Calendário Interativo</button>
        <button class="btn" data-pltab="matutino" id="pl-tab-matutino">☀️ Plantão Matutino PGJ (08h-15h)</button>
        <button class="btn" data-pltab="semanal" id="pl-tab-semanal">🌃 Plantão Semanal SIMP</button>
      </div>
    </section>

    <section class="card" id="pl-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#pl-sync-log-mount"), {
    title: "🔄 Sincronização de Plantões (Matutino & SIMP)",
  });
  const kpiMount = container.querySelector("#pl-kpi-mount");
  const bodyEl = container.querySelector("#pl-body");
  const tabAgendaBtn = container.querySelector("#pl-tab-agenda");
  const tabMatBtn = container.querySelector("#pl-tab-matutino");
  const tabSemBtn = container.querySelector("#pl-tab-semanal");

  function openImportMatutinoModal() {
    if (!ctx.openModal) return;
    const safeSp = /^https?:\/\//i.test(sharepointUrl) ? sharepointUrl : "";
    const modalBody = ctx.openModal({
      title: "📥 Importar Planilha de Plantão Matutino",
      html: `
        <p class="muted" style="margin:0;font-size:0.82rem;">
          Acesse a planilha oficial no SharePoint para consultar/baixar uma cópia e faça o upload do arquivo Excel (.xlsx ou .xls) abaixo:
        </p>
        ${safeSp ? `<a class="btn" href="${escapeHtml(safeSp)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Abrir Planilha no SharePoint (Excel Online) ↗</a>` : ""}
        <form id="modal-imp-mat-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div>
            <label class="field-label">📄 Arquivo Excel da Escala Matutina (.xlsx / .xls)</label>
            <input name="file" class="input" type="file" accept=".xlsx,.xls" required />
          </div>
          <div style="display:flex;align-items:center;gap:8px;">
            <span id="modal-imp-mat-msg" class="muted" style="font-size:0.8rem;margin-right:auto;"></span>
            <button type="submit" class="btn btn-primary">⚡ Processar e Gravar no Banco</button>
          </div>
        </form>
      `,
    });

    const form = modalBody.querySelector("#modal-imp-mat-form");
    const msgEl = modalBody.querySelector("#modal-imp-mat-msg");
    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(form);
      msgEl.textContent = "Processando planilha...";
      try {
        const res = await fetch("/api/v1/plantoes/import-matutino", {
          method: "POST",
          credentials: "same-origin",
          body: fd,
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
        msgEl.textContent = `🎉 ${data.count || 0} registros importados com sucesso!`;
        await fetchData();
        renderSidebarForActiveTab();
        renderAll();
      } catch (err) {
        msgEl.textContent = `Erro: ${err.message}`;
      }
    });
  }

  function openEventModal(ev) {
    if (!ctx.openModal) return;
    const props = ev.extendedProps || {};
    ctx.openModal({
      title: ev.title || "Detalhes do Plantão",
      html: `
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">Tipo:</span><br/><strong>${escapeHtml(props.tipo || "Plantão")}</strong></div>
          <div><span class="muted">Início:</span><br/><span class="mono">${escapeHtml(props.raw_data_inicio || formatDateTimeBrStr(ev.start))}</span></div>
          <div><span class="muted">Término:</span><br/><span class="mono">${escapeHtml(props.raw_data_fim || formatDateTimeBrStr(ev.end || ev.start))}</span></div>
          ${props.telefone ? `<div><span class="muted">Telefone / Contato:</span><br/><strong class="mono">${escapeHtml(props.telefone)}</strong></div>` : ""}
        </div>
        ${
          props.detailsHtml
            ? `<div class="card" style="padding:12px;font-size:0.84rem;line-height:1.7;">${props.detailsHtml}</div>`
            : `<div class="card" style="padding:12px;font-size:0.84rem;"><span class="muted">Servidor:</span> <strong>${escapeHtml(props.servidor || "—")}</strong></div>`
        }
      `,
    });
  }

  function filterMatutino() {
    const q = state.search.trim().toLowerCase();
    return matutino.filter((r) => {
      if (state.ano !== "Todos" && String(r.ano || "").trim() !== state.ano) return false;
      if (state.bancadaOnly && !r.is_bancada) return false;
      if (state.activeTab === "matutino" && state.matDiaSemana !== "Todos" && r.dia_semana !== state.matDiaSemana) return false;
      if (!q) return true;
      return [r.data_iso, r.dia_semana, r.servidor, r.telefone, r.ano].join(" ").toLowerCase().includes(q);
    });
  }

  function filterSemanal() {
    const q = state.search.trim().toLowerCase();
    return semanal.filter((r) => {
      if (state.ano !== "Todos" && String(r.ano || "").trim() !== state.ano) return false;
      if (state.bancadaOnly && !r.is_bancada) return false;
      if (state.activeTab === "semanal" && state.semMes !== "Todos" && r.mes !== state.semMes) return false;
      if (!q) return true;
      return [r.mes, r.periodo_str, r.manutencao, r.service_desk, r.infraestrutura, r.desenvolvimento, r.ano]
        .join(" ")
        .toLowerCase()
        .includes(q);
    });
  }

  function renderSidebarForActiveTab() {
    if (!ctx.setSidebarHtml) return;

    const topActions = `
      <div style="font-weight:700;font-size:0.9rem;">📅 Plantões da Bancada</div>
      <button id="sb-pl-sync" class="btn btn-primary" type="button">🔄 Sincronizar Tudo</button>
      <button id="sb-pl-import" class="btn" type="button">📥 Importar Planilha Matutino</button>
    `;

    const commonFilters = `
      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros — ${
        state.activeTab === "agenda"
          ? "Agenda / Calendário"
          : state.activeTab === "matutino"
          ? "Plantão Matutino"
          : "Plantão Semanal"
      }</div>

      <div style="display:flex;flex-direction:column;gap:4px;font-size:0.78rem;">
        <span class="field-label" style="margin:0;">👥 Servidores Exibidos</span>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;">
          <input type="radio" name="sb-pl-serv" value="bancada" ${state.bancadaOnly ? "checked" : ""} />
          <span>🟢 Apenas Integrantes da Bancada</span>
        </label>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;">
          <input type="radio" name="sb-pl-serv" value="todos" ${!state.bancadaOnly ? "checked" : ""} />
          <span>🌐 Todos os Servidores da STI</span>
        </label>
      </div>

      <div>
        <label class="field-label" for="sb-pl-ano">📅 Selecionar Ano</label>
        <select id="sb-pl-ano" class="input">
          ${anosDisponiveis.map((a) => `<option value="${escapeHtml(a)}" ${a === state.ano ? "selected" : ""}>${escapeHtml(a)}</option>`).join("")}
        </select>
      </div>

      <div>
        <label class="field-label" for="sb-pl-search">🔎 Busca rápida</label>
        <input id="sb-pl-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Nome, telefone, período..." />
      </div>
    `;

    let extraFilter = "";
    if (state.activeTab === "matutino") {
      const dias = ["Todos", ...new Set(matutino.map((r) => r.dia_semana).filter(Boolean))];
      extraFilter = `
        <div>
          <label class="field-label" for="sb-pl-dia">📆 Dia da Semana</label>
          <select id="sb-pl-dia" class="input">
            ${dias.map((d) => `<option value="${escapeHtml(d)}" ${d === state.matDiaSemana ? "selected" : ""}>${escapeHtml(d)}</option>`).join("")}
          </select>
        </div>
      `;
    } else if (state.activeTab === "semanal") {
      const meses = ["Todos", ...new Set(semanal.map((r) => r.mes).filter(Boolean))];
      extraFilter = `
        <div>
          <label class="field-label" for="sb-pl-mes">🗓️ Mês</label>
          <select id="sb-pl-mes" class="input">
            ${meses.map((m) => `<option value="${escapeHtml(m)}" ${m === state.semMes ? "selected" : ""}>${escapeHtml(m)}</option>`).join("")}
          </select>
        </div>
      `;
    }

    const sb = ctx.setSidebarHtml(`
      ${topActions}
      ${commonFilters}
      ${extraFilter}
      <button id="sb-pl-clear" class="btn" type="button">🧹 Limpar filtros</button>
    `);

    sb.querySelector("#sb-pl-import")?.addEventListener("click", () => openImportMatutinoModal());
    sb.querySelector("#sb-pl-sync")?.addEventListener("click", () => {
      const btn = sb.querySelector("#sb-pl-sync");
      btn.disabled = true;
      const t0 = performance.now();
      syncAcc.runStream("/api/v1/plantoes/sync/stream", {
        startMessage: "Disparando sincronização de Plantões (Matutino & SIMP)...",
        autoHideMs: 1500,
        onDone: async (rc) => {
          try {
            await fetchData();
            const elapsed = ((performance.now() - t0) / 1000).toFixed(2);
            syncAcc.append(`Concluído (exit=${rc}) em ${elapsed}s.`);
            renderSidebarForActiveTab();
            renderAll();
          } catch (err) {
            syncAcc.append(`ERRO ao recarregar: ${err.message}`);
          } finally {
            btn.disabled = false;
          }
        },
      });
    });

    sb.querySelectorAll('input[name="sb-pl-serv"]').forEach((r) => {
      r.addEventListener("change", (e) => {
        state.bancadaOnly = e.target.value === "bancada";
        renderAll();
      });
    });
    sb.querySelector("#sb-pl-ano")?.addEventListener("change", (e) => {
      state.ano = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-pl-search")?.addEventListener("input", (e) => {
      state.search = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-pl-dia")?.addEventListener("change", (e) => {
      state.matDiaSemana = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-pl-mes")?.addEventListener("change", (e) => {
      state.semMes = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-pl-clear")?.addEventListener("click", () => {
      state.bancadaOnly = false;
      state.ano = defaultAno;
      state.search = "";
      state.matDiaSemana = "Todos";
      state.semMes = "Todos";
      renderSidebarForActiveTab();
      renderAll();
    });
  }

  function renderAll() {
    const matFiltered = filterMatutino();
    const semFiltered = filterSemanal();

    kpiMount.innerHTML = buildKpiGridHtml([
      {
        label: "Total de Escalas",
        value: matFiltered.length + semFiltered.length,
        sub: fromCache ? `Cache offline (${formatRelativeTime(savedAt)})` : `Ano: ${state.ano}`,
      },
      { label: "☀️ Plantão Matutino", value: matFiltered.length, color: "#e67e22", sub: "PGJ (08h-15h)" },
      { label: "🌃 Plantão Semanal", value: semFiltered.length, color: "#a855f7", sub: "Escala SIMP" },
    ]);

    [tabAgendaBtn, tabMatBtn, tabSemBtn].forEach((b) =>
      b.classList.toggle("btn-primary", b.dataset.pltab === state.activeTab)
    );
    tabMatBtn.textContent = `☀️ Plantão Matutino PGJ (${matFiltered.length})`;
    tabSemBtn.textContent = `🌃 Plantão Semanal SIMP (${semFiltered.length})`;

    if (state.activeTab === "agenda") {
      const events = [];
      for (const r of matFiltered) {
        const dt = String(r.data_iso || "").trim();
        if (!dt) continue;
        const parts = String(r.servidor || "").trim().split(/\s+/);
        const shortName = parts.length > 1 ? `${parts[0]} (${parts[parts.length - 1]})` : parts[0] || "Servidor";
        events.push({
          title: `☀️ Matutino: ${shortName}`,
          start: `${dt}T08:00:00`,
          end: `${dt}T15:00:00`,
          backgroundColor: "#e67e22",
          borderColor: "#d35400",
          extendedProps: {
            tipo: "Plantão Matutino PGJ (08h-15h)",
            servidor: r.servidor,
            telefone: formatPhoneBr(r.telefone),
            raw_data_inicio: `${formatDateBrOnly(dt)} 08:00`,
            raw_data_fim: `${formatDateBrOnly(dt)} 15:00`,
          },
        });
      }
      for (const r of semFiltered) {
        const dtIni = String(r.data_inicio || "").trim().replace(" ", "T");
        const dtFim = String(r.data_fim || "").trim().replace(" ", "T");
        if (!dtIni) continue;
        const display =
          state.bancadaOnly && Array.isArray(r.bancada_matches) && r.bancada_matches.length
            ? r.bancada_matches.map((s) => s.split(/\s+/)[0]).join(", ")
            : String(r.manutencao || "STI").trim().split(/\s+/)[0];
        events.push({
          title: `🌙 Semanal: ${display}`,
          start: dtIni,
          end: dtFim || dtIni,
          backgroundColor: "#8e44ad",
          borderColor: "#9b59b6",
          extendedProps: {
            tipo: "Plantão Semanal SIMP",
            raw_data_inicio: formatDateTimeBrStr(r.data_inicio),
            raw_data_fim: formatDateTimeBrStr(r.data_fim),
            detailsHtml: `
              <div><strong>Manutenção:</strong> ${escapeHtml(r.manutencao || "Não informado")}</div>
              <div><strong>Service Desk:</strong> ${escapeHtml(r.service_desk || "Não informado")}</div>
              <div><strong>Infraestrutura:</strong> ${escapeHtml(r.infraestrutura || "Não informado")}</div>
              <div><strong>Desenvolvimento:</strong> ${escapeHtml(r.desenvolvimento || "Não informado")}</div>
            `,
          },
        });
      }

      bodyEl.innerHTML = `<div id="pl-cal-mount"></div>`;
      mountCalendar(bodyEl.querySelector("#pl-cal-mount"), {
        events,
        legend: [
          { label: "☀️ Plantão Matutino PGJ (08h-15h)", color: "#e67e22" },
          { label: "🌙 Plantão Semanal SIMP", color: "#8e44ad" },
        ],
        onEventClick: openEventModal,
      });
    } else if (state.activeTab === "matutino") {
      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">☀️ Escala do Plantão Matutino (PGJ)</h2>
          <button id="pl-csv-mat" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="pl-mat-tbl"></div>
      `;
      bodyEl.querySelector("#pl-csv-mat").addEventListener("click", () => {
        downloadCsv(
          `plantao_matutino_${state.ano}.csv`,
          ["Data", "Dia da Semana", "Servidor", "Telefone / Contato", "Ano"],
          matFiltered.map((r) => [formatDateBrOnly(r.data_iso), r.dia_semana, r.servidor, formatPhoneBr(r.telefone), r.ano])
        );
      });
      mountPaginatedTable(bodyEl.querySelector("#pl-mat-tbl"), {
        rows: matFiltered,
        emptyMessage: "Nenhum registro de plantão matutino para os filtros selecionados.",
        pageSize: 25,
        columns: [
          { label: "Data", render: (r) => `<td class="mono"><strong>${escapeHtml(formatDateBrOnly(r.data_iso))}</strong></td>` },
          { label: "Dia da Semana", render: (r) => `<td>${escapeHtml(r.dia_semana || "—")}</td>` },
          { label: "Servidor", render: (r) => `<td>${escapeHtml(r.servidor || "—")}</td>` },
          { label: "Telefone / Contato", render: (r) => `<td class="mono">${escapeHtml(formatPhoneBr(r.telefone))}</td>` },
          { label: "Ano", render: (r) => `<td class="mono">${escapeHtml(r.ano || "—")}</td>` },
        ],
      });
    } else {
      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">🌃 Escala do Plantão Semanal STI (SIMP)</h2>
          <button id="pl-csv-sem" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="pl-sem-tbl"></div>
      `;
      bodyEl.querySelector("#pl-csv-sem").addEventListener("click", () => {
        downloadCsv(
          `plantao_semanal_${state.ano}.csv`,
          ["Mês", "Período", "Início", "Término", "Manutenção", "Service Desk", "Infraestrutura", "Desenvolvimento", "Ano"],
          semFiltered.map((r) => [
            r.mes, r.periodo_str, formatDateTimeBrStr(r.data_inicio), formatDateTimeBrStr(r.data_fim),
            r.manutencao, r.service_desk, r.infraestrutura, r.desenvolvimento, r.ano,
          ])
        );
      });
      mountPaginatedTable(bodyEl.querySelector("#pl-sem-tbl"), {
        rows: semFiltered,
        emptyMessage: "Nenhum registro de plantão semanal para os filtros selecionados.",
        pageSize: 25,
        columns: [
          { label: "Mês", render: (r) => `<td><strong>${escapeHtml(r.mes || "—")}</strong></td>` },
          { label: "Período", render: (r) => `<td class="mono" style="font-size:0.76rem;">${escapeHtml(r.periodo_str || "—")}</td>` },
          { label: "Manutenção", render: (r) => `<td>${escapeHtml(r.manutencao || "—")}</td>` },
          { label: "Service Desk", render: (r) => `<td>${escapeHtml(r.service_desk || "—")}</td>` },
          { label: "Infraestrutura", render: (r) => `<td>${escapeHtml(r.infraestrutura || "—")}</td>` },
          { label: "Desenvolvimento", render: (r) => `<td>${escapeHtml(r.desenvolvimento || "—")}</td>` },
          { label: "Ano", render: (r) => `<td class="mono">${escapeHtml(r.ano || "—")}</td>` },
        ],
      });
    }
  }

  [tabAgendaBtn, tabMatBtn, tabSemBtn].forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.pltab;
      renderSidebarForActiveTab();
      renderAll();
    });
  });

  renderSidebarForActiveTab();
  renderAll();
}
