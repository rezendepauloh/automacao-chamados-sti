/**
 * View dedicada: Calendário Geral Unificado — Sistema Bancada STI PWA.
 * Reúne em um único FullCalendar v6:
 * - ☀️ Plantão Matutino (PGJ)
 * - 🌙 Plantão Semanal (SIMP)
 * - 🏖️ Férias & Recessos
 * - ✈️ Viagens da Bancada
 * - 📌 Eventos Manuais (com criação e exclusão)
 * Inclui exportação .ics (Outlook) via POST /api/v1/calendario/ics.
 */

import { apiFetch } from "../api.js";
import { mountCalendar } from "../components/calendar.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml } from "../format.js";

function addOneDayIso(ymd) {
  const m = String(ymd || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return ymd;
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + 1));
  return d.toISOString().slice(0, 10);
}

export async function renderCalendarioGeral(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Calendário Geral Unificado...</div>`;

  let matutino = [];
  let semanal = [];
  let ferias = [];
  let viagens = [];
  let eventosManuais = [];

  async function fetchAll() {
    const [plRes, feRes, viRes, evRes] = await Promise.allSettled([
      apiFetch("/api/v1/plantoes?limit=2000"),
      apiFetch("/api/v1/ferias?limit=2000"),
      apiFetch("/api/v1/viagens?limit=2000"),
      apiFetch("/api/v1/eventos?limit=1000"),
    ]);
    matutino = plRes.status === "fulfilled" ? (plRes.value.data?.matutino || []) : [];
    semanal = plRes.status === "fulfilled" ? (plRes.value.data?.semanal || []) : [];
    ferias = feRes.status === "fulfilled" ? (feRes.value.data?.items || []) : [];
    viagens = viRes.status === "fulfilled" ? (viRes.value.data?.items || []) : [];
    eventosManuais = evRes.status === "fulfilled" ? (evRes.value.data?.items || []) : [];
  }

  await fetchAll();

  const state = {
    activeTab: "calendario", // "calendario" | "eventos"
    showMatutino: true,
    showSemanal: true,
    showFerias: true,
    showViagens: true,
    showEventos: true,
    bancadaOnly: false,
    search: "",
  };

  container.innerHTML = `
    <div id="cg-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-cgtab="calendario" id="cg-tab-cal">📅 Calendário Unificado</button>
        <button class="btn" data-cgtab="eventos" id="cg-tab-ev">📌 Eventos Manuais</button>
      </div>
    </section>

    <section class="card" id="cg-body"></section>
  `;

  const kpiMount = container.querySelector("#cg-kpi-mount");
  const bodyEl = container.querySelector("#cg-body");
  const tabCalBtn = container.querySelector("#cg-tab-cal");
  const tabEvBtn = container.querySelector("#cg-tab-ev");

  function buildUnifiedEvents() {
    const q = state.search.trim().toLowerCase();
    const list = [];

    if (state.showMatutino) {
      for (const r of matutino) {
        if (state.bancadaOnly && !r.is_bancada) continue;
        if (!r.data_iso) continue;
        const shortName = String(r.servidor || "Servidor").trim().split(/\s+/)[0];
        list.push({
          title: `☀️ Matutino: ${shortName}`,
          start: `${r.data_iso}T08:00:00`,
          end: `${r.data_iso}T15:00:00`,
          backgroundColor: "#e67e22",
          borderColor: "#d35400",
          extendedProps: { categoria: "Plantão Matutino", descricao: `${r.servidor || ""} • ${r.telefone || ""}` },
        });
      }
    }

    if (state.showSemanal) {
      for (const r of semanal) {
        if (state.bancadaOnly && !r.is_bancada) continue;
        if (!r.data_inicio) continue;
        list.push({
          title: `🌙 Semanal: ${r.mes || "SIMP"}`,
          start: String(r.data_inicio).replace(" ", "T"),
          end: r.data_fim ? String(r.data_fim).replace(" ", "T") : undefined,
          backgroundColor: "#8e44ad",
          borderColor: "#9b59b6",
          extendedProps: {
            categoria: "Plantão Semanal SIMP",
            descricao: `Manut: ${r.manutencao || "—"} | SD: ${r.service_desk || "—"} | Infra: ${r.infraestrutura || "—"} | Dev: ${r.desenvolvimento || "—"}`,
          },
        });
      }
    }

    if (state.showFerias) {
      for (const r of ferias) {
        if (!r.data_inicio_iso) continue;
        list.push({
          title: `🏖️ ${r.membro || "Férias"} (${r.status || "Férias"})`,
          start: r.data_inicio_iso,
          end: r.data_fim_iso ? addOneDayIso(r.data_fim_iso) : undefined,
          allDay: true,
          backgroundColor: r.cor_hex || "#10b981",
          borderColor: r.cor_hex || "#059669",
          extendedProps: { categoria: "Férias / Recesso", descricao: `${r.membro || ""} — ${r.periodo_bruto || ""}` },
        });
      }
    }

    if (state.showViagens) {
      for (const r of viagens) {
        if (!r.saida_iso) continue;
        list.push({
          title: `✈️ ${r.localidade || "Viagem"} — ${r.quem_foi || ""}`,
          start: r.saida_iso,
          end: r.retorno_iso ? addOneDayIso(r.retorno_iso) : undefined,
          allDay: true,
          backgroundColor: "#0284c7",
          borderColor: "#0369a1",
          extendedProps: { categoria: "Viagem", descricao: `${r.quem_foi || ""} → ${r.localidade || ""} (${r.chamado || "sem chamado"})` },
        });
      }
    }

    if (state.showEventos) {
      for (const r of eventosManuais) {
        if (!r.data_inicio) continue;
        list.push({
          title: `📌 ${r.titulo || "Evento"}`,
          start: r.data_inicio,
          end: r.data_fim || undefined,
          backgroundColor: "#ef4444",
          borderColor: "#dc2626",
          extendedProps: { categoria: "Evento Manual", descricao: `${r.descricao || ""} (Autor: ${r.autor || "Bancada STI"})`, _eventoId: r.id },
        });
      }
    }

    if (!q) return list;
    return list.filter((ev) => `${ev.title} ${ev.extendedProps?.categoria || ""} ${ev.extendedProps?.descricao || ""}`.toLowerCase().includes(q));
  }

  function openNewEventoModal() {
    if (!ctx.openModal) return;
    const today = new Date().toISOString().slice(0, 10);
    const modalBody = ctx.openModal({
      title: "➕ Novo Evento Manual",
      html: `
        <form id="modal-new-ev-form" style="display:grid;gap:10px;">
          <div>
            <label class="field-label">Título *</label>
            <input name="titulo" class="input" placeholder="Ex: Reunião de Planejamento STI" required />
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div>
              <label class="field-label">Data/Hora Início *</label>
              <input name="data_inicio" class="input" type="datetime-local" value="${today}T08:00" required />
            </div>
            <div>
              <label class="field-label">Data/Hora Fim</label>
              <input name="data_fim" class="input" type="datetime-local" value="${today}T17:00" />
            </div>
          </div>
          <div>
            <label class="field-label">Autor</label>
            <input name="autor" class="input" value="Bancada STI" />
          </div>
          <div>
            <label class="field-label">Descrição</label>
            <textarea name="descricao" class="input" rows="3" placeholder="Detalhes do evento..."></textarea>
          </div>
          <div style="display:flex;align-items:center;gap:8px;">
            <span id="modal-ev-msg" class="muted" style="font-size:0.8rem;margin-right:auto;"></span>
            <button type="submit" class="btn btn-primary">💾 Salvar Evento</button>
          </div>
        </form>
      `,
    });

    const form = modalBody.querySelector("#modal-new-ev-form");
    const msgEl = modalBody.querySelector("#modal-ev-msg");
    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(form);
      msgEl.textContent = "Salvando...";
      try {
        await apiFetch("/api/v1/eventos", {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
          body: Object.fromEntries(fd.entries()),
        });
        await fetchAll();
        ctx.closeModal?.();
        renderAll();
      } catch (err) {
        msgEl.textContent = `Erro: ${err.message}`;
      }
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">📅 Calendário Geral</div>
      <button id="sb-cg-new" class="btn btn-primary" type="button">➕ Novo Evento Manual</button>
      <button id="sb-cg-ics" class="btn" type="button">📥 Baixar Calendário (.ics)</button>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Categorias Visíveis</div>
      <div style="display:flex;flex-direction:column;gap:5px;font-size:0.78rem;">
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-cg-mat" ${state.showMatutino ? "checked" : ""} /> ☀️ Plantão Matutino</label>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-cg-sem" ${state.showSemanal ? "checked" : ""} /> 🌙 Plantão Semanal</label>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-cg-fer" ${state.showFerias ? "checked" : ""} /> 🏖️ Férias &amp; Recessos</label>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-cg-via" ${state.showViagens ? "checked" : ""} /> ✈️ Viagens</label>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-cg-evt" ${state.showEventos ? "checked" : ""} /> 📌 Eventos Manuais</label>
      </div>

      <div style="padding-top:6px;border-top:1px solid var(--card-border);">
        <label style="display:flex;align-items:center;gap:6px;font-size:0.78rem;cursor:pointer;">
          <input type="checkbox" id="sb-cg-bancada" ${state.bancadaOnly ? "checked" : ""} /> 🟢 Plantões: Apenas Bancada
        </label>
      </div>

      <div>
        <label class="field-label" for="sb-cg-search">🔎 Busca rápida</label>
        <input id="sb-cg-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Filtrar eventos..." />
      </div>
    `);

    sb.querySelector("#sb-cg-new")?.addEventListener("click", () => openNewEventoModal());
    sb.querySelector("#sb-cg-ics")?.addEventListener("click", async () => {
      const btn = sb.querySelector("#sb-cg-ics");
      const events = buildUnifiedEvents();
      btn.disabled = true;
      try {
        const res = await fetch("/api/v1/calendario/ics", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          credentials: "same-origin",
          body: JSON.stringify({ events }),
        });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const blob = await res.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `calendario_bancada_sti_${new Date().toISOString().slice(0, 10).replace(/-/g, "")}.ics`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      } catch (err) {
        window.alert(`Erro ao gerar .ics: ${err.message}`);
      } finally {
        btn.disabled = false;
      }
    });

    const bindCb = (sel, key) => {
      sb.querySelector(sel)?.addEventListener("change", (e) => {
        state[key] = e.target.checked;
        renderAll();
      });
    };
    bindCb("#sb-cg-mat", "showMatutino");
    bindCb("#sb-cg-sem", "showSemanal");
    bindCb("#sb-cg-fer", "showFerias");
    bindCb("#sb-cg-via", "showViagens");
    bindCb("#sb-cg-evt", "showEventos");
    bindCb("#sb-cg-bancada", "bancadaOnly");

    sb.querySelector("#sb-cg-search")?.addEventListener("input", (e) => {
      state.search = e.target.value;
      renderAll();
    });
  }

  function renderAll() {
    const unified = buildUnifiedEvents();

    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "Total no Calendário", value: unified.length, sub: "Eventos visíveis com filtros atuais" },
      { label: "Plantões", value: matutino.length + semanal.length, color: "#e67e22", sub: `${matutino.length} mat. • ${semanal.length} sem.` },
      { label: "Férias & Recessos", value: ferias.length, color: "#10b981", sub: "Base completa" },
      { label: "Viagens", value: viagens.length, color: "#0284c7", sub: "Histórico completo" },
      { label: "Eventos Manuais", value: eventosManuais.length, color: "#ef4444", sub: "Criados no sistema" },
    ]);

    [tabCalBtn, tabEvBtn].forEach((b) => b.classList.toggle("btn-primary", b.dataset.cgtab === state.activeTab));
    tabEvBtn.textContent = `📌 Eventos Manuais (${eventosManuais.length})`;

    if (state.activeTab === "calendario") {
      bodyEl.innerHTML = `<div id="cg-cal-mount"></div>`;
      mountCalendar(bodyEl.querySelector("#cg-cal-mount"), {
        events: unified,
        legend: [
          { label: "☀️ Matutino", color: "#e67e22" },
          { label: "🌙 Semanal", color: "#8e44ad" },
          { label: "🏖️ Férias", color: "#10b981" },
          { label: "✈️ Viagens", color: "#0284c7" },
          { label: "📌 Eventos Manuais", color: "#ef4444" },
        ],
        onEventClick: (ev) => {
          if (!ctx.openModal) return;
          const props = ev.extendedProps || {};
          ctx.openModal({
            title: ev.title || "Detalhes do Evento",
            html: `
              <div class="card" style="padding:12px;display:grid;gap:8px;font-size:0.84rem;">
                <div><span class="muted">Categoria:</span> <strong>${escapeHtml(props.categoria || "—")}</strong></div>
                <div><span class="muted">Início:</span> <span class="mono">${escapeHtml(ev.start || "—")}</span></div>
                ${ev.end ? `<div><span class="muted">Término:</span> <span class="mono">${escapeHtml(ev.end)}</span></div>` : ""}
                <div><span class="muted">Detalhes:</span><br/>${escapeHtml(props.descricao || "—")}</div>
              </div>
            `,
          });
        },
      });
    } else {
      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">📌 Eventos Manuais (${eventosManuais.length})</h2>
          <button id="cg-new-ev-inline" class="btn btn-primary" type="button">➕ Novo Evento</button>
        </div>
        <div id="cg-ev-tbl"></div>
      `;
      bodyEl.querySelector("#cg-new-ev-inline").addEventListener("click", () => openNewEventoModal());
      const tblMount = bodyEl.querySelector("#cg-ev-tbl");
      mountPaginatedTable(tblMount, {
        rows: eventosManuais,
        emptyMessage: "Nenhum evento manual cadastrado.",
        pageSize: 25,
        columns: [
          { label: "Título", render: (r) => `<td><strong>${escapeHtml(r.titulo || "—")}</strong></td>` },
          { label: "Início", render: (r) => `<td class="mono">${escapeHtml(r.data_inicio || "—")}</td>` },
          { label: "Fim", render: (r) => `<td class="mono">${escapeHtml(r.data_fim || "—")}</td>` },
          { label: "Autor", render: (r) => `<td>${escapeHtml(r.autor || "—")}</td>` },
          { label: "Descrição", render: (r) => `<td class="muted" style="font-size:0.78rem;">${escapeHtml(r.descricao || "—")}</td>` },
          {
            label: "Ação",
            render: (r) => `<td><button type="button" class="btn btn-sm btn-danger" data-del-ev="${escapeHtml(r.id)}">🗑️ Excluir</button></td>`,
          },
        ],
      });
      tblMount.addEventListener("click", async (e) => {
        const btn = e.target.closest("button[data-del-ev]");
        if (!btn) return;
        const id = btn.dataset.delEv;
        if (!window.confirm("Excluir este evento manual?")) return;
        try {
          await apiFetch(`/api/v1/eventos/${encodeURIComponent(id)}`, {
            method: "DELETE",
            requireOnline: true,
            offlineCache: false,
          });
          await fetchAll();
          renderAll();
        } catch (err) {
          window.alert(`Erro ao excluir: ${err.message}`);
        }
      });
    }
  }

  [tabCalBtn, tabEvBtn].forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.cgtab;
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
