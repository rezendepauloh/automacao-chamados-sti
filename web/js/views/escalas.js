/**
 * View Fase 2: Calendário & Escalas (Plantões, Férias, Viagens e Eventos).
 * Leitura offline-first via IndexedDB com alternância instantânea por abas.
 */

import { apiFetch } from "../api.js";
import { escapeHtml } from "../format.js";

function renderGenericTable(rows, emptyMessage) {
  if (!Array.isArray(rows) || !rows.length) {
    return `<p class="muted" style="margin:0;">${escapeHtml(emptyMessage)}</p>`;
  }
  const cols = Object.keys(rows[0]);
  return `
    <div class="table-wrap">
      <table class="data-table">
        <thead>
          <tr>${cols.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr>
        </thead>
        <tbody>
          ${rows
            .slice(0, 100)
            .map(
              (row) =>
                `<tr>${cols.map((c) => `<td>${escapeHtml(row[c] ?? "—")}</td>`).join("")}</tr>`
            )
            .join("")}
        </tbody>
      </table>
    </div>
  `;
}

export async function renderEscalas(container) {
  container.innerHTML = `<div class="card muted">Carregando escalas e calendário...</div>`;

  const [plRes, feRes, viRes, evRes] = await Promise.allSettled([
    apiFetch("/api/v1/plantoes?limit=500"),
    apiFetch("/api/v1/ferias?limit=500"),
    apiFetch("/api/v1/viagens?limit=500"),
    apiFetch("/api/v1/eventos?limit=500"),
  ]);

  const plantoesMat = plRes.status === "fulfilled" ? (plRes.value.data?.matutino || []) : [];
  const plantoesSem = plRes.status === "fulfilled" ? (plRes.value.data?.semanal || []) : [];
  const ferias = feRes.status === "fulfilled" ? (feRes.value.data?.items || []) : [];
  const viagens = viRes.status === "fulfilled" ? (viRes.value.data?.items || []) : [];
  const eventos = evRes.status === "fulfilled" ? (evRes.value.data?.items || []) : [];

  let activeTab = "plantoes";

  container.innerHTML = `
    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Plantões</div>
        <div class="kpi-value">${plantoesMat.length + plantoesSem.length}</div>
        <div class="kpi-sub">${plantoesMat.length} matutino • ${plantoesSem.length} semanal</div>
      </div>
      <div class="card">
        <div class="kpi-label">Férias</div>
        <div class="kpi-value">${ferias.length}</div>
        <div class="kpi-sub">Cache offline disponível</div>
      </div>
      <div class="card">
        <div class="kpi-label">Viagens</div>
        <div class="kpi-value">${viagens.length}</div>
        <div class="kpi-sub">Cache offline disponível</div>
      </div>
      <div class="card">
        <div class="kpi-label">Eventos Manuais</div>
        <div class="kpi-value">${eventos.length}</div>
        <div class="kpi-sub">Calendário unificado</div>
      </div>
    </section>

    <section class="card">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-subtab="plantoes">Plantões</button>
        <button class="btn" data-subtab="ferias">Férias</button>
        <button class="btn" data-subtab="viagens">Viagens</button>
        <button class="btn" data-subtab="eventos">Eventos</button>
      </div>
    </section>

    <section class="card" id="esc-content"></section>
  `;

  const contentEl = container.querySelector("#esc-content");
  const tabBtns = container.querySelectorAll("button[data-subtab]");

  function renderSubtab() {
    tabBtns.forEach((btn) => {
      btn.classList.toggle("btn-primary", btn.dataset.subtab === activeTab);
    });
    if (activeTab === "plantoes") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Plantão Matutino</h2>
        ${renderGenericTable(plantoesMat, "Nenhum registro de plantão matutino em cache.")}
        <h2 class="section-title" style="margin-top:20px;">Plantão Semanal</h2>
        ${renderGenericTable(plantoesSem, "Nenhum registro de plantão semanal em cache.")}
      `;
    } else if (activeTab === "ferias") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Férias da Bancada</h2>
        ${renderGenericTable(ferias, "Nenhum registro de férias em cache.")}
      `;
    } else if (activeTab === "viagens") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Viagens</h2>
        ${renderGenericTable(viagens, "Nenhum registro de viagem em cache.")}
      `;
    } else {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Eventos do Calendário</h2>
        ${renderGenericTable(eventos, "Nenhum evento manual em cache.")}
      `;
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      activeTab = btn.dataset.subtab;
      renderSubtab();
    });
  });

  renderSubtab();
}
