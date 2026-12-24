/**
 * View Fase 3: Operações (Doação & Redistribuição, Garantia e Notificações).
 * Snapshots offline-first via IndexedDB com alternância instantânea por abas.
 */

import { apiFetch } from "../api.js";
import { escapeHtml } from "../format.js";

function renderTable(rows, emptyMessage) {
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

export async function renderOperacoes(container) {
  container.innerHTML = `<div class="card muted">Carregando módulos operacionais...</div>`;

  const [doaRes, garRes, notRes] = await Promise.allSettled([
    apiFetch("/api/v1/doacoes?limit=500"),
    apiFetch("/api/v1/garantia?limit=500"),
    apiFetch("/api/v1/notificacoes?limit=200"),
  ]);

  const equipamentos = doaRes.status === "fulfilled" ? (doaRes.value.data?.equipamentos || []) : [];
  const entregasDmp = doaRes.status === "fulfilled" ? (doaRes.value.data?.entregas_dmp || []) : [];
  const garContratos = garRes.status === "fulfilled" ? (garRes.value.data?.contratos || []) : [];
  const garChamados = garRes.status === "fulfilled" ? (garRes.value.data?.chamados || []) : [];
  const garAgend = garRes.status === "fulfilled" ? (garRes.value.data?.agendamentos || []) : [];
  const notificacoes = notRes.status === "fulfilled" ? (notRes.value.data?.items || []) : [];

  let activeTab = "doacoes";

  container.innerHTML = `
    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Doação &amp; Redistribuição</div>
        <div class="kpi-value">${equipamentos.length + entregasDmp.length}</div>
        <div class="kpi-sub">${equipamentos.length} equipamentos • ${entregasDmp.length} entregas DMP</div>
      </div>
      <div class="card">
        <div class="kpi-label">Controle de Garantia</div>
        <div class="kpi-value">${garContratos.length + garChamados.length + garAgend.length}</div>
        <div class="kpi-sub">${garContratos.length} contratos • ${garChamados.length} chamados</div>
      </div>
      <div class="card">
        <div class="kpi-label">Notificações</div>
        <div class="kpi-value">${notificacoes.length}</div>
        <div class="kpi-sub">Cache offline disponível</div>
      </div>
    </section>

    <section class="card">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-optab="doacoes">🖥️ Doações &amp; DMP</button>
        <button class="btn" data-optab="garantia">🛡️ Garantia</button>
        <button class="btn" data-optab="notificacoes">🔔 Notificações</button>
      </div>
    </section>

    <section class="card" id="op-content"></section>
  `;

  const contentEl = container.querySelector("#op-content");
  const tabBtns = container.querySelectorAll("button[data-optab]");

  function renderSubtab() {
    tabBtns.forEach((btn) => {
      btn.classList.toggle("btn-primary", btn.dataset.optab === activeTab);
    });
    if (activeTab === "doacoes") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Equipamentos Doados / Redistribuídos</h2>
        ${renderTable(equipamentos, "Nenhum equipamento em cache.")}
        <h2 class="section-title" style="margin-top:20px;">Entregas DMP</h2>
        ${renderTable(entregasDmp, "Nenhuma entrega DMP em cache.")}
      `;
    } else if (activeTab === "garantia") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Contratos de Garantia</h2>
        ${renderTable(garContratos, "Nenhum contrato em cache.")}
        <h2 class="section-title" style="margin-top:20px;">Chamados de Garantia</h2>
        ${renderTable(garChamados, "Nenhum chamado de garantia em cache.")}
        <h2 class="section-title" style="margin-top:20px;">Agendamentos de Garantia</h2>
        ${renderTable(garAgend, "Nenhum agendamento em cache.")}
      `;
    } else {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Central de Notificações</h2>
        ${renderTable(notificacoes, "Nenhuma notificação em cache.")}
      `;
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      activeTab = btn.dataset.optab;
      renderSubtab();
    });
  });

  renderSubtab();
}
