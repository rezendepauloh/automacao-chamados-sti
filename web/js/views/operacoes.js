/**
 * View Fase 3: Operações (Doação & Redistribuição, Garantia e Notificações).
 * Snapshots offline-first via IndexedDB com alternância instantânea por abas e paginação.
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";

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
    ${buildKpiGridHtml([
      {
        label: "Doação & Redistribuição",
        value: equipamentos.length + entregasDmp.length,
        sub: `${equipamentos.length} equipamentos • ${entregasDmp.length} entregas DMP`,
      },
      {
        label: "Controle de Garantia",
        value: garContratos.length + garChamados.length + garAgend.length,
        sub: `${garContratos.length} contratos • ${garChamados.length} chamados`,
      },
      { label: "Notificações", value: notificacoes.length, sub: "Cache offline disponível" },
    ])}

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
        <div id="op-eq-tbl"></div>
        <h2 class="section-title" style="margin-top:20px;">Entregas DMP</h2>
        <div id="op-dmp-tbl"></div>
      `;
      mountPaginatedTable(contentEl.querySelector("#op-eq-tbl"), {
        rows: equipamentos,
        emptyMessage: "Nenhum equipamento em cache.",
        pageSize: 25,
      });
      mountPaginatedTable(contentEl.querySelector("#op-dmp-tbl"), {
        rows: entregasDmp,
        emptyMessage: "Nenhuma entrega DMP em cache.",
        pageSize: 25,
      });
    } else if (activeTab === "garantia") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Contratos de Garantia</h2>
        <div id="op-gc-tbl"></div>
        <h2 class="section-title" style="margin-top:20px;">Chamados de Garantia</h2>
        <div id="op-gch-tbl"></div>
        <h2 class="section-title" style="margin-top:20px;">Agendamentos de Garantia</h2>
        <div id="op-ga-tbl"></div>
      `;
      mountPaginatedTable(contentEl.querySelector("#op-gc-tbl"), {
        rows: garContratos,
        emptyMessage: "Nenhum contrato em cache.",
        pageSize: 25,
      });
      mountPaginatedTable(contentEl.querySelector("#op-gch-tbl"), {
        rows: garChamados,
        emptyMessage: "Nenhum chamado de garantia em cache.",
        pageSize: 25,
      });
      mountPaginatedTable(contentEl.querySelector("#op-ga-tbl"), {
        rows: garAgend,
        emptyMessage: "Nenhum agendamento em cache.",
        pageSize: 25,
      });
    } else {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Central de Notificações</h2>
        <div id="op-not-tbl"></div>
      `;
      mountPaginatedTable(contentEl.querySelector("#op-not-tbl"), {
        rows: notificacoes,
        emptyMessage: "Nenhuma notificação em cache.",
        pageSize: 25,
      });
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
