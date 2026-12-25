/**
 * View Fase 2: Calendário & Escalas (Plantões, Férias, Viagens e Eventos).
 * Leitura offline-first via IndexedDB com alternância instantânea por abas e paginação.
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";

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
    ${buildKpiGridHtml([
      {
        label: "Plantões",
        value: plantoesMat.length + plantoesSem.length,
        sub: `${plantoesMat.length} matutino • ${plantoesSem.length} semanal`,
      },
      { label: "Férias", value: ferias.length, sub: "Cache offline disponível" },
      { label: "Viagens", value: viagens.length, sub: "Cache offline disponível" },
      { label: "Eventos Manuais", value: eventos.length, sub: "Calendário unificado" },
    ])}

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
        <div id="esc-mat-tbl"></div>
        <h2 class="section-title" style="margin-top:20px;">Plantão Semanal</h2>
        <div id="esc-sem-tbl"></div>
      `;
      mountPaginatedTable(contentEl.querySelector("#esc-mat-tbl"), {
        rows: plantoesMat,
        emptyMessage: "Nenhum registro de plantão matutino em cache.",
        pageSize: 25,
      });
      mountPaginatedTable(contentEl.querySelector("#esc-sem-tbl"), {
        rows: plantoesSem,
        emptyMessage: "Nenhum registro de plantão semanal em cache.",
        pageSize: 25,
      });
    } else if (activeTab === "ferias") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Férias da Bancada</h2>
        <div id="esc-single-tbl"></div>
      `;
      mountPaginatedTable(contentEl.querySelector("#esc-single-tbl"), {
        rows: ferias,
        emptyMessage: "Nenhum registro de férias em cache.",
        pageSize: 25,
      });
    } else if (activeTab === "viagens") {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Viagens</h2>
        <div id="esc-single-tbl"></div>
      `;
      mountPaginatedTable(contentEl.querySelector("#esc-single-tbl"), {
        rows: viagens,
        emptyMessage: "Nenhum registro de viagem em cache.",
        pageSize: 25,
      });
    } else {
      contentEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">Eventos do Calendário</h2>
        <div id="esc-single-tbl"></div>
      `;
      mountPaginatedTable(contentEl.querySelector("#esc-single-tbl"), {
        rows: eventos,
        emptyMessage: "Nenhum evento manual em cache.",
        pageSize: 25,
      });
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
