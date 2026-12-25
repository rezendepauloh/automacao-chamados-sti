/**
 * View de Cache Somente Leitura: OXE / SCCM / Impressoras.
 * Exibe snapshots do PostgreSQL/IndexedDB offline com paginação completa nas tabelas.
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml } from "../format.js";

export async function renderInfraCache(container) {
  container.innerHTML = `<div class="card muted">Carregando snapshots de infraestrutura...</div>`;

  const [oxeRes, sccmRes, impRes] = await Promise.allSettled([
    apiFetch("/api/v1/oxe?limit=2000"),
    apiFetch("/api/v1/sccm?limit=1000"),
    apiFetch("/api/v1/impressoras"),
  ]);

  const oxe = oxeRes.status === "fulfilled" ? (oxeRes.value.data?.items || []) : [];
  const sccm = sccmRes.status === "fulfilled" ? (sccmRes.value.data?.items || []) : [];
  const imps = impRes.status === "fulfilled" ? (impRes.value.data?.items || []) : [];

  container.innerHTML = `
    ${buildKpiGridHtml([
      { label: "Central OXE (Ramais)", value: oxe.length, sub: "Somente leitura offline" },
      { label: "SCCM (Estações em Cache)", value: sccm.length, sub: "Snapshot do último sync" },
      { label: "Impressoras (PaperCut)", value: imps.length, sub: "Cache local IndexedDB" },
    ])}

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Central Telefônica OXE</h2>
        <span class="nav-badge">${oxe.length} registros</span>
      </div>
      <div id="infra-oxe-table"></div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Estações SCCM (Cache)</h2>
        <span class="nav-badge">${sccm.length} registros</span>
      </div>
      <div id="infra-sccm-table"></div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Impressoras</h2>
        <span class="nav-badge">${imps.length} registros</span>
      </div>
      <div id="infra-imp-table"></div>
    </section>
  `;

  mountPaginatedTable(container.querySelector("#infra-oxe-table"), {
    rows: oxe,
    emptyMessage: "Sem dados em cache. Clique em Sincronizar Cache.",
    pageSize: 25,
    columns: [
      { label: "Ramal", render: (r) => `<td class="mono"><strong>${escapeHtml(r.ramal || "—")}</strong></td>` },
      { label: "Nome", render: (r) => `<td>${escapeHtml(r.nome || "—")}</td>` },
      { label: "Localidade", render: (r) => `<td>${escapeHtml(r.localidade || "—")}</td>` },
      { label: "Setor", render: (r) => `<td>${escapeHtml(r.setor || "—")}</td>` },
      { label: "IP", render: (r) => `<td class="mono">${escapeHtml(r.ip || "—")}</td>` },
    ],
  });

  mountPaginatedTable(container.querySelector("#infra-sccm-table"), {
    rows: sccm,
    emptyMessage: "Sem dados SCCM em cache.",
    pageSize: 25,
    columns: [
      { label: "Hostname", render: (d) => `<td class="mono"><strong>${escapeHtml(d.name || "—")}</strong></td>` },
      { label: "Último Usuário", render: (d) => `<td>${escapeHtml(d.last_logon_user || "—")}</td>` },
      { label: "IP", render: (d) => `<td class="mono">${escapeHtml(d.ip_addresses || "—")}</td>` },
      { label: "Modelo", render: (d) => `<td>${escapeHtml(d.model || "—")}</td>` },
      { label: "SO", render: (d) => `<td>${escapeHtml(d.operating_system || "—")}</td>` },
    ],
  });

  mountPaginatedTable(container.querySelector("#infra-imp-table"), {
    rows: imps,
    emptyMessage: "Sem impressoras em cache.",
    pageSize: 25,
    columns: [
      { label: "Nome", render: (p) => `<td class="mono"><strong>${escapeHtml(p.nome || "—")}</strong></td>` },
      { label: "Modelo", render: (p) => `<td>${escapeHtml(p.modelo || "—")}</td>` },
      { label: "Localização", render: (p) => `<td>${escapeHtml(p.localizacao || "—")}</td>` },
      { label: "IP", render: (p) => `<td class="mono">${escapeHtml(p.ip_host || "—")}</td>` },
      { label: "Status", render: (p) => `<td><span class="nav-badge">${escapeHtml(p.status || "—")}</span></td>` },
      { label: "Páginas", render: (p) => `<td class="mono">${escapeHtml(p.total_paginas ?? "—")}</td>` },
    ],
  });
}
