/**
 * View de Cache Somente Leitura: OXE / SCCM / Impressoras.
 * Exibe snapshots do PostgreSQL/IndexedDB offline; atualizações ativas
 * (LDAP/WMI/scrapers) só executam quando online.
 */

import { apiFetch } from "../api.js";
import { escapeHtml } from "../format.js";

export async function renderInfraCache(container) {
  container.innerHTML = `<div class="card muted">Carregando snapshots de infraestrutura...</div>`;

  const [oxeRes, sccmRes, impRes] = await Promise.allSettled([
    apiFetch("/api/v1/oxe?limit=2000"),
    apiFetch("/api/v1/sccm?limit=200"),
    apiFetch("/api/v1/impressoras"),
  ]);

  const oxe = oxeRes.status === "fulfilled" ? (oxeRes.value.data?.items || []) : [];
  const sccm = sccmRes.status === "fulfilled" ? (sccmRes.value.data?.items || []) : [];
  const imps = impRes.status === "fulfilled" ? (impRes.value.data?.items || []) : [];

  container.innerHTML = `
    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Central OXE (Ramais)</div>
        <div class="kpi-value">${oxe.length}</div>
        <div class="kpi-sub">Somente leitura offline</div>
      </div>
      <div class="card">
        <div class="kpi-label">SCCM (Estações em Cache)</div>
        <div class="kpi-value">${sccm.length}</div>
        <div class="kpi-sub">Snapshot do último sync</div>
      </div>
      <div class="card">
        <div class="kpi-label">Impressoras (PaperCut)</div>
        <div class="kpi-value">${imps.length}</div>
        <div class="kpi-sub">Cache local IndexedDB</div>
      </div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Central Telefônica OXE</h2>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>Ramal</th><th>Nome</th><th>Localidade</th><th>Setor</th><th>IP</th></tr></thead>
          <tbody>
            ${oxe.length
              ? oxe.slice(0, 50).map((r) => `<tr><td class="mono"><strong>${escapeHtml(r.ramal || "—")}</strong></td><td>${escapeHtml(r.nome || "—")}</td><td>${escapeHtml(r.localidade || "—")}</td><td>${escapeHtml(r.setor || "—")}</td><td class="mono">${escapeHtml(r.ip || "—")}</td></tr>`).join("")
              : `<tr><td colspan="5" class="muted">Sem dados em cache. Clique em <strong>Sincronizar Cache</strong>.</td></tr>`}
          </tbody>
        </table>
      </div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Estações SCCM (Cache)</h2>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>Hostname</th><th>Último Usuário</th><th>IP</th><th>Modelo</th><th>SO</th></tr></thead>
          <tbody>
            ${sccm.length
              ? sccm.slice(0, 50).map((d) => `<tr><td class="mono"><strong>${escapeHtml(d.name || "—")}</strong></td><td>${escapeHtml(d.last_logon_user || "—")}</td><td class="mono">${escapeHtml(d.ip_addresses || "—")}</td><td>${escapeHtml(d.model || "—")}</td><td>${escapeHtml(d.operating_system || "—")}</td></tr>`).join("")
              : `<tr><td colspan="5" class="muted">Sem dados SCCM em cache.</td></tr>`}
          </tbody>
        </table>
      </div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Impressoras</h2>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>Nome</th><th>Modelo</th><th>Localização</th><th>IP</th><th>Status</th><th>Páginas</th></tr></thead>
          <tbody>
            ${imps.length
              ? imps.slice(0, 50).map((p) => `<tr><td class="mono"><strong>${escapeHtml(p.nome || "—")}</strong></td><td>${escapeHtml(p.modelo || "—")}</td><td>${escapeHtml(p.localizacao || "—")}</td><td class="mono">${escapeHtml(p.ip_host || "—")}</td><td><span class="nav-badge">${escapeHtml(p.status || "—")}</span></td><td class="mono">${escapeHtml(p.total_paginas ?? "—")}</td></tr>`).join("")
              : `<tr><td colspan="6" class="muted">Sem impressoras em cache.</td></tr>`}
          </tbody>
        </table>
      </div>
    </section>
  `;
}
