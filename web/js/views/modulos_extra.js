/**
 * View dos módulos complementares (Mapas, Portarias, Fiscalização,
 * Active Directory cache, Scripts de Automação e Configurações).
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";

const MODE_LABELS = {
  cache_only: "Cache offline (leitura)",
  online_for_sync: "Cache offline / sync online",
  online_only: "Exige backend online",
};

export async function renderModulosExtra(container) {
  container.innerHTML = `<div class="card muted">Carregando módulos complementares...</div>`;

  const [resumoRes, portRes] = await Promise.allSettled([
    apiFetch("/api/v1/modulos/resumo"),
    apiFetch("/api/v1/portarias?limit=200"),
  ]);

  const resumo = resumoRes.status === "fulfilled" ? (resumoRes.value.data || {}) : {};
  const portarias = portRes.status === "fulfilled" ? (portRes.value.data?.items || []) : [];

  const cards = [
    { key: "mapas", icon: "📍", title: "Mapa & Localização" },
    { key: "fiscalizacao", icon: "📜", title: "Fiscalização de Contratos" },
    { key: "active_directory", icon: "🌳", title: "Active Directory (AD)" },
    { key: "scripts_automacao", icon: "⚡", title: "Scripts de Automação" },
    { key: "configuracoes", icon: "⚙️", title: "Configurações" },
  ];

  container.innerHTML = `
    ${buildKpiGridHtml(
      cards.map((c) => {
        const info = resumo[c.key] || {};
        return {
          icon: c.icon,
          label: c.title,
          value: MODE_LABELS[info.status] || "Online / Cache",
          sub: info.descricao || "Integrado ao shell PWA.",
          compact: true,
        };
      })
    )}

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">📜 Portarias da Bancada</h2>
        <span class="nav-badge">${portarias.length} registros</span>
      </div>
      <div id="mod-portarias-tbl"></div>
    </section>
  `;

  mountPaginatedTable(container.querySelector("#mod-portarias-tbl"), {
    rows: portarias,
    emptyMessage: "Nenhuma portaria em cache no momento.",
    pageSize: 25,
  });
}
