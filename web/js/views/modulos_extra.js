/**
 * View dos módulos complementares (Mapas, Portarias, Fiscalização,
 * Active Directory cache, Scripts de Automação e Configurações).
 */

import { apiFetch } from "../api.js";
import { escapeHtml } from "../format.js";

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
    <section class="kpi-grid">
      ${cards
        .map((c) => {
          const info = resumo[c.key] || {};
          const mode = MODE_LABELS[info.status] || "Online / Cache";
          return `
            <div class="card">
              <div class="kpi-label">${c.icon} ${escapeHtml(c.title)}</div>
              <div style="font-size:0.95rem;font-weight:600;margin:6px 0;">${escapeHtml(mode)}</div>
              <div class="kpi-sub">${escapeHtml(info.descricao || "Integrado ao shell PWA.")}</div>
            </div>
          `;
        })
        .join("")}
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">📜 Portarias da Bancada</h2>
        <span class="nav-badge">${portarias.length} registros</span>
      </div>
      ${
        portarias.length
          ? `<div class="table-wrap"><table class="data-table"><thead><tr>${Object.keys(portarias[0]).map((k) => `<th>${escapeHtml(k)}</th>`).join("")}</tr></thead><tbody>${portarias.slice(0, 50).map((r) => `<tr>${Object.keys(portarias[0]).map((k) => `<td>${escapeHtml(r[k] ?? "—")}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`
          : `<p class="muted" style="margin:0;">Nenhuma portaria em cache no momento.</p>`
      }
    </section>
  `;
}
