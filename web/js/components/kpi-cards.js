/**
 * Componente reutilizável de Cards de KPI — Sistema Bancada STI PWA.
 * Uso:
 *   // 1) Como HTML inline em templates:
 *   buildKpiGridHtml([
 *     { label: "Total", value: 120, sub: "Atualizado agora" },
 *     { label: "Abertos", value: 15, color: "var(--warning-color)", sub: "Em atendimento" },
 *   ])
 *
 *   // 2) Montado e atualizável dinamicamente em um container:
 *   const kpis = renderKpiCards(mountEl, items);
 *   kpis.update(novosItems);
 */

import { escapeHtml } from "../format.js";

/**
 * Gera o HTML de uma grade de KPIs (`<section class="kpi-grid">`).
 * @param {Array<{
 *   label: string,
 *   icon?: string,
 *   value?: string|number,
 *   valueHtml?: string,
 *   sub?: string,
 *   color?: string,
 *   mono?: boolean,
 *   compact?: boolean,
 *   valueId?: string,
 *   subId?: string,
 * }>} items
 */
export function buildKpiGridHtml(items = []) {
  const cards = (Array.isArray(items) ? items : [])
    .map((item) => {
      const prefix = item.icon ? `${escapeHtml(item.icon)} ` : "";
      const valClasses = [item.compact ? "kpi-value-compact" : "kpi-value", item.mono ? "mono" : ""]
        .filter(Boolean)
        .join(" ");
      const valStyle = item.color ? ` style="color:${item.color};"` : "";
      const valIdAttr = item.valueId ? ` id="${escapeHtml(item.valueId)}"` : "";
      const subIdAttr = item.subId ? ` id="${escapeHtml(item.subId)}"` : "";
      const valueContent =
        item.valueHtml !== undefined ? item.valueHtml : escapeHtml(item.value ?? "—");
      const subHtml =
        item.sub !== undefined
          ? `<div class="kpi-sub"${subIdAttr}>${escapeHtml(item.sub)}</div>`
          : "";

      return `
        <div class="card kpi-card">
          <div class="kpi-label">${prefix}${escapeHtml(item.label || "")}</div>
          <div class="${valClasses}"${valIdAttr}${valStyle}>${valueContent}</div>
          ${subHtml}
        </div>
      `;
    })
    .join("");

  return `<section class="kpi-grid">${cards}</section>`;
}

/**
 * Renderiza cards de KPI dentro de `targetEl` e retorna `{ update(nextItems) }`.
 * @param {HTMLElement} targetEl
 * @param {Array<object>} items
 */
export function renderKpiCards(targetEl, items = []) {
  const render = (list) => {
    if (!targetEl) return;
    targetEl.innerHTML = buildKpiGridHtml(list);
  };
  render(items);
  return { update: render };
}
