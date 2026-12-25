/**
 * Componente reutilizável de paginação para tabelas — Sistema Bancada STI PWA.
 * Exibe no rodapé da tabela:
 * - Resumo ("Exibindo X–Y de Z registros")
 * - Botões: Início («), Anterior (‹), números de página com reticências, Próxima (›), Fim (»)
 * - Seletor de itens por página (ex.: 25 / 50 / 100 / 200)
 */

import { escapeHtml } from "../format.js";

function buildPageWindow(current, total, maxVisible = 7) {
  if (total <= maxVisible) {
    return Array.from({ length: total }, (_, i) => i + 1);
  }
  const pages = [];
  const half = Math.floor((maxVisible - 2) / 2);
  let start = Math.max(2, current - half);
  let end = Math.min(total - 1, current + half);

  if (current - 1 <= half) {
    end = Math.min(total - 1, maxVisible - 1);
  }
  if (total - current <= half) {
    start = Math.max(2, total - maxVisible + 2);
  }

  pages.push(1);
  if (start > 2) pages.push("…");
  for (let p = start; p <= end; p += 1) pages.push(p);
  if (end < total - 1) pages.push("…");
  pages.push(total);
  return pages;
}

/**
 * Renderiza o controle de paginação dentro de `targetEl`.
 * @param {HTMLElement} targetEl
 * @param {object} opts
 * @param {number} opts.totalItems
 * @param {number} opts.page
 * @param {number} opts.pageSize
 * @param {number[]} [opts.pageSizes=[25, 50, 100, 200]]
 * @param {(nextPage: number) => void} opts.onPageChange
 * @param {(nextSize: number) => void} opts.onPageSizeChange
 */
export function renderPagination(
  targetEl,
  {
    totalItems = 0,
    page = 1,
    pageSize = 50,
    pageSizes = [25, 50, 100, 200],
    onPageChange,
    onPageSizeChange,
  } = {}
) {
  if (!targetEl) return;

  const safeSize = Math.max(1, Number(pageSize) || 50);
  const totalPages = Math.max(1, Math.ceil(totalItems / safeSize));
  const current = Math.min(Math.max(1, Number(page) || 1), totalPages);
  const startIdx = totalItems === 0 ? 0 : (current - 1) * safeSize + 1;
  const endIdx = Math.min(totalItems, current * safeSize);

  const pageTokens = buildPageWindow(current, totalPages);

  const sizeOptions = pageSizes
    .map((sz) => `<option value="${sz}" ${sz === safeSize ? "selected" : ""}>${sz}</option>`)
    .join("");

  const buttonsHtml = pageTokens
    .map((tok) => {
      if (tok === "…") {
        return `<span class="muted" style="padding:0 4px;font-size:0.8rem;">…</span>`;
      }
      const isActive = tok === current;
      const style = isActive
        ? "padding:4px 10px;font-size:0.78rem;font-weight:700;background:#ff4b4b;border-color:#ff4b4b;color:#fff;min-width:32px;"
        : "padding:4px 10px;font-size:0.78rem;min-width:32px;";
      return `<button class="btn" type="button" data-pg="${tok}" style="${style}" ${isActive ? 'aria-current="page"' : ""}>${tok}</button>`;
    })
    .join("");

  targetEl.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;padding-top:12px;margin-top:10px;border-top:1px solid var(--card-border);font-size:0.8rem;">
      <div class="muted">
        ${totalItems ? `Exibindo <strong>${startIdx}–${endIdx}</strong> de <strong>${totalItems}</strong> registros` : "Nenhum registro para exibir"}
      </div>

      <div style="display:flex;align-items:center;gap:4px;flex-wrap:wrap;">
        <button class="btn" type="button" data-pg="1" title="Primeira página" aria-label="Primeira página" style="padding:4px 8px;font-size:0.78rem;" ${current <= 1 ? "disabled" : ""}>«</button>
        <button class="btn" type="button" data-pg="${current - 1}" title="Página anterior" aria-label="Página anterior" style="padding:4px 8px;font-size:0.78rem;" ${current <= 1 ? "disabled" : ""}>‹</button>
        ${buttonsHtml}
        <button class="btn" type="button" data-pg="${current + 1}" title="Próxima página" aria-label="Próxima página" style="padding:4px 8px;font-size:0.78rem;" ${current >= totalPages ? "disabled" : ""}>›</button>
        <button class="btn" type="button" data-pg="${totalPages}" title="Última página" aria-label="Última página" style="padding:4px 8px;font-size:0.78rem;" ${current >= totalPages ? "disabled" : ""}>»</button>
      </div>

      <div style="display:flex;align-items:center;gap:6px;">
        <span class="muted">Por página:</span>
        <select class="input" data-pg-size style="width:auto;padding:4px 8px;font-size:0.78rem;">
          ${sizeOptions}
        </select>
      </div>
    </div>
  `;

  targetEl.querySelectorAll("button[data-pg]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const next = Number(btn.dataset.pg);
      if (Number.isFinite(next) && next >= 1 && next <= totalPages && next !== current) {
        if (typeof onPageChange === "function") onPageChange(next);
      }
    });
  });

  const sel = targetEl.querySelector("select[data-pg-size]");
  if (sel) {
    sel.addEventListener("change", (e) => {
      const nextSize = Number(e.target.value) || safeSize;
      if (typeof onPageSizeChange === "function") onPageSizeChange(nextSize);
    });
  }
}

/**
 * Monta uma tabela completa com paginação no rodapé dentro de `targetEl`.
 * @param {HTMLElement} targetEl
 * @param {object} opts
 * @param {Array<object>} opts.rows
 * @param {Array<{ key?: string, label: string, render?: (row: object) => string }>} [opts.columns]
 * @param {string} [opts.emptyMessage="Nenhum registro encontrado."]
 * @param {number} [opts.pageSize=25]
 * @param {number[]} [opts.pageSizes=[25, 50, 100, 200]]
 */
export function mountPaginatedTable(
  targetEl,
  {
    rows = [],
    columns = null,
    emptyMessage = "Nenhum registro encontrado.",
    pageSize = 25,
    pageSizes = [25, 50, 100, 200],
  } = {}
) {
  if (!targetEl) return;
  const safeRows = Array.isArray(rows) ? rows : [];
  if (!safeRows.length) {
    targetEl.innerHTML = `<p class="muted" style="margin:0;">${escapeHtml(emptyMessage)}</p>`;
    return;
  }

  const cols =
    Array.isArray(columns) && columns.length
      ? columns
      : Object.keys(safeRows[0]).map((k) => ({
          key: k,
          label: k,
          render: (r) => `<td>${escapeHtml(r[k] ?? "—")}</td>`,
        }));

  let currentPage = 1;
  let currentSize = pageSize;

  targetEl.innerHTML = `
    <div class="table-wrap">
      <table class="data-table">
        <thead>
          <tr>${cols.map((c) => `<th>${escapeHtml(c.label)}</th>`).join("")}</tr>
        </thead>
        <tbody data-pt-tbody></tbody>
      </table>
    </div>
    <div data-pt-pagination></div>
  `;

  const tbody = targetEl.querySelector("[data-pt-tbody]");
  const pgEl = targetEl.querySelector("[data-pt-pagination]");

  function draw() {
    const totalPages = Math.max(1, Math.ceil(safeRows.length / currentSize));
    if (currentPage > totalPages) currentPage = totalPages;
    const start = (currentPage - 1) * currentSize;
    const slice = safeRows.slice(start, start + currentSize);

    tbody.innerHTML = slice
      .map(
        (row) =>
          `<tr>${cols
            .map((c) => (typeof c.render === "function" ? c.render(row) : `<td>${escapeHtml(row[c.key] ?? "—")}</td>`))
            .join("")}</tr>`
      )
      .join("");

    renderPagination(pgEl, {
      totalItems: safeRows.length,
      page: currentPage,
      pageSize: currentSize,
      pageSizes,
      onPageChange: (nextPage) => {
        currentPage = nextPage;
        draw();
        targetEl.querySelector(".table-wrap")?.scrollIntoView({ behavior: "smooth", block: "start" });
      },
      onPageSizeChange: (nextSize) => {
        currentSize = nextSize;
        currentPage = 1;
        draw();
      },
    });
  }

  draw();
}
