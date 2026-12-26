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

const NON_SORTABLE_LABEL_RE = /^(a[çc][ãa]o|a[çc][õo]es|actions?|abrir|ver|detalhes?|editar|excluir)$/i;

function isEmptySortVal(v) {
  if (v === null || v === undefined) return true;
  const s = String(v).trim();
  return s === "" || s === "—" || s === "-" || s.toLowerCase() === "n/a";
}

function parseSortableDate(s) {
  // BR: DD/MM/YYYY [HH:MM[:SS]]
  let m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})(?:[,\s]+(\d{2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) {
    return Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
  }
  // ISO: YYYY-MM-DD[T ]HH:MM[:SS]
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T\s]+(\d{2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) {
    return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
  }
  return null;
}

function parseSortableNumber(s) {
  const cleaned = s.replace(/\s+/g, "").replace(/%$/, "");
  if (/^-?\d+(?:[.,]\d+)?$/.test(cleaned)) {
    const n = Number(cleaned.replace(",", "."));
    return Number.isFinite(n) ? n : null;
  }
  return null;
}

function compareCellValues(a, b, dir = 1) {
  const emptyA = isEmptySortVal(a);
  const emptyB = isEmptySortVal(b);
  if (emptyA && emptyB) return 0;
  if (emptyA) return 1; // vazios sempre por último
  if (emptyB) return -1;

  if (typeof a === "number" && typeof b === "number") {
    return (a - b) * dir;
  }

  const sa = String(a).trim();
  const sb = String(b).trim();

  const da = parseSortableDate(sa);
  const db = parseSortableDate(sb);
  if (da !== null && db !== null) {
    return (da - db) * dir;
  }

  const na = parseSortableNumber(sa);
  const nb = parseSortableNumber(sb);
  if (na !== null && nb !== null) {
    return (na - nb) * dir;
  }

  return sa.localeCompare(sb, "pt-BR", { numeric: true, sensitivity: "base" }) * dir;
}

function stripHtmlText(htmlStr) {
  return String(htmlStr || "")
    .replace(/<[^>]+>/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isColumnSortable(col) {
  if (!col) return false;
  if (col.sortable === false) return false;
  if (col.sortable === true) return true;
  const label = String(col.label || "").trim();
  if (!label || NON_SORTABLE_LABEL_RE.test(label)) return false;
  return true;
}

/**
 * Habilita ordenação ASC/DESC clicando no `<th>` em tabelas HTML simples (não paginadas).
 * @param {HTMLTableElement|null} tableEl
 * @param {{ skipIndices?: number[] }} [opts]
 */
export function enableTableSort(tableEl, { skipIndices = [] } = {}) {
  if (!tableEl || tableEl.dataset.sortBound === "true") return;
  const thead = tableEl.querySelector("thead");
  const tbody = tableEl.querySelector("tbody");
  if (!thead || !tbody) return;
  const ths = Array.from(thead.querySelectorAll("th"));
  if (!ths.length) return;

  const skipSet = new Set(skipIndices);
  tableEl.dataset.sortBound = "true";
  let sortIdx = -1;
  let sortDir = 1; // 1 = ASC, -1 = DESC

  function updateIndicators() {
    ths.forEach((th, idx) => {
      if (!th.classList.contains("th-sortable")) return;
      const ind = th.querySelector(".th-sort-ind");
      const active = idx === sortIdx;
      th.classList.toggle("sorted", active);
      th.setAttribute("aria-sort", active ? (sortDir === 1 ? "ascending" : "descending") : "none");
      if (ind) ind.textContent = active ? (sortDir === 1 ? "▲" : "▼") : "⇅";
    });
  }

  ths.forEach((th, idx) => {
    const label = (th.textContent || "").trim();
    if (skipSet.has(idx) || !label || NON_SORTABLE_LABEL_RE.test(label)) return;
    th.classList.add("th-sortable");
    th.title = "Clique para ordenar (ASC / DESC)";
    const ind = document.createElement("span");
    ind.className = "th-sort-ind";
    ind.textContent = "⇅";
    th.appendChild(ind);

    th.addEventListener("click", () => {
      const rows = Array.from(tbody.querySelectorAll("tr"));
      if (rows.length <= 1 && rows[0]?.querySelector("td[colspan]")) return;
      if (sortIdx === idx) {
        sortDir = -sortDir;
      } else {
        sortIdx = idx;
        sortDir = 1;
      }
      rows.sort((r1, r2) => {
        const v1 = r1.children[idx]?.textContent || "";
        const v2 = r2.children[idx]?.textContent || "";
        return compareCellValues(v1, v2, sortDir);
      });
      rows.forEach((r) => tbody.appendChild(r));
      updateIndicators();
    });
  });
}

/**
 * Monta uma tabela completa com ordenação ASC/DESC por coluna e paginação no rodapé dentro de `targetEl`.
 * @param {HTMLElement} targetEl
 * @param {object} opts
 * @param {Array<object>} opts.rows
 * @param {Array<{ key?: string, label: string, sortable?: boolean, sortValue?: (row: object) => any, render?: (row: object) => string }>} [opts.columns]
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
  let sortColIdx = -1;
  let sortDir = 1; // 1 = ASC, -1 = DESC
  let workingRows = safeRows.slice();

  const headerHtml = cols
    .map((c, idx) => {
      if (!isColumnSortable(c)) {
        return `<th>${escapeHtml(c.label)}</th>`;
      }
      return `<th class="th-sortable" data-pt-sort="${idx}" title="Clique para ordenar (ASC / DESC)" aria-sort="none">${escapeHtml(c.label)}<span class="th-sort-ind">⇅</span></th>`;
    })
    .join("");

  targetEl.innerHTML = `
    <div class="table-wrap">
      <table class="data-table">
        <thead>
          <tr>${headerHtml}</tr>
        </thead>
        <tbody data-pt-tbody></tbody>
      </table>
    </div>
    <div data-pt-pagination></div>
  `;

  const tbody = targetEl.querySelector("[data-pt-tbody]");
  const pgEl = targetEl.querySelector("[data-pt-pagination]");
  const sortHeaders = targetEl.querySelectorAll("th[data-pt-sort]");

  function extractSortValue(row, col) {
    if (typeof col.sortValue === "function") return col.sortValue(row);
    if (col.key !== undefined && col.key !== null && row[col.key] !== undefined) {
      return row[col.key];
    }
    if (typeof col.render === "function") {
      return stripHtmlText(col.render(row));
    }
    return "";
  }

  function applySort() {
    if (sortColIdx < 0) {
      workingRows = safeRows.slice();
      return;
    }
    const col = cols[sortColIdx];
    const decorated = safeRows.map((row, i) => ({
      row,
      i,
      val: extractSortValue(row, col),
    }));
    decorated.sort((a, b) => {
      const cmp = compareCellValues(a.val, b.val, sortDir);
      return cmp !== 0 ? cmp : a.i - b.i;
    });
    workingRows = decorated.map((d) => d.row);
  }

  function updateHeaderIndicators() {
    sortHeaders.forEach((th) => {
      const idx = Number(th.dataset.ptSort);
      const active = idx === sortColIdx;
      th.classList.toggle("sorted", active);
      th.setAttribute("aria-sort", active ? (sortDir === 1 ? "ascending" : "descending") : "none");
      const ind = th.querySelector(".th-sort-ind");
      if (ind) ind.textContent = active ? (sortDir === 1 ? "▲" : "▼") : "⇅";
    });
  }

  function draw() {
    const totalPages = Math.max(1, Math.ceil(workingRows.length / currentSize));
    if (currentPage > totalPages) currentPage = totalPages;
    const start = (currentPage - 1) * currentSize;
    const slice = workingRows.slice(start, start + currentSize);

    tbody.innerHTML = slice
      .map(
        (row) =>
          `<tr>${cols
            .map((c) => (typeof c.render === "function" ? c.render(row) : `<td>${escapeHtml(row[c.key] ?? "—")}</td>`))
            .join("")}</tr>`
      )
      .join("");

    renderPagination(pgEl, {
      totalItems: workingRows.length,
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

  sortHeaders.forEach((th) => {
    th.addEventListener("click", () => {
      const idx = Number(th.dataset.ptSort);
      if (sortColIdx === idx) {
        sortDir = -sortDir;
      } else {
        sortColIdx = idx;
        sortDir = 1;
      }
      currentPage = 1;
      applySort();
      updateHeaderIndicators();
      draw();
    });
  });

  draw();
}
