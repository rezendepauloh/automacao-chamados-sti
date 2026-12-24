/**
 * View Fase 2: FAQs & Manuais Markdown — Sistema Bancada STI PWA.
 * Consome /api/v1/faqs com cache offline via IndexedDB e busca instantânea no cliente.
 */

import { apiFetch } from "../api.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

export async function renderFaqs(container) {
  container.innerHTML = `<div class="card muted">Carregando FAQs e manuais...</div>`;

  let items = [];
  let fromCache = false;
  let savedAt = null;
  try {
    const res = await apiFetch("/api/v1/faqs?limit=200");
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  } catch (err) {
    container.innerHTML = `
      <section class="card">
        <h2 class="section-title" style="margin-top:0;">FAQs &amp; Manuais</h2>
        <p class="auth-error">Não foi possível carregar os manuais: ${escapeHtml(err.message)}</p>
      </section>
    `;
    return;
  }

  let search = "";
  let selectedId = items.length ? items[0].id : null;

  container.innerHTML = `
    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Manuais Markdown</div>
        <div class="kpi-value">${items.length}</div>
        <div class="kpi-sub">${fromCache ? `Cache (${escapeHtml(formatRelativeTime(savedAt))})` : "Online • FastAPI"}</div>
      </div>
    </section>

    <section class="card">
      <input id="faq-search" class="input" type="search" placeholder="Buscar manual por título, pasta ou conteúdo..." />
    </section>

    <div style="display:grid;grid-template-columns:minmax(240px,1fr) 2fr;gap:16px;">
      <section class="card">
        <div class="section-header">
          <h2 class="section-title">Índice</h2>
          <span id="faq-count" class="nav-badge">0</span>
        </div>
        <div id="faq-list" style="display:flex;flex-direction:column;gap:6px;"></div>
      </section>

      <section class="card">
        <h2 id="faq-reader-title" class="section-title" style="margin-top:0;">Selecione um manual</h2>
        <pre id="faq-reader-body" style="white-space:pre-wrap;font-size:0.84rem;color:var(--text-secondary);margin:0;">Nenhum manual encontrado em uploads/.</pre>
      </section>
    </div>
  `;

  const listEl = container.querySelector("#faq-list");
  const countEl = container.querySelector("#faq-count");
  const titleEl = container.querySelector("#faq-reader-title");
  const bodyEl = container.querySelector("#faq-reader-body");

  function renderReader() {
    const found = items.find((i) => i.id === selectedId);
    if (!found) {
      titleEl.textContent = "Selecione um manual";
      bodyEl.textContent = items.length
        ? "Clique em um item ao lado para visualizar o conteúdo."
        : "Nenhum manual Markdown disponível no momento.";
      return;
    }
    titleEl.textContent = found.title;
    bodyEl.textContent = found.content || found.preview || "";
  }

  function renderList() {
    const q = search.trim().toLowerCase();
    const filtered = items.filter((i) => {
      if (!q) return true;
      return [i.title, i.path, i.preview, i.content].join(" ").toLowerCase().includes(q);
    });
    countEl.textContent = String(filtered.length);
    if (!filtered.length) {
      listEl.innerHTML = `<div class="muted" style="font-size:0.84rem;">Nenhum resultado.</div>`;
      return;
    }
    listEl.innerHTML = filtered
      .map(
        (i) => `
        <button class="nav-item ${i.id === selectedId ? "active" : ""}" data-id="${escapeHtml(i.id)}">
          <span>📄 ${escapeHtml(i.title)}</span>
        </button>`
      )
      .join("");
    listEl.querySelectorAll("button[data-id]").forEach((btn) => {
      btn.addEventListener("click", () => {
        selectedId = btn.dataset.id;
        renderList();
        renderReader();
      });
    });
  }

  container.querySelector("#faq-search").addEventListener("input", (e) => {
    search = e.target.value;
    renderList();
  });

  renderList();
  renderReader();
}
