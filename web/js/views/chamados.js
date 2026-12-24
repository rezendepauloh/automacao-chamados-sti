/**
 * View Piloto: Chamados — Sistema Bancada STI PWA.
 * Consome /api/v1/chamados com cache offline-first via IndexedDB,
 * filtros instantâneos no cliente e painel de detalhes/comentários.
 */

import { apiFetch } from "../api.js";
import { escapeHtml, formatDateTimeBr, formatRelativeTime } from "../format.js";

function statusBadge(status) {
  const s = String(status || "").toLowerCase();
  const isOpen = s.includes("aberto") || s.includes("atendimento") || s.includes("aguardando");
  const color = isOpen ? "var(--warning-color)" : "var(--primary-color)";
  const bg = isOpen ? "rgba(255, 183, 77, 0.14)" : "rgba(0, 230, 118, 0.12)";
  return `<span style="display:inline-block;padding:2px 8px;border-radius:999px;font-size:0.74rem;font-weight:600;color:${color};background:${bg};">${escapeHtml(status || "—")}</span>`;
}

export async function renderChamados(container) {
  container.innerHTML = `<div class="card muted">Carregando chamados...</div>`;

  let payload = null;
  let fromCache = false;
  let savedAt = null;
  try {
    const res = await apiFetch("/api/v1/chamados?status=Todos&limit=200");
    payload = res.data;
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  } catch (err) {
    container.innerHTML = `
      <section class="card">
        <h2 class="section-title" style="margin-top:0;">Chamados</h2>
        <p class="auth-error">Não foi possível carregar os chamados: ${escapeHtml(err.message)}</p>
        <p class="muted" style="font-size:0.84rem;">Conecte-se com uma API Key válida e clique em <strong>Sincronizar Cache</strong> para consulta offline.</p>
      </section>
    `;
    return;
  }

  const allItems = Array.isArray(payload?.items) ? payload.items : [];
  const summary = payload?.summary || { total: allItems.length, abertos: 0, fechados: 0 };

  let search = "";
  let statusFilter = "Todos";
  let baseFilter = "Todas";
  let selectedId = null;

  const bases = ["Todas", ...new Set(allItems.map((i) => i.base).filter(Boolean))];
  const statuses = ["Todos", ...new Set(allItems.map((i) => i.status).filter(Boolean))];

  container.innerHTML = `
    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Total de Chamados</div>
        <div class="kpi-value">${summary.total ?? allItems.length}</div>
        <div class="kpi-sub">${fromCache ? `Cache offline (${escapeHtml(formatRelativeTime(savedAt))})` : "Atualizado do servidor"}</div>
      </div>
      <div class="card">
        <div class="kpi-label">Abertos</div>
        <div class="kpi-value" style="color:var(--warning-color);">${summary.abertos ?? 0}</div>
        <div class="kpi-sub">Filtro instantâneo client-side</div>
      </div>
      <div class="card">
        <div class="kpi-label">Fechados</div>
        <div class="kpi-value" style="color:var(--primary-color);">${summary.fechados ?? 0}</div>
        <div class="kpi-sub">Latência ~0 ms no DOM</div>
      </div>
    </section>

    <section class="card">
      <div style="display:grid;grid-template-columns:2fr 1fr 1fr auto;gap:10px;align-items:center;">
        <input id="ch-search" class="input" type="search" placeholder="Buscar por ID, título, usuário, TAG ou hostname..." />
        <select id="ch-status" class="input">
          ${statuses.map((s) => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`).join("")}
        </select>
        <select id="ch-base" class="input">
          ${bases.map((b) => `<option value="${escapeHtml(b)}">${escapeHtml(b)}</option>`).join("")}
        </select>
        <button id="ch-refresh" class="btn">↻ Atualizar</button>
      </div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Lista de Chamados</h2>
        <span id="ch-count" class="nav-badge">0 itens</span>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>ID</th>
              <th>Título</th>
              <th>Base</th>
              <th>TAG</th>
              <th>Localidade</th>
              <th>Status</th>
              <th>Atualizado</th>
            </tr>
          </thead>
          <tbody id="ch-tbody"></tbody>
        </table>
      </div>
    </section>

    <section id="ch-detail" class="card hidden"></section>
  `;

  const tbody = container.querySelector("#ch-tbody");
  const countEl = container.querySelector("#ch-count");
  const detailEl = container.querySelector("#ch-detail");

  function renderDetail(item) {
    if (!item) {
      detailEl.classList.add("hidden");
      return;
    }
    detailEl.classList.remove("hidden");
    detailEl.innerHTML = `
      <div class="section-header">
        <h2 class="section-title mono">#${escapeHtml(item.id)} — ${escapeHtml(item.titulo)}</h2>
        <button id="ch-detail-close" class="btn">Fechar</button>
      </div>
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px;margin-bottom:14px;font-size:0.86rem;">
        <div><span class="muted">Status:</span> ${statusBadge(item.status)}</div>
        <div><span class="muted">Base:</span> <strong>${escapeHtml(item.base || "—")}</strong></div>
        <div><span class="muted">TAG:</span> <strong>${escapeHtml(item.tag || "—")}</strong></div>
        <div><span class="muted">Usuário:</span> ${escapeHtml(item.usuario || "—")}</div>
        <div><span class="muted">Hostname:</span> <code class="mono">${escapeHtml(item.hostname || "—")}</code></div>
        <div><span class="muted">IP:</span> <code class="mono">${escapeHtml(item.ip_origem || "—")}</code></div>
      </div>
      <p style="margin:0 0 8px;"><strong>Descrição:</strong> ${escapeHtml(item.descricao || "Sem descrição.")}</p>
      <p class="muted" style="margin:0;font-size:0.86rem;"><strong>Andamento:</strong> ${escapeHtml(item.andamento || "—")}</p>
    `;
    const closeBtn = detailEl.querySelector("#ch-detail-close");
    if (closeBtn) {
      closeBtn.addEventListener("click", () => {
        selectedId = null;
        detailEl.classList.add("hidden");
      });
    }
  }

  function renderRows() {
    const q = search.trim().toLowerCase();
    const filtered = allItems.filter((item) => {
      if (statusFilter !== "Todos" && item.status !== statusFilter) return false;
      if (baseFilter !== "Todas" && item.base !== baseFilter) return false;
      if (!q) return true;
      const hay = [
        item.id, item.titulo, item.usuario, item.tag,
        item.localidade_fisica, item.hostname, item.unidade,
      ].join(" ").toLowerCase();
      return hay.includes(q);
    });

    countEl.textContent = `${filtered.length} ${filtered.length === 1 ? "item" : "itens"}`;
    if (!filtered.length) {
      tbody.innerHTML = `<tr><td colspan="7" class="muted">Nenhum chamado encontrado para os filtros aplicados.</td></tr>`;
      return;
    }

    tbody.innerHTML = filtered
      .map(
        (i) => `
        <tr data-id="${escapeHtml(i.id)}" style="cursor:pointer;">
          <td class="mono"><strong>${escapeHtml(i.id)}</strong></td>
          <td>${escapeHtml(i.titulo || "—")}</td>
          <td>${escapeHtml(i.base || "—")}</td>
          <td><span class="nav-badge">${escapeHtml(i.tag || "—")}</span></td>
          <td>${escapeHtml(i.localidade_fisica || i.cidade_predio || "—")}</td>
          <td>${statusBadge(i.status)}</td>
          <td class="muted">${escapeHtml(formatDateTimeBr(i.data_atualizacao || i.data_criacao))}</td>
        </tr>`
      )
      .join("");

    tbody.querySelectorAll("tr[data-id]").forEach((tr) => {
      tr.addEventListener("click", () => {
        selectedId = tr.dataset.id;
        const found = allItems.find((x) => String(x.id) === String(selectedId));
        renderDetail(found);
      });
    });
  }

  container.querySelector("#ch-search").addEventListener("input", (e) => {
    search = e.target.value;
    renderRows();
  });
  container.querySelector("#ch-status").addEventListener("change", (e) => {
    statusFilter = e.target.value;
    renderRows();
  });
  container.querySelector("#ch-base").addEventListener("change", (e) => {
    baseFilter = e.target.value;
    renderRows();
  });
  container.querySelector("#ch-refresh").addEventListener("click", () => renderChamados(container));

  renderRows();
}
