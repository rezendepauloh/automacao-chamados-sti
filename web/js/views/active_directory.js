/**
 * View dedicada: Active Directory (AD) — Sistema Bancada STI PWA.
 * Exibe Usuários, Computadores, Grupos e OUs do cache AD com busca na sidebar e paginação.
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

export async function renderActiveDirectory(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Active Directory (AD)...</div>`;

  let data = { users: [], computers: [], groups: [], ous: [] };
  let fromCache = false;
  let savedAt = null;
  try {
    const res = await apiFetch("/api/v1/ad?limit=2000");
    data = res.data || data;
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar Active Directory: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const users = Array.isArray(data.users) ? data.users : [];
  const computers = Array.isArray(data.computers) ? data.computers : [];
  const groups = Array.isArray(data.groups) ? data.groups : [];
  const ous = Array.isArray(data.ous) ? data.ous : [];

  let activeTab = "users";
  let search = "";

  const sidebarEl = ctx.setSidebarHtml
    ? ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;">🌳 Filtros Active Directory</div>
        <div>
          <label class="field-label" for="sb-ad-search">Busca rápida</label>
          <input id="sb-ad-search" class="input" type="search" placeholder="Nome, login, e-mail, OU, host..." />
        </div>
        <button id="sb-ad-clear" class="btn" type="button">🧹 Limpar busca</button>
      `)
    : null;

  container.innerHTML = `
    ${buildKpiGridHtml([
      {
        label: "Usuários AD",
        value: users.length,
        sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : "Sincronizado do servidor",
      },
      { label: "Computadores", value: computers.length, sub: "Estações no domínio" },
      { label: "Grupos", value: groups.length, sub: "Grupos de segurança / distribuição" },
      { label: "Unidades Org. (OUs)", value: ous.length, sub: "Estrutura do diretório" },
    ])}

    <section class="card">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-adtab="users">👤 Usuários (${users.length})</button>
        <button class="btn" data-adtab="computers">💻 Computadores (${computers.length})</button>
        <button class="btn" data-adtab="groups">👥 Grupos (${groups.length})</button>
        <button class="btn" data-adtab="ous">📁 OUs (${ous.length})</button>
      </div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 id="ad-section-title" class="section-title">👤 Usuários do Active Directory</h2>
        <span id="ad-count" class="nav-badge">0 registros</span>
      </div>
      <div id="ad-table-mount"></div>
    </section>
  `;

  const tableMount = container.querySelector("#ad-table-mount");
  const titleEl = container.querySelector("#ad-section-title");
  const countEl = container.querySelector("#ad-count");
  const tabBtns = container.querySelectorAll("button[data-adtab]");

  const TAB_META = {
    users: { title: "👤 Usuários do Active Directory", rows: users, empty: "Nenhum usuário AD em cache." },
    computers: { title: "💻 Computadores do Active Directory", rows: computers, empty: "Nenhum computador AD em cache." },
    groups: { title: "👥 Grupos do Active Directory", rows: groups, empty: "Nenhum grupo AD em cache." },
    ous: { title: "📁 Unidades Organizacionais (OUs)", rows: ous, empty: "Nenhuma OU em cache." },
  };

  function draw() {
    tabBtns.forEach((btn) => btn.classList.toggle("btn-primary", btn.dataset.adtab === activeTab));
    const meta = TAB_META[activeTab] || TAB_META.users;
    titleEl.textContent = meta.title;

    const q = search.trim().toLowerCase();
    const filtered = !q
      ? meta.rows
      : meta.rows.filter((r) => Object.values(r || {}).join(" ").toLowerCase().includes(q));

    countEl.textContent = `${filtered.length} registros`;
    mountPaginatedTable(tableMount, {
      rows: filtered,
      emptyMessage: meta.empty,
      pageSize: 50,
    });
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      activeTab = btn.dataset.adtab;
      draw();
    });
  });

  if (sidebarEl) {
    sidebarEl.querySelector("#sb-ad-search").addEventListener("input", (e) => {
      search = e.target.value;
      draw();
    });
    sidebarEl.querySelector("#sb-ad-clear").addEventListener("click", () => {
      search = "";
      sidebarEl.querySelector("#sb-ad-search").value = "";
      draw();
    });
  }

  draw();
}
