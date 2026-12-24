/**
 * View Piloto: Ramais & Unidades — Sistema Bancada STI PWA.
 * Busca instantânea no cliente com suporte 100% offline via IndexedDB.
 */

import { apiFetch } from "../api.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

export async function renderRamais(container) {
  container.innerHTML = `<div class="card muted">Carregando ramais e unidades...</div>`;

  const [ramRes, uniRes] = await Promise.allSettled([
    apiFetch("/api/v1/ramais?limit=500"),
    apiFetch("/api/v1/unidades?limit=500"),
  ]);

  const ramais = ramRes.status === "fulfilled" ? (ramRes.value.data?.items || []) : [];
  const unidades = uniRes.status === "fulfilled" ? (uniRes.value.data?.items || []) : [];
  const anyCache =
    (ramRes.status === "fulfilled" && ramRes.value.fromCache) ||
    (uniRes.status === "fulfilled" && uniRes.value.fromCache);
  const savedAt =
    (ramRes.status === "fulfilled" && ramRes.value.savedAt) ||
    (uniRes.status === "fulfilled" && uniRes.value.savedAt) ||
    null;

  let activeTab = "ramais";
  let search = "";

  container.innerHTML = `
    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Ramais MPMS</div>
        <div class="kpi-value">${ramais.length}</div>
        <div class="kpi-sub">${anyCache ? `Cache (${escapeHtml(formatRelativeTime(savedAt))})` : "Online • FastAPI"}</div>
      </div>
      <div class="card">
        <div class="kpi-label">Unidades</div>
        <div class="kpi-value">${unidades.length}</div>
        <div class="kpi-sub">Consulta offline disponível</div>
      </div>
    </section>

    <section class="card">
      <div style="display:flex;flex-wrap:wrap;gap:10px;align-items:center;justify-content:space-between;">
        <div style="display:flex;gap:8px;">
          <button id="tab-ramais" class="btn btn-primary">Ramais</button>
          <button id="tab-unidades" class="btn">Unidades</button>
        </div>
        <input id="ru-search" class="input" style="max-width:360px;" type="search" placeholder="Buscar setor, ramal, cidade ou titular..." />
      </div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 id="ru-title" class="section-title">Ramais MPMS</h2>
        <span id="ru-count" class="nav-badge">0 itens</span>
      </div>
      <div class="table-wrap" id="ru-table-wrap"></div>
    </section>
  `;

  const tabRamais = container.querySelector("#tab-ramais");
  const tabUnidades = container.querySelector("#tab-unidades");
  const titleEl = container.querySelector("#ru-title");
  const countEl = container.querySelector("#ru-count");
  const tableWrap = container.querySelector("#ru-table-wrap");

  function renderTable() {
    const q = search.trim().toLowerCase();
    tabRamais.classList.toggle("btn-primary", activeTab === "ramais");
    tabUnidades.classList.toggle("btn-primary", activeTab === "unidades");

    if (activeTab === "ramais") {
      titleEl.textContent = "Ramais MPMS";
      const rows = ramais.filter((r) => {
        if (!q) return true;
        return [r.localidade, r.setor_nome, r.telefone_ramal, r.tipo].join(" ").toLowerCase().includes(q);
      });
      countEl.textContent = `${rows.length} ${rows.length === 1 ? "item" : "itens"}`;
      tableWrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>Localidade</th><th>Setor</th><th>Ramal / Telefone</th><th>Tipo</th></tr></thead>
          <tbody>
            ${rows.length
              ? rows.map((r) => `<tr><td>${escapeHtml(r.localidade || "—")}</td><td>${escapeHtml(r.setor_nome || "—")}</td><td class="mono"><strong>${escapeHtml(r.telefone_ramal || "—")}</strong></td><td><span class="nav-badge">${escapeHtml(r.tipo || "—")}</span></td></tr>`).join("")
              : `<tr><td colspan="4" class="muted">Nenhum ramal encontrado.</td></tr>`}
          </tbody>
        </table>
      `;
    } else {
      titleEl.textContent = "Unidades MPMS";
      const rows = unidades.filter((u) => {
        if (!q) return true;
        return [u.cidade, u.setor, u.sigla, u.titular, u.unidade_predio, u.telefone].join(" ").toLowerCase().includes(q);
      });
      countEl.textContent = `${rows.length} ${rows.length === 1 ? "item" : "itens"}`;
      tableWrap.innerHTML = `
        <table class="data-table">
          <thead><tr><th>Cidade</th><th>Sigla</th><th>Setor / Prédio</th><th>Titular</th><th>Telefone</th></tr></thead>
          <tbody>
            ${rows.length
              ? rows.map((u) => `<tr><td>${escapeHtml(u.cidade || "—")}</td><td class="mono"><strong>${escapeHtml(u.sigla || "—")}</strong></td><td>${escapeHtml(u.setor || u.unidade_predio || "—")}</td><td>${escapeHtml(u.titular || "—")}</td><td class="mono">${escapeHtml(u.telefone || "—")}</td></tr>`).join("")
              : `<tr><td colspan="5" class="muted">Nenhuma unidade encontrada.</td></tr>`}
          </tbody>
        </table>
      `;
    }
  }

  tabRamais.addEventListener("click", () => {
    activeTab = "ramais";
    renderTable();
  });
  tabUnidades.addEventListener("click", () => {
    activeTab = "unidades";
    renderTable();
  });
  container.querySelector("#ru-search").addEventListener("input", (e) => {
    search = e.target.value;
    renderTable();
  });

  renderTable();
}
