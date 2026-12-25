/**
 * View dedicada: Catálogo de Unidades & Lista de Ramais — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/unidades.py:
 * - 2 subabas: "🏢 Relação Unificada de Unidades" e "📞 Lista de Ramais (Telefonia)"
 * - Sidebar contextual por subaba:
 *   - Unidades: ➕ Novo Setor Interno, 🔄 Rodar Scraper Completo (SSE), ⚡ Atualização Rápida (SSE),
 *     filtros por Cidade, Tipo, Origem e Busca
 *   - Ramais: ⚙️ Configurar / Enviar PDFs, 🔄 Atualizar Ramais Intranet (SSE),
 *     filtros por Localidade, Setor/Membro, Abrangência e Busca
 * - 4 Modais completos:
 *   1. Detalhes e Gestão da Unidade (edição + exclusão para manuais, ficha + link para Portal Web)
 *   2. Novo Setor Interno (cadastro manual no banco)
 *   3. Detalhes do Ramal Telefônico
 *   4. Configurar / Enviar PDFs de Ramais (links da intranet + upload direto de PDFs)
 * - Paginação completa + exportação CSV
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatDateTimeBr, formatRelativeTime } from "../format.js";

const TIPOS_UNIDADE_MANUAL = [
  "Setor Interno",
  "Promotoria",
  "Procuradoria",
  "CAO",
  "PGJ",
  "GAECO",
  "Escola do MP",
  "Outros",
];

function downloadCsv(filename, headers, rows) {
  const esc = (v) => `"${String(v ?? "").replace(/"/g, '""')}"`;
  const lines = [headers.map(esc).join(";"), ...rows.map((r) => r.map(esc).join(";"))];
  const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function renderRamais(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Catálogo de Unidades e Ramais...</div>`;

  let unidades = [];
  let ramais = [];
  let anyCache = false;
  let savedAt = null;

  async function fetchData() {
    const [unRes, ramRes] = await Promise.allSettled([
      apiFetch("/api/v1/unidades?limit=3000"),
      apiFetch("/api/v1/ramais?limit=3000"),
    ]);
    unidades = unRes.status === "fulfilled" ? (unRes.value.data?.items || []) : [];
    ramais = ramRes.status === "fulfilled" ? (ramRes.value.data?.items || []) : [];
    anyCache =
      (unRes.status === "fulfilled" && unRes.value.fromCache) ||
      (ramRes.status === "fulfilled" && ramRes.value.fromCache);
    savedAt =
      (unRes.status === "fulfilled" && unRes.value.savedAt) ||
      (ramRes.status === "fulfilled" && ramRes.value.savedAt) ||
      null;
  }

  await fetchData();

  const state = {
    activeTab: "unidades", // "unidades" | "ramais"
    // Filtros Unidades
    unCidade: "Todas",
    unTipo: "Todos",
    unOrigem: "Todas",
    unSearch: "",
    // Filtros Ramais
    ramLocalidade: "Todas",
    ramSetor: "Todos",
    ramAbrangencia: "Todas",
    ramSearch: "",
  };

  container.innerHTML = `
    <div id="un-sync-log-mount"></div>
    <div id="un-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-untab="unidades" id="un-tab-unidades">🏢 Relação Unificada de Unidades</button>
        <button class="btn" data-untab="ramais" id="un-tab-ramais">📞 Lista de Ramais (Telefonia)</button>
      </div>
    </section>

    <section class="card" id="un-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#un-sync-log-mount"), {
    title: "🔄 Sincronização de Unidades & Ramais",
  });
  const kpiMount = container.querySelector("#un-kpi-mount");
  const bodyEl = container.querySelector("#un-body");
  const tabUnBtn = container.querySelector("#un-tab-unidades");
  const tabRamBtn = container.querySelector("#un-tab-ramais");

  function openUnidadeDetailsModal(u) {
    if (!ctx.openModal) return;
    const isManual = u.manual_id !== null && u.manual_id !== undefined && String(u.manual_id).trim() !== "";

    if (isManual) {
      const modalBody = ctx.openModal({
        title: `📌 Editar Setor Manual — ${u.setor || ""}`,
        html: `
          <p class="muted" style="margin:0;font-size:0.82rem;">Esta unidade foi cadastrada manualmente no banco local. Você pode alterar seus campos ou excluí-la.</p>
          <form id="modal-edit-un-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px;">
            <div>
              <label class="field-label">Cidade *</label>
              <input name="cidade" class="input" value="${escapeHtml(u.cidade || "")}" required />
            </div>
            <div>
              <label class="field-label">Tipo de Unidade *</label>
              <select name="tipo" class="input">
                ${TIPOS_UNIDADE_MANUAL.map((t) => `<option value="${escapeHtml(t)}" ${t === u.tipo ? "selected" : ""}>${escapeHtml(t)}</option>`).join("")}
              </select>
            </div>
            <div>
              <label class="field-label">Nome do Setor / Unidade *</label>
              <input name="setor" class="input" value="${escapeHtml(u.setor || "")}" required />
            </div>
            <div>
              <label class="field-label">Sigla</label>
              <input name="sigla" class="input" value="${escapeHtml(u.sigla || "")}" />
            </div>
            <div>
              <label class="field-label">Titular / Responsável</label>
              <input name="titular" class="input" value="${escapeHtml(u.titular || "")}" />
            </div>
            <div>
              <label class="field-label">Localidade / Prédio</label>
              <input name="unidade_predio" class="input" value="${escapeHtml(u.unidade_predio || "")}" />
            </div>
            <div>
              <label class="field-label">Telefone / Contato</label>
              <input name="telefone" class="input" value="${escapeHtml(u.telefone || "")}" />
            </div>
            <div>
              <label class="field-label">URL / Link</label>
              <input name="url" class="input" value="${escapeHtml(u.url || "")}" />
            </div>
            <div style="grid-column:1 / -1;display:flex;align-items:center;gap:8px;margin-top:4px;">
              <span id="modal-un-msg" class="muted" style="font-size:0.8rem;margin-right:auto;"></span>
              <button type="button" id="modal-un-del" class="btn btn-danger">🗑️ Excluir Registro</button>
              <button type="submit" class="btn btn-primary">💾 Salvar Alterações</button>
            </div>
          </form>
        `,
      });

      const form = modalBody.querySelector("#modal-edit-un-form");
      const msgEl = modalBody.querySelector("#modal-un-msg");

      form.addEventListener("submit", async (e) => {
        e.preventDefault();
        const fd = new FormData(form);
        msgEl.textContent = "Salvando...";
        try {
          await apiFetch(`/api/v1/unidades/manual/${encodeURIComponent(u.manual_id)}`, {
            method: "PATCH",
            requireOnline: true,
            offlineCache: false,
            body: Object.fromEntries(fd.entries()),
          });
          await fetchData();
          ctx.closeModal?.();
          renderSidebarForActiveTab();
          renderAll();
        } catch (err) {
          msgEl.textContent = `Erro: ${err.message}`;
        }
      });

      modalBody.querySelector("#modal-un-del").addEventListener("click", async () => {
        if (!window.confirm(`Excluir o setor manual "${u.setor}"?`)) return;
        msgEl.textContent = "Excluindo...";
        try {
          await apiFetch(`/api/v1/unidades/manual/${encodeURIComponent(u.manual_id)}`, {
            method: "DELETE",
            requireOnline: true,
            offlineCache: false,
          });
          await fetchData();
          ctx.closeModal?.();
          renderSidebarForActiveTab();
          renderAll();
        } catch (err) {
          msgEl.textContent = `Erro: ${err.message}`;
        }
      });
      return;
    }

    const safeUrl = /^https?:\/\//i.test(String(u.url || "").trim()) ? String(u.url).trim() : "";
    ctx.openModal({
      title: `🌐 ${u.setor || "Unidade"}`,
      html: `
        <p class="muted" style="margin:0;font-size:0.82rem;">Dados de unidade oficial sincronizada a partir do Portal do MPMS.</p>
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">🏙️ Cidade:</span><br/><strong>${escapeHtml(u.cidade || "—")}</strong></div>
          <div><span class="muted">🏷️ Tipo:</span><br/>${escapeHtml(u.tipo || "—")}</div>
          <div><span class="muted">🏷️ Sigla:</span><br/><strong class="mono">${escapeHtml(u.sigla || "—")}</strong></div>
          <div><span class="muted">👤 Titular:</span><br/>${escapeHtml(u.titular || "—")}</div>
          <div><span class="muted">🏢 Prédio / Localidade:</span><br/>${escapeHtml(u.unidade_predio || "—")}</div>
          <div><span class="muted">📞 Telefone:</span><br/><span class="mono">${escapeHtml(u.telefone || "—")}</span></div>
        </div>
        ${safeUrl ? `<a class="btn btn-primary" href="${escapeHtml(safeUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🔗 Abrir no Portal do MPMS ↗</a>` : ""}
        <div class="muted" style="font-size:0.78rem;">ℹ️ Unidades do Portal são mantidas automaticamente pelo robô de sincronização.</div>
      `,
    });
  }

  function openNewManualUnitModal() {
    if (!ctx.openModal) return;
    const modalBody = ctx.openModal({
      title: "➕ Novo Setor Interno (Unidade Manual)",
      html: `
        <p class="muted" style="margin:0;font-size:0.82rem;">Preencha as informações do setor interno para salvar no banco de dados:</p>
        <form id="modal-new-un-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px;">
          <div>
            <label class="field-label">🏙️ Cidade *</label>
            <input name="cidade" class="input" value="Campo Grande" required />
          </div>
          <div>
            <label class="field-label">🏷️ Tipo de Unidade *</label>
            <select name="tipo" class="input">
              ${TIPOS_UNIDADE_MANUAL.map((t) => `<option value="${escapeHtml(t)}">${escapeHtml(t)}</option>`).join("")}
            </select>
          </div>
          <div>
            <label class="field-label">🏢 Nome do Setor / Unidade *</label>
            <input name="setor" class="input" placeholder="Ex: Divisão de Suporte de TI" required />
          </div>
          <div>
            <label class="field-label">🏷️ Sigla</label>
            <input name="sigla" class="input" placeholder="Ex: STI" />
          </div>
          <div>
            <label class="field-label">👤 Titular / Responsável</label>
            <input name="titular" class="input" placeholder="Ex: Nome do Chefe" />
          </div>
          <div>
            <label class="field-label">📍 Prédio / Localidade</label>
            <input name="unidade_predio" class="input" value="PGJ - Bloco B - 1º Andar" />
          </div>
          <div>
            <label class="field-label">📞 Telefone / Ramal</label>
            <input name="telefone" class="input" placeholder="Ex: (67) 3318-3939 / Ramal 3939" />
          </div>
          <div>
            <label class="field-label">🔗 Link / Portal</label>
            <input name="url" class="input" placeholder="https://..." />
          </div>
          <div style="grid-column:1 / -1;display:flex;align-items:center;gap:8px;margin-top:4px;">
            <span id="modal-new-un-msg" class="muted" style="font-size:0.8rem;margin-right:auto;"></span>
            <button type="submit" class="btn btn-primary">💾 Salvar no Banco Local</button>
          </div>
        </form>
      `,
    });

    const form = modalBody.querySelector("#modal-new-un-form");
    const msgEl = modalBody.querySelector("#modal-new-un-msg");
    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(form);
      msgEl.textContent = "Salvando...";
      try {
        await apiFetch("/api/v1/unidades/manual", {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
          body: Object.fromEntries(fd.entries()),
        });
        await fetchData();
        ctx.closeModal?.();
        renderSidebarForActiveTab();
        renderAll();
      } catch (err) {
        msgEl.textContent = `Erro: ${err.message}`;
      }
    });
  }

  function openRamalDetailsModal(r) {
    if (!ctx.openModal) return;
    ctx.openModal({
      title: `📞 Detalhes do Ramal — ${r.setor_nome || "Ramal"}`,
      html: `
        <p class="muted" style="margin:0;font-size:0.82rem;">Informação de ramal extraída da Intranet do MPMS.</p>
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">📍 Localidade:</span><br/><strong>${escapeHtml(r.localidade || "—")}</strong></div>
          <div><span class="muted">🌐 Abrangência:</span><br/>${escapeHtml(r.tipo || "—")}</div>
          <div><span class="muted">📞 Telefone / Ramal:</span><br/><strong class="mono">${escapeHtml(r.telefone_ramal || "—")}</strong></div>
          <div><span class="muted">🔄 Atualizado em:</span><br/>${escapeHtml(r.data_atualizacao ? formatDateTimeBr(r.data_atualizacao) : "—")}</div>
        </div>
      `,
    });
  }

  async function openConfigRamaisModal() {
    if (!ctx.openModal) return;
    let cfg = { Interior: "", "Capital / PGJ": "" };
    try {
      const res = await apiFetch("/api/v1/ramais/config", { requireOnline: true, offlineCache: false });
      cfg = res.data || cfg;
    } catch {
      // mantém vazio
    }

    const modalBody = ctx.openModal({
      title: "⚙️ Configurar / Enviar PDFs de Ramais",
      html: `
        <p class="muted" style="margin:0;font-size:0.82rem;">
          Atualize os links dos PDFs da Intranet do MPMS ou envie os arquivos PDF diretamente do seu computador.
        </p>

        <form id="modal-ram-links-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">🔗 Atualizar Links da Intranet</div>
          <div>
            <label class="field-label">🏞️ Link PDF Interior</label>
            <input name="interior" class="input" value="${escapeHtml(cfg.Interior || "")}" placeholder="https://... ou /anexo/..." />
          </div>
          <div>
            <label class="field-label">🏙️ Link PDF Capital / PGJ</label>
            <input name="capital" class="input" value="${escapeHtml(cfg["Capital / PGJ"] || "")}" placeholder="https://... ou /anexo/..." />
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
            <span id="modal-ram-links-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            <button type="submit" class="btn">💾 Salvar Links</button>
            <button type="button" id="modal-ram-save-run" class="btn btn-primary">🚀 Salvar e Baixar Agora</button>
          </div>
        </form>

        <form id="modal-ram-upload-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">📥 Envio Direto de PDFs</div>
          <div>
            <label class="field-label">📄 PDF de Ramais do Interior</label>
            <input name="interior" class="input" type="file" accept=".pdf,application/pdf" />
          </div>
          <div>
            <label class="field-label">📄 PDF de Ramais da Capital / PGJ</label>
            <input name="capital" class="input" type="file" accept=".pdf,application/pdf" />
          </div>
          <div style="display:flex;gap:8px;align-items:center;">
            <span id="modal-ram-up-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            <button type="submit" class="btn btn-primary">⚡ Processar e Importar Arquivos</button>
          </div>
        </form>
      `,
    });

    const linksForm = modalBody.querySelector("#modal-ram-links-form");
    const linksMsg = modalBody.querySelector("#modal-ram-links-msg");

    async function saveLinks() {
      const fd = new FormData(linksForm);
      await apiFetch("/api/v1/ramais/config", {
        method: "PUT",
        requireOnline: true,
        offlineCache: false,
        body: { interior: fd.get("interior") || "", capital: fd.get("capital") || "" },
      });
    }

    linksForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      linksMsg.textContent = "Salvando...";
      try {
        await saveLinks();
        linksMsg.textContent = "✅ Links salvos com sucesso!";
      } catch (err) {
        linksMsg.textContent = `Erro: ${err.message}`;
      }
    });

    modalBody.querySelector("#modal-ram-save-run").addEventListener("click", async () => {
      linksMsg.textContent = "Salvando e iniciando scraper...";
      try {
        await saveLinks();
        ctx.closeModal?.();
        runStreamSync("/api/v1/ramais/sync/stream", "Iniciando atualização de ramais com os novos links...");
      } catch (err) {
        linksMsg.textContent = `Erro: ${err.message}`;
      }
    });

    const upForm = modalBody.querySelector("#modal-ram-upload-form");
    const upMsg = modalBody.querySelector("#modal-ram-up-msg");
    upForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(upForm);
      upMsg.textContent = "Processando PDFs...";
      try {
        const res = await fetch("/api/v1/ramais/upload-pdfs", {
          method: "POST",
          credentials: "same-origin",
          body: fd,
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
        upMsg.textContent = `🎉 ${data.total || 0} ramais extraídos e salvos!`;
        await fetchData();
        renderSidebarForActiveTab();
        renderAll();
      } catch (err) {
        upMsg.textContent = `Erro: ${err.message}`;
      }
    });
  }

  function runStreamSync(url, startMessage) {
    const t0 = performance.now();
    syncAcc.runStream(url, {
      startMessage,
      autoHideMs: 1500,
      onDone: async (rc) => {
        try {
          await fetchData();
          const elapsed = ((performance.now() - t0) / 1000).toFixed(2);
          syncAcc.append(`Concluído (exit=${rc}) em ${elapsed}s.`);
          renderSidebarForActiveTab();
          renderAll();
        } catch (err) {
          syncAcc.append(`ERRO ao recarregar dados: ${err.message}`);
        }
      },
    });
  }

  function renderSidebarForActiveTab() {
    if (!ctx.setSidebarHtml) return;

    if (state.activeTab === "unidades") {
      const cidades = ["Todas", ...new Set(unidades.map((u) => u.cidade).filter(Boolean))].sort((a, b) => (a === "Todas" ? -1 : a.localeCompare(b, "pt-BR")));
      const tipos = ["Todos", ...new Set(unidades.map((u) => u.tipo).filter(Boolean))].sort((a, b) => (a === "Todos" ? -1 : a.localeCompare(b, "pt-BR")));
      const origens = ["Todas", ...new Set(unidades.map((u) => u.origem).filter(Boolean))];

      const sb = ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;">⚙️ Ações — Unidades</div>
        <button id="sb-un-new" class="btn btn-primary" type="button">➕ Novo Setor Interno</button>
        <button id="sb-un-sync-full" class="btn" type="button">🔄 Rodar Scraper Completo (Web)</button>
        <button id="sb-un-sync-quick" class="btn" type="button">⚡ Atualização Rápida (Só Manuais)</button>

        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Unidades</div>
        <div>
          <label class="field-label" for="sb-un-search">🔎 Buscar (Setor, Sigla, Titular, Prédio)</label>
          <input id="sb-un-search" class="input" type="search" value="${escapeHtml(state.unSearch)}" placeholder="Ex: STI, Promotoria, PGJ..." />
        </div>
        <div>
          <label class="field-label" for="sb-un-cidade">🏙️ Filtrar por Cidade</label>
          <select id="sb-un-cidade" class="input">
            ${cidades.map((c) => `<option value="${escapeHtml(c)}" ${c === state.unCidade ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
          </select>
        </div>
        <div>
          <label class="field-label" for="sb-un-tipo">🏷️ Filtrar por Tipo de Unidade</label>
          <select id="sb-un-tipo" class="input">
            ${tipos.map((t) => `<option value="${escapeHtml(t)}" ${t === state.unTipo ? "selected" : ""}>${escapeHtml(t)}</option>`).join("")}
          </select>
        </div>
        <div>
          <label class="field-label" for="sb-un-origem">📌 Origem do Registro</label>
          <select id="sb-un-origem" class="input">
            ${origens.map((o) => `<option value="${escapeHtml(o)}" ${o === state.unOrigem ? "selected" : ""}>${escapeHtml(o)}</option>`).join("")}
          </select>
        </div>
        <button id="sb-un-clear" class="btn" type="button">🧹 Limpar filtros</button>
      `);

      sb.querySelector("#sb-un-new")?.addEventListener("click", () => openNewManualUnitModal());
      sb.querySelector("#sb-un-sync-full")?.addEventListener("click", () =>
        runStreamSync("/api/v1/unidades/sync/stream?mode=full", "Rodando scraper completo de unidades (Portal MPMS)...")
      );
      sb.querySelector("#sb-un-sync-quick")?.addEventListener("click", () =>
        runStreamSync("/api/v1/unidades/sync/stream?mode=quick", "Executando atualização rápida (unidades manuais)...")
      );
      sb.querySelector("#sb-un-search")?.addEventListener("input", (e) => {
        state.unSearch = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-un-cidade")?.addEventListener("change", (e) => {
        state.unCidade = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-un-tipo")?.addEventListener("change", (e) => {
        state.unTipo = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-un-origem")?.addEventListener("change", (e) => {
        state.unOrigem = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-un-clear")?.addEventListener("click", () => {
        state.unCidade = "Todas";
        state.unTipo = "Todos";
        state.unOrigem = "Todas";
        state.unSearch = "";
        renderSidebarForActiveTab();
        renderAll();
      });
    } else {
      const localidades = ["Todas", ...new Set(ramais.map((r) => r.localidade).filter(Boolean))].sort((a, b) => (a === "Todas" ? -1 : a.localeCompare(b, "pt-BR")));
      const setores = ["Todos", ...new Set(ramais.map((r) => r.setor_nome).filter(Boolean))].sort((a, b) => (a === "Todos" ? -1 : a.localeCompare(b, "pt-BR")));
      const abrangencias = ["Todas", ...new Set(ramais.map((r) => r.tipo).filter(Boolean))].sort((a, b) => (a === "Todas" ? -1 : a.localeCompare(b, "pt-BR")));

      const sb = ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;">⚙️ Ações — Ramais</div>
        <button id="sb-ram-cfg" class="btn btn-primary" type="button">⚙️ Configurar / Enviar PDFs</button>
        <button id="sb-ram-sync" class="btn" type="button">🔄 Atualizar Ramais (Intranet)</button>

        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Ramais</div>
        <div>
          <label class="field-label" for="sb-ram-search">🔎 Pesquisar Ramal</label>
          <input id="sb-ram-search" class="input" type="search" value="${escapeHtml(state.ramSearch)}" placeholder="Setor, localidade, nome, número..." />
        </div>
        <div>
          <label class="field-label" for="sb-ram-loc">📍 Filtrar por Localidade</label>
          <select id="sb-ram-loc" class="input">
            ${localidades.map((l) => `<option value="${escapeHtml(l)}" ${l === state.ramLocalidade ? "selected" : ""}>${escapeHtml(l)}</option>`).join("")}
          </select>
        </div>
        <div>
          <label class="field-label" for="sb-ram-setor">🏢 Filtrar por Setor / Membro</label>
          <select id="sb-ram-setor" class="input">
            ${setores.map((s) => `<option value="${escapeHtml(s)}" ${s === state.ramSetor ? "selected" : ""}>${escapeHtml(s)}</option>`).join("")}
          </select>
        </div>
        <div>
          <label class="field-label" for="sb-ram-abr">🌐 Filtrar por Abrangência</label>
          <select id="sb-ram-abr" class="input">
            ${abrangencias.map((a) => `<option value="${escapeHtml(a)}" ${a === state.ramAbrangencia ? "selected" : ""}>${escapeHtml(a)}</option>`).join("")}
          </select>
        </div>
        <button id="sb-ram-clear" class="btn" type="button">🧹 Limpar filtros</button>
      `);

      sb.querySelector("#sb-ram-cfg")?.addEventListener("click", () => openConfigRamaisModal());
      sb.querySelector("#sb-ram-sync")?.addEventListener("click", () =>
        runStreamSync("/api/v1/ramais/sync/stream", "Executando extração de ramais em PDF da Intranet...")
      );
      sb.querySelector("#sb-ram-search")?.addEventListener("input", (e) => {
        state.ramSearch = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-ram-loc")?.addEventListener("change", (e) => {
        state.ramLocalidade = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-ram-setor")?.addEventListener("change", (e) => {
        state.ramSetor = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-ram-abr")?.addEventListener("change", (e) => {
        state.ramAbrangencia = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-ram-clear")?.addEventListener("click", () => {
        state.ramLocalidade = "Todas";
        state.ramSetor = "Todos";
        state.ramAbrangencia = "Todas";
        state.ramSearch = "";
        renderSidebarForActiveTab();
        renderAll();
      });
    }
  }

  function renderAll() {
    tabUnBtn.classList.toggle("btn-primary", state.activeTab === "unidades");
    tabRamBtn.classList.toggle("btn-primary", state.activeTab === "ramais");

    const manualCount = unidades.filter((u) => u.manual_id !== null && u.manual_id !== undefined).length;
    const cidadesCount = new Set(unidades.map((u) => u.cidade).filter(Boolean)).size;

    if (state.activeTab === "unidades") {
      const q = state.unSearch.trim().toLowerCase();
      const filtered = unidades.filter((u) => {
        if (state.unCidade !== "Todas" && u.cidade !== state.unCidade) return false;
        if (state.unTipo !== "Todos" && u.tipo !== state.unTipo) return false;
        if (state.unOrigem !== "Todas" && u.origem !== state.unOrigem) return false;
        if (!q) return true;
        return [u.cidade, u.tipo, u.setor, u.sigla, u.titular, u.unidade_predio, u.telefone]
          .join(" ")
          .toLowerCase()
          .includes(q);
      });

      kpiMount.innerHTML = buildKpiGridHtml([
        {
          label: "Unidades (Filtradas / Total)",
          valueHtml: `${filtered.length} <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${unidades.length}</span>`,
          sub: anyCache ? `Cache (${formatRelativeTime(savedAt)})` : "Online • FastAPI",
        },
        { label: "Cidades", value: cidadesCount, sub: "Comarcas atendidas" },
        { label: "Setores Manuais", value: manualCount, color: "var(--info-color)", sub: "Editáveis pelo painel" },
        { label: "Ramais MPMS", value: ramais.length, sub: "Base de telefonia" },
      ]);

      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title">🏢 Relação Unificada de Unidades (${filtered.length})</h2>
            <div class="muted" style="font-size:0.78rem;">Clique em qualquer linha ou em <strong>👁️ Detalhes</strong> para visualizar ou editar setores manuais.</div>
          </div>
          <button id="un-csv-btn" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="un-table-mount"></div>
      `;

      bodyEl.querySelector("#un-csv-btn").addEventListener("click", () => {
        downloadCsv(
          `unidades_mpms_${Date.now()}.csv`,
          ["Cidade", "Tipo", "Sigla", "Setor", "Prédio", "Titular", "Telefone", "Origem", "URL"],
          filtered.map((u) => [u.cidade, u.tipo, u.sigla, u.setor, u.unidade_predio, u.titular, u.telefone, u.origem, u.url])
        );
      });

      const tblMount = bodyEl.querySelector("#un-table-mount");
      mountPaginatedTable(tblMount, {
        rows: filtered,
        emptyMessage: "Nenhuma unidade encontrada para os filtros aplicados.",
        pageSize: 50,
        columns: [
          {
            label: "Ação",
            render: (u) => `<td><button class="btn btn-sm" data-un-id="${escapeHtml(u.id)}" type="button" style="white-space:nowrap;">👁️ Detalhes</button></td>`,
          },
          { label: "Cidade", render: (u) => `<td>${escapeHtml(u.cidade || "—")}</td>` },
          { label: "Tipo", render: (u) => `<td><span class="nav-badge">${escapeHtml(u.tipo || "—")}</span></td>` },
          { label: "Sigla", render: (u) => `<td class="mono"><strong>${escapeHtml(u.sigla || "—")}</strong></td>` },
          { label: "Setor / Prédio", render: (u) => `<td>${escapeHtml(u.setor || u.unidade_predio || "—")}</td>` },
          { label: "Titular", render: (u) => `<td>${escapeHtml(u.titular || "—")}</td>` },
          { label: "Telefone", render: (u) => `<td class="mono">${escapeHtml(u.telefone || "—")}</td>` },
          { label: "Origem", render: (u) => `<td style="white-space:nowrap;">${escapeHtml(u.origem || "—")}</td>` },
        ],
      });

      tblMount.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-un-id]") || e.target.closest("tbody tr")?.querySelector("button[data-un-id]");
        if (!btn) return;
        const found = filtered.find((u) => String(u.id) === String(btn.dataset.unId));
        if (found) openUnidadeDetailsModal(found);
      });
      tblMount.querySelectorAll("tbody tr").forEach((tr) => {
        tr.style.cursor = "pointer";
      });
    } else {
      const q = state.ramSearch.trim().toLowerCase();
      const filtered = ramais.filter((r) => {
        if (state.ramLocalidade !== "Todas" && r.localidade !== state.ramLocalidade) return false;
        if (state.ramSetor !== "Todos" && r.setor_nome !== state.ramSetor) return false;
        if (state.ramAbrangencia !== "Todas" && r.tipo !== state.ramAbrangencia) return false;
        if (!q) return true;
        return [r.localidade, r.setor_nome, r.telefone_ramal, r.tipo].join(" ").toLowerCase().includes(q);
      });

      const locCount = new Set(ramais.map((r) => r.localidade).filter(Boolean)).size;
      const abrCount = new Set(ramais.map((r) => r.tipo).filter(Boolean)).size;

      kpiMount.innerHTML = buildKpiGridHtml([
        {
          label: "Ramais (Filtrados / Total)",
          valueHtml: `${filtered.length} <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${ramais.length}</span>`,
          sub: anyCache ? `Cache (${formatRelativeTime(savedAt)})` : "Online • FastAPI",
        },
        { label: "Localidades", value: locCount, sub: "Sedes e comarcas" },
        { label: "Abrangências", value: abrCount, sub: "Capital / PGJ / Interior" },
      ]);

      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title">📞 Lista de Ramais (${filtered.length})</h2>
            <div class="muted" style="font-size:0.78rem;">Clique em qualquer linha ou em <strong>👁️ Detalhes</strong> para ver a ficha do ramal.</div>
          </div>
          <button id="ram-csv-btn" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="ram-table-mount"></div>
      `;

      bodyEl.querySelector("#ram-csv-btn").addEventListener("click", () => {
        downloadCsv(
          `ramais_mpms_${Date.now()}.csv`,
          ["Localidade", "Setor / Membro", "Telefone / Ramal", "Abrangência", "Atualizado em"],
          filtered.map((r) => [r.localidade, r.setor_nome, r.telefone_ramal, r.tipo, r.data_atualizacao])
        );
      });

      const tblMount = bodyEl.querySelector("#ram-table-mount");
      mountPaginatedTable(tblMount, {
        rows: filtered,
        emptyMessage: "Nenhum ramal encontrado para os filtros aplicados.",
        pageSize: 50,
        columns: [
          {
            label: "Ação",
            render: (r) => `<td><button class="btn btn-sm" data-ram-id="${escapeHtml(r.id)}" type="button" style="white-space:nowrap;">👁️ Detalhes</button></td>`,
          },
          { label: "Localidade", render: (r) => `<td>${escapeHtml(r.localidade || "—")}</td>` },
          { label: "Setor / Membro", render: (r) => `<td>${escapeHtml(r.setor_nome || "—")}</td>` },
          { label: "Telefone / Ramal", render: (r) => `<td class="mono"><strong>${escapeHtml(r.telefone_ramal || "—")}</strong></td>` },
          { label: "Abrangência", render: (r) => `<td><span class="nav-badge">${escapeHtml(r.tipo || "—")}</span></td>` },
        ],
      });

      tblMount.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-ram-id]") || e.target.closest("tbody tr")?.querySelector("button[data-ram-id]");
        if (!btn) return;
        const found = filtered.find((r) => String(r.id) === String(btn.dataset.ramId));
        if (found) openRamalDetailsModal(found);
      });
      tblMount.querySelectorAll("tbody tr").forEach((tr) => {
        tr.style.cursor = "pointer";
      });
    }
  }

  tabUnBtn.addEventListener("click", () => {
    state.activeTab = "unidades";
    renderSidebarForActiveTab();
    renderAll();
  });
  tabRamBtn.addEventListener("click", () => {
    state.activeTab = "ramais";
    renderSidebarForActiveTab();
    renderAll();
  });

  renderSidebarForActiveTab();
  renderAll();
}
