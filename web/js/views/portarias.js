/**
 * View dedicada: Portarias dos Membros da Bancada — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/portarias.py:
 * - Consulta direta à API pública do MPMS via GET /api/v1/portarias (cache 30 min)
 * - Sidebar: Membro da Bancada, Palavra-chave, Ano, Ordenação (DESC/ASC) e 🔄 Atualizar Dados (SSE)
 * - KPIs dinâmicos: TOTAL EXIBIDO + 1 card por membro da bancada
 * - Grid responsivo de 2 colunas com cards de portarias + paginação reutilizável
 * - Modal completo "📜 Detalhes da Portaria" + link direto para PDF do MPMS
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { renderPagination } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

const MEMBER_COLORS = ["#10b981", "#3b82f6", "#f59e0b", "#8b5cf6", "#ec4899"];

export async function renderPortarias(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Consultando portarias na API do MPMS...</div>`;

  let items = [];
  let membros = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData(force = false) {
    const res = await apiFetch(force ? "/api/v1/portarias?refresh=true" : "/api/v1/portarias", {
      offlineCache: !force,
    });
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    membros = Array.isArray(res.data?.membros) ? res.data.membros : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData(false);
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">⚠️ Não foi possível obter portarias do MPMS: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const anosSet = new Set(
    items
      .map((p) => {
        const dt = String(p.data_emissao || "");
        return dt.includes("/") ? dt.split("/").pop().trim() : "";
      })
      .filter(Boolean)
  );
  const anosDisponiveis = ["Todos", ...[...anosSet].sort((a, b) => Number(b) - Number(a))];
  const membrosNomes = ["Todos", ...membros.map((m) => m.nome).filter(Boolean)];

  const state = {
    membro: "Todos",
    search: "",
    ano: "Todos",
    sort: "desc", // "desc" | "asc"
    page: 1,
    pageSize: 10,
  };

  container.innerHTML = `
    <div id="pt-sync-log-mount"></div>
    <div id="pt-kpi-mount"></div>

    <section class="card" style="padding:14px;">
      <div class="section-header" style="margin-bottom:12px;">
        <div>
          <h2 class="section-title" style="margin:0;">📜 Portarias dos Membros da Bancada</h2>
          <div class="muted" style="font-size:0.78rem;">Consulta unificada de atos e portarias publicados no Diário Oficial do MPMS.</div>
        </div>
        <span id="pt-count-badge" class="nav-badge">0 portarias</span>
      </div>
      <div id="pt-cards-grid" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:12px;"></div>
      <div id="pt-pagination"></div>
    </section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#pt-sync-log-mount"), {
    title: "🔄 Sincronização de Portarias (API MPMS)",
  });
  const kpiMount = container.querySelector("#pt-kpi-mount");
  const gridEl = container.querySelector("#pt-cards-grid");
  const badgeEl = container.querySelector("#pt-count-badge");
  const pgEl = container.querySelector("#pt-pagination");

  function openPortariaModal(p) {
    if (!ctx.openModal) return;
    const safePdf = /^https?:\/\//i.test(String(p.pdf_url || "").trim()) ? String(p.pdf_url).trim() : "";
    const badgesHtml = (Array.isArray(p.membros) ? p.membros : [])
      .map(
        (m) =>
          `<span style="background:#ff4b4b;color:#fff;padding:4px 11px;border-radius:999px;font-size:0.8rem;font-weight:700;">👤 ${escapeHtml(m)}</span>`
      )
      .join(" ");

    ctx.openModal({
      title: `📜 Portaria nº ${p.numero || "S/N"}`,
      html: `
        <div class="muted" style="font-size:0.82rem;">
          📅 Data da Portaria: <strong>${escapeHtml(p.data_emissao || "—")}</strong>
          &nbsp;|&nbsp; 📰 Diário nº: <strong>${escapeHtml(p.diario_num || "—")}</strong>
          (${escapeHtml(p.data_publicacao || "—")})
        </div>

        <div class="card" style="padding:12px;">
          <div class="kpi-label">📌 Envolvido(s) na Portaria</div>
          <div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:6px;">${badgesHtml || "—"}</div>
        </div>

        <div class="card" style="padding:12px;">
          <div class="kpi-label">📝 Ementa / Descrição</div>
          <div style="font-size:0.86rem;line-height:1.55;">${escapeHtml(p.titulo || "—")}</div>
        </div>

        ${
          p.texto
            ? `<div class="card" style="padding:12px;">
                <div class="kpi-label">📄 Conteúdo Completo</div>
                <div style="font-size:0.84rem;white-space:pre-wrap;max-height:280px;overflow-y:auto;line-height:1.6;">${escapeHtml(p.texto)}</div>
              </div>`
            : ""
        }

        <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;padding-top:4px;">
          <span class="muted" style="font-size:0.78rem;">🏛️ <strong>Origem:</strong> ${escapeHtml(p.origem || "—")} (${escapeHtml(p.subtipo || "Geral")})</span>
          ${
            safePdf
              ? `<a class="btn btn-primary" href="${escapeHtml(safePdf)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">📥 Abrir PDF / Anexo MPMS ↗</a>`
              : ""
          }
        </div>
      `,
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">📜 Filtros de Portarias</div>
      <button id="sb-pt-sync" class="btn btn-primary" type="button">🔄 Atualizar Dados (API)</button>

      <div>
        <label class="field-label" for="sb-pt-membro">👥 Membro da Bancada</label>
        <select id="sb-pt-membro" class="input">
          ${membrosNomes.map((m) => `<option value="${escapeHtml(m)}" ${m === state.membro ? "selected" : ""}>${escapeHtml(m)}</option>`).join("")}
        </select>
      </div>

      <div>
        <label class="field-label" for="sb-pt-search">🔍 Buscar palavra-chave</label>
        <input id="sb-pt-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Ex: férias, fiscalização, designar..." />
      </div>

      <div>
        <label class="field-label" for="sb-pt-ano">📅 Ano</label>
        <select id="sb-pt-ano" class="input">
          ${anosDisponiveis.map((a) => `<option value="${escapeHtml(a)}" ${a === state.ano ? "selected" : ""}>${escapeHtml(a)}</option>`).join("")}
        </select>
      </div>

      <div>
        <label class="field-label" for="sb-pt-sort">⬆️⬇️ Ordenar por Data</label>
        <select id="sb-pt-sort" class="input">
          <option value="desc" ${state.sort === "desc" ? "selected" : ""}>Mais recentes primeiro (DESC)</option>
          <option value="asc" ${state.sort === "asc" ? "selected" : ""}>Mais antigas primeiro (ASC)</option>
        </select>
      </div>

      <button id="sb-pt-clear" class="btn" type="button">🧹 Limpar filtros</button>
    `);

    sb.querySelector("#sb-pt-sync")?.addEventListener("click", () => {
      const btn = sb.querySelector("#sb-pt-sync");
      btn.disabled = true;
      syncAcc.runStream("/api/v1/portarias/sync/stream", {
        startMessage: "Consultando API de Atos e Normas do MPMS...",
        autoHideMs: 1500,
        onDone: async () => {
          try {
            await fetchData(true);
            renderAll();
          } finally {
            btn.disabled = false;
          }
        },
      });
    });

    sb.querySelector("#sb-pt-membro")?.addEventListener("change", (e) => {
      state.membro = e.target.value;
      state.page = 1;
      renderAll();
    });
    sb.querySelector("#sb-pt-search")?.addEventListener("input", (e) => {
      state.search = e.target.value;
      state.page = 1;
      renderAll();
    });
    sb.querySelector("#sb-pt-ano")?.addEventListener("change", (e) => {
      state.ano = e.target.value;
      state.page = 1;
      renderAll();
    });
    sb.querySelector("#sb-pt-sort")?.addEventListener("change", (e) => {
      state.sort = e.target.value;
      state.page = 1;
      renderAll();
    });
    sb.querySelector("#sb-pt-clear")?.addEventListener("click", () => {
      state.membro = "Todos";
      state.search = "";
      state.ano = "Todos";
      state.sort = "desc";
      state.page = 1;
      renderSidebar();
      renderAll();
    });
  }

  function renderAll() {
    const q = state.search.trim().toLowerCase();
    const filtered = items
      .filter((p) => {
        if (state.membro !== "Todos" && !(Array.isArray(p.membros) && p.membros.includes(state.membro))) return false;
        if (state.ano !== "Todos" && !String(p.data_emissao || "").endsWith(state.ano)) return false;
        if (!q) return true;
        return [p.titulo, p.numero, p.texto, (p.membros || []).join(" ")].join(" ").toLowerCase().includes(q);
      })
      .sort((a, b) => (state.sort === "desc" ? Number(b.id) - Number(a.id) : Number(a.id) - Number(b.id)));

    const kpiItems = [
      {
        label: "TOTAL EXIBIDO",
        value: filtered.length,
        color: "#3b82f6",
        sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : `Base: ${items.length} portarias`,
      },
      ...membros.map((m, idx) => {
        const pNome = String(m.primeiro_nome || "").toLowerCase();
        const fNome = String(m.nome || "").toLowerCase();
        const count = items.filter((p) => {
          const s = (p.membros || []).join(" ").toLowerCase();
          return (pNome && s.includes(pNome)) || (fNome && s.includes(fNome));
        }).length;
        return {
          label: String(m.nome || m.primeiro_nome).toUpperCase(),
          value: count,
          color: MEMBER_COLORS[idx % MEMBER_COLORS.length],
        };
      }),
    ];
    kpiMount.innerHTML = buildKpiGridHtml(kpiItems);

    badgeEl.textContent = `${filtered.length} ${filtered.length === 1 ? "portaria" : "portarias"}`;

    const totalPages = Math.max(1, Math.ceil(filtered.length / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;
    const start = (state.page - 1) * state.pageSize;
    const pageRows = filtered.slice(start, start + state.pageSize);

    if (!pageRows.length) {
      gridEl.innerHTML = `<p class="muted" style="margin:0;">Nenhuma portaria encontrada para os filtros selecionados.</p>`;
    } else {
      gridEl.innerHTML = pageRows
        .map((p) => {
          const membrosStr = Array.isArray(p.membros) ? p.membros.join(", ") : "";
          const titulo = String(p.titulo || "");
          const tituloCurto = titulo.length > 160 ? `${titulo.slice(0, 160)}...` : titulo;
          const safePdf = /^https?:\/\//i.test(String(p.pdf_url || "").trim()) ? String(p.pdf_url).trim() : "";
          return `
            <article class="card" style="display:flex;flex-direction:column;gap:8px;background:var(--bg-dark);">
              <div class="muted" style="font-size:0.76rem;">📜 Portaria nº <strong>${escapeHtml(p.numero || "S/N")}</strong> • Data: ${escapeHtml(p.data_emissao || "—")}</div>
              <div style="font-size:0.82rem;"><strong>Membro(s):</strong> <code class="mono" style="font-size:0.76rem;">${escapeHtml(membrosStr || "—")}</code></div>
              <div style="font-size:0.84rem;color:var(--text-secondary);flex:1;line-height:1.5;">${escapeHtml(tituloCurto || "Sem ementa.")}</div>
              <div style="display:flex;gap:8px;margin-top:6px;">
                <button type="button" class="btn btn-sm" data-port-open="${escapeHtml(p.id)}" style="flex:1;">📖 Ver Detalhes</button>
                ${
                  safePdf
                    ? `<a class="btn btn-sm btn-primary" href="${escapeHtml(safePdf)}" target="_blank" rel="noopener noreferrer" style="flex:1;text-decoration:none;">📥 PDF MPMS ↗</a>`
                    : ""
                }
              </div>
            </article>
          `;
        })
        .join("");

      gridEl.querySelectorAll("button[data-port-open]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const found = filtered.find((x) => String(x.id) === String(btn.dataset.portOpen));
          if (found) openPortariaModal(found);
        });
      });
    }

    renderPagination(pgEl, {
      totalItems: filtered.length,
      page: state.page,
      pageSize: state.pageSize,
      pageSizes: [6, 10, 20, 50, 100],
      onPageChange: (next) => {
        state.page = next;
        renderAll();
        gridEl.scrollIntoView({ behavior: "smooth", block: "start" });
      },
      onPageSizeChange: (nextSize) => {
        state.pageSize = nextSize;
        state.page = 1;
        renderAll();
      },
    });
  }

  renderSidebar();
  renderAll();
}
