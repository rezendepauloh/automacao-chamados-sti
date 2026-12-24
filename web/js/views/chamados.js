/**
 * View: Painel de Chamados — Sistema Bancada STI PWA.
 * - Filtros contextuais na sidebar esquerda (igual ao Streamlit)
 * - Botão "Abrir" por linha abrindo modal completo (#ff4b4b) sem limite de checkbox
 * - Edição (PATCH /api/v1/chamados/{id}) e comentários (GET/POST /comentarios)
 */

import { apiFetch } from "../api.js";
import { escapeHtml, formatDateTimeBr, formatRelativeTime } from "../format.js";

function statusBadge(status) {
  const s = String(status || "").toLowerCase();
  const isOpen = s.includes("aberto") || s.includes("atendimento") || s.includes("aguardando");
  const color = isOpen ? "var(--warning-color)" : "var(--accent-ok)";
  const bg = isOpen ? "rgba(255, 183, 77, 0.14)" : "rgba(0, 230, 118, 0.12)";
  return `<span style="display:inline-block;padding:2px 8px;border-radius:999px;font-size:0.74rem;font-weight:600;color:${color};background:${bg};">${escapeHtml(status || "—")}</span>`;
}

export async function renderChamados(container, ctx = {}) {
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
        <h2 class="section-title" style="margin-top:0;">📋 Painel de Chamados</h2>
        <p class="auth-error">Não foi possível carregar os chamados: ${escapeHtml(err.message)}</p>
        <p class="muted" style="font-size:0.84rem;">Conecte-se com uma API Key válida e clique em <strong>↻ Sincronizar Cache</strong> para consulta offline.</p>
      </section>
    `;
    return;
  }

  const allItems = Array.isArray(payload?.items) ? payload.items : [];
  const summary = payload?.summary || { total: allItems.length, abertos: 0, fechados: 0 };

  let search = "";
  let statusFilter = "Todos";
  let baseFilter = "Todas";

  const bases = ["Todas", ...new Set(allItems.map((i) => i.base).filter(Boolean))];
  const statuses = ["Todos", ...new Set(allItems.map((i) => i.status).filter(Boolean))];

  // Monta filtros na sidebar esquerda (mesma experiência de st.sidebar)
  const sidebarEl = ctx.setSidebarHtml
    ? ctx.setSidebarHtml(`
        <div>
          <label class="field-label" for="sb-ch-search">Busca rápida</label>
          <input id="sb-ch-search" class="input" type="search" placeholder="ID, título, usuário, TAG..." />
        </div>
        <div>
          <label class="field-label" for="sb-ch-status">Status</label>
          <select id="sb-ch-status" class="input">
            ${statuses.map((s) => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`).join("")}
          </select>
        </div>
        <div>
          <label class="field-label" for="sb-ch-base">Base</label>
          <select id="sb-ch-base" class="input">
            ${bases.map((b) => `<option value="${escapeHtml(b)}">${escapeHtml(b)}</option>`).join("")}
          </select>
        </div>
        <button id="sb-ch-refresh" class="btn" type="button">↻ Atualizar chamados</button>
      `)
    : null;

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
        <div class="kpi-value" style="color:var(--accent-ok);">${summary.fechados ?? 0}</div>
        <div class="kpi-sub">Botão Abrir → Modal completo</div>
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
              <th>Ação</th>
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
  `;

  const tbody = container.querySelector("#ch-tbody");
  const countEl = container.querySelector("#ch-count");

  async function openTicketModal(item) {
    if (!ctx.openModal) return;

    let comentarios = [];
    try {
      const cRes = await apiFetch(`/api/v1/chamados/${encodeURIComponent(item.id)}/comentarios`);
      comentarios = Array.isArray(cRes.data?.comentarios) ? cRes.data.comentarios : [];
    } catch {
      comentarios = [];
    }

    const modalBody = ctx.openModal({
      title: `📋 Chamado #${item.id} — ${item.titulo || ""}`,
      html: `
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">Base:</span> <strong>${escapeHtml(item.base || "—")}</strong></div>
          <div><span class="muted">Usuário:</span> ${escapeHtml(item.usuario || "—")}</div>
          <div><span class="muted">Localidade:</span> ${escapeHtml(item.localidade_fisica || item.cidade_predio || "—")}</div>
          <div><span class="muted">Criado em:</span> ${escapeHtml(formatDateTimeBr(item.data_criacao))}</div>
        </div>

        <div class="card" style="padding:12px;">
          <div class="kpi-label">Descrição</div>
          <div style="font-size:0.86rem;white-space:pre-wrap;">${escapeHtml(item.descricao || "Sem descrição.")}</div>
        </div>

        <form id="modal-edit-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:10px;">
          <div>
            <label class="field-label">Status</label>
            <input name="status" class="input" value="${escapeHtml(item.status || "")}" />
          </div>
          <div>
            <label class="field-label">TAG</label>
            <input name="tag" class="input" value="${escapeHtml(item.tag || "")}" />
          </div>
          <div>
            <label class="field-label">Hostname</label>
            <input name="hostname" class="input mono" value="${escapeHtml(item.hostname || "")}" />
          </div>
          <div>
            <label class="field-label">IP Origem</label>
            <input name="ip_origem" class="input mono" value="${escapeHtml(item.ip_origem || "")}" />
          </div>
          <div style="grid-column:1 / -1;">
            <label class="field-label">Andamento</label>
            <textarea name="andamento" class="input" rows="2">${escapeHtml(item.andamento || "")}</textarea>
          </div>
          <div style="grid-column:1 / -1;display:flex;justify-content:flex-end;gap:8px;">
            <span id="modal-save-msg" class="muted" style="font-size:0.8rem;margin-right:auto;align-self:center;"></span>
            <button type="submit" class="btn btn-primary">💾 Salvar alterações</button>
          </div>
        </form>

        <div class="card" style="padding:12px;">
          <h3 class="section-title" style="margin-bottom:8px;">💬 Comentários (${comentarios.length})</h3>
          <div id="modal-comments-list" style="display:flex;flex-direction:column;gap:8px;margin-bottom:10px;">
            ${comentarios.length
              ? comentarios
                  .map(
                    (c) => `
                    <div style="padding:8px;border-radius:7px;background:var(--bg-dark);border:1px solid var(--card-border);font-size:0.82rem;">
                      <div class="muted" style="font-size:0.74rem;"><strong>${escapeHtml(c.autor || "Analista")}</strong> • ${escapeHtml(c.data || "")}</div>
                      <div style="margin-top:3px;">${escapeHtml(c.texto || "")}</div>
                    </div>`
                  )
                  .join("")
              : `<div class="muted" style="font-size:0.82rem;">Nenhum comentário registrado ainda.</div>`}
          </div>
          <form id="modal-comment-form" style="display:flex;gap:8px;">
            <input name="texto" class="input" placeholder="Adicionar nota técnica..." required />
            <button type="submit" class="btn">Enviar</button>
          </form>
        </div>
      `,
    });

    const editForm = modalBody.querySelector("#modal-edit-form");
    const saveMsg = modalBody.querySelector("#modal-save-msg");
    editForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(editForm);
      saveMsg.textContent = "Salvando...";
      try {
        await apiFetch(`/api/v1/chamados/${encodeURIComponent(item.id)}`, {
          method: "PATCH",
          requireOnline: true,
          offlineCache: false,
          body: {
            status: String(fd.get("status") || "").trim(),
            tag: String(fd.get("tag") || "").trim(),
            hostname: String(fd.get("hostname") || "").trim(),
            ip_origem: String(fd.get("ip_origem") || "").trim(),
            andamento: String(fd.get("andamento") || "").trim(),
          },
        });
        saveMsg.textContent = "Salvo com sucesso!";
        await renderChamados(container, ctx);
      } catch (err) {
        saveMsg.textContent = `Erro: ${err.message}`;
      }
    });

    const commentForm = modalBody.querySelector("#modal-comment-form");
    commentForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(commentForm);
      const texto = String(fd.get("texto") || "").trim();
      if (!texto) return;
      try {
        await apiFetch(`/api/v1/chamados/${encodeURIComponent(item.id)}/comentarios`, {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
          body: { autor: "Bancada PWA", texto },
        });
        await openTicketModal(item);
      } catch (err) {
        saveMsg.textContent = `Erro ao comentar: ${err.message}`;
      }
    });
  }

  function renderRows() {
    const q = search.trim().toLowerCase();
    const filtered = allItems.filter((item) => {
      if (statusFilter !== "Todos" && item.status !== statusFilter) return false;
      if (baseFilter !== "Todas" && item.base !== baseFilter) return false;
      if (!q) return true;
      return [
        item.id, item.titulo, item.usuario, item.tag,
        item.localidade_fisica, item.hostname, item.unidade,
      ].join(" ").toLowerCase().includes(q);
    });

    countEl.textContent = `${filtered.length} ${filtered.length === 1 ? "item" : "itens"}`;
    if (!filtered.length) {
      tbody.innerHTML = `<tr><td colspan="8" class="muted">Nenhum chamado encontrado para os filtros aplicados.</td></tr>`;
      return;
    }

    tbody.innerHTML = filtered
      .map(
        (i) => `
        <tr>
          <td><button class="btn btn-sm" data-open-id="${escapeHtml(i.id)}" type="button">👁️ Abrir</button></td>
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

    tbody.querySelectorAll("button[data-open-id]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const found = allItems.find((x) => String(x.id) === String(btn.dataset.openId));
        if (found) openTicketModal(found);
      });
    });
  }

  if (sidebarEl) {
    sidebarEl.querySelector("#sb-ch-search").addEventListener("input", (e) => {
      search = e.target.value;
      renderRows();
    });
    sidebarEl.querySelector("#sb-ch-status").addEventListener("change", (e) => {
      statusFilter = e.target.value;
      renderRows();
    });
    sidebarEl.querySelector("#sb-ch-base").addEventListener("change", (e) => {
      baseFilter = e.target.value;
      renderRows();
    });
    sidebarEl.querySelector("#sb-ch-refresh").addEventListener("click", () => renderChamados(container, ctx));
  }

  renderRows();
}
