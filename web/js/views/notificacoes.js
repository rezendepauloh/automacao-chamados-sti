/**
 * View dedicada: Central de Notificações — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/notificacoes.py:
 * - Sidebar: Status (Não Lidas / Todas / Lidas), Tipo de Alerta, Ordenação (DESC/ASC),
 *   🔄 Verificar Alertas Agora e ✅ Marcar Todas como Lidas
 * - KPIs dinâmicos: Não Lidas, Portarias, Plantões e Total
 * - Cards com ícone/cor por tipo, status lida/não lida e ações:
 *   🔗 Acessar Página, ✔ Marcar Lida / ↩ Não Lida e 📲 Enviar no WhatsApp
 * - Paginação reutilizável no rodapé
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { renderPagination } from "../components/pagination.js";
import { escapeHtml, formatDateTimeBr } from "../format.js";

const PAGE_TO_SLUG = {
  "📋 Painel de Chamados": "chamados",
  "🏢 Catálogo de Unidades": "unidades",
  "📞 Central Telefônica (OXE)": "central-telefonica",
  "📅 Plantões da Bancada": "plantoes",
  "🏖️ Férias da Bancada": "ferias",
  "📅 Calendário Geral": "calendario-geral",
  "📜 Portarias da Bancada": "portarias",
  "📍 Mapa & Localização": "mapa",
  "🖥️ Doação & Redistribuição": "redistribuicao",
  "📜 Fiscalização de Contratos": "fiscalizacao",
  "✈️ Viagens da Bancada": "viagens",
  "🛡️ Controle de Garantia": "garantia",
  "🖨️ Impressoras (PaperCut)": "impressoras",
  "🌳 Active Directory (AD)": "active-directory",
  "💻 Inventário SCCM": "sccm",
  "⚡ Scripts de Automação": "scripts-automacao",
  "📚 FAQ & Tutoriais": "faq",
  "🔐 Cofre de Senhas": "senhas",
  "🔔 Central de Notificações": "notificacoes",
  "⚙️ Configurações": "configuracoes",
};

function tipoMeta(tipo) {
  const t = String(tipo || "");
  if (t.includes("Portaria")) return { icon: "📜", color: "#3498db" };
  if (t.includes("Matutino")) return { icon: "☀️", color: "#e67e22" };
  return { icon: "🌙", color: "#8e44ad" };
}

export async function renderNotificacoes(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Central de Notificações...</div>`;

  let items = [];
  async function fetchData() {
    const res = await apiFetch("/api/v1/notificacoes?limit=500", { offlineCache: true });
    items = Array.isArray(res.data?.items) ? res.data.items : [];
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar notificações: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const initialUnread = items.filter((n) => Number(n.lida) === 0).length;
  const state = {
    status: initialUnread > 0 ? "unread" : "all", // "unread" | "all" | "read"
    tipo: "Todos",
    sort: "desc",
    page: 1,
    pageSize: 10,
  };

  container.innerHTML = `
    <div id="nt-feedback" class="hidden"></div>
    <div id="nt-kpi-mount"></div>
    <section class="card" style="padding:14px;">
      <div class="section-header" style="margin-bottom:12px;">
        <div>
          <h2 class="section-title" style="margin:0;">🔔 Central de Notificações da Bancada</h2>
          <div class="muted" style="font-size:0.78rem;">Alertas automáticos sobre novas portarias e escalas de plantão (matutino e semanal).</div>
        </div>
        <span id="nt-badge" class="nav-badge">0 itens</span>
      </div>
      <div id="nt-list" style="display:flex;flex-direction:column;gap:10px;"></div>
      <div id="nt-pagination"></div>
    </section>
  `;

  const feedbackEl = container.querySelector("#nt-feedback");
  const kpiMount = container.querySelector("#nt-kpi-mount");
  const listEl = container.querySelector("#nt-list");
  const badgeEl = container.querySelector("#nt-badge");
  const pgEl = container.querySelector("#nt-pagination");

  function showFeedback(msg, isErr = false) {
    if (!msg) {
      feedbackEl.classList.add("hidden");
      return;
    }
    feedbackEl.className = "card";
    feedbackEl.style.cssText = isErr
      ? "padding:10px 14px;border-color:rgba(255,82,82,0.45);background:rgba(255,82,82,0.1);color:var(--danger-color);font-size:0.82rem;"
      : "padding:10px 14px;border-color:rgba(0,230,118,0.45);background:rgba(0,230,118,0.1);color:var(--accent-ok);font-size:0.82rem;";
    feedbackEl.textContent = msg;
    feedbackEl.classList.remove("hidden");
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const unread = items.filter((n) => Number(n.lida) === 0).length;
    const tipos = ["Todos", "Portaria", "Plantão Matutino", "Plantão Semanal"];

    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">🔔 Ações — Notificações</div>
      <button id="sb-nt-check" class="btn btn-primary" type="button">🔄 Verificar Alertas Agora</button>
      <button id="sb-nt-readall" class="btn" type="button" ${unread === 0 ? "disabled" : ""}>✅ Marcar Todas como Lidas (${unread})</button>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros</div>
      <div style="display:flex;flex-direction:column;gap:4px;font-size:0.78rem;">
        <span class="field-label" style="margin:0;">📌 Status</span>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="radio" name="sb-nt-status" value="unread" ${state.status === "unread" ? "checked" : ""} /> Não Lidas (${unread})</label>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="radio" name="sb-nt-status" value="all" ${state.status === "all" ? "checked" : ""} /> Todas (${items.length})</label>
        <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="radio" name="sb-nt-status" value="read" ${state.status === "read" ? "checked" : ""} /> Lidas (${items.length - unread})</label>
      </div>
      <div>
        <label class="field-label" for="sb-nt-tipo">🏷️ Tipo de Alerta</label>
        <select id="sb-nt-tipo" class="input">
          ${tipos.map((t) => `<option value="${escapeHtml(t)}" ${t === state.tipo ? "selected" : ""}>${escapeHtml(t)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-nt-sort">⬆️⬇️ Ordenar por Data</label>
        <select id="sb-nt-sort" class="input">
          <option value="desc" ${state.sort === "desc" ? "selected" : ""}>Mais recentes primeiro (DESC)</option>
          <option value="asc" ${state.sort === "asc" ? "selected" : ""}>Mais antigas primeiro (ASC)</option>
        </select>
      </div>
    `);

    sb.querySelector("#sb-nt-check")?.addEventListener("click", async () => {
      const btn = sb.querySelector("#sb-nt-check");
      btn.disabled = true;
      showFeedback("Varrendo portarias e escalas de plantão em busca de novos alertas...");
      try {
        const res = await apiFetch("/api/v1/notificacoes/check-alerts", {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
        });
        await fetchData();
        showFeedback(res.data?.message || "Alertas verificados com sucesso!");
        renderSidebar();
        renderAll();
      } catch (err) {
        showFeedback(`Erro ao verificar alertas: ${err.message}`, true);
      } finally {
        btn.disabled = false;
      }
    });

    sb.querySelector("#sb-nt-readall")?.addEventListener("click", async () => {
      try {
        await apiFetch("/api/v1/notificacoes/mark-all-read", {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
        });
        items.forEach((n) => { n.lida = "1"; });
        showFeedback("Todas as notificações foram marcadas como lidas!");
        renderSidebar();
        renderAll();
      } catch (err) {
        showFeedback(`Erro: ${err.message}`, true);
      }
    });

    sb.querySelectorAll('input[name="sb-nt-status"]').forEach((r) => {
      r.addEventListener("change", (e) => {
        state.status = e.target.value;
        state.page = 1;
        renderAll();
      });
    });
    sb.querySelector("#sb-nt-tipo")?.addEventListener("change", (e) => {
      state.tipo = e.target.value;
      state.page = 1;
      renderAll();
    });
    sb.querySelector("#sb-nt-sort")?.addEventListener("change", (e) => {
      state.sort = e.target.value;
      state.page = 1;
      renderAll();
    });
  }

  function renderAll() {
    const unread = items.filter((n) => Number(n.lida) === 0).length;
    const portCount = items.filter((n) => String(n.tipo || "").includes("Portaria")).length;
    const plCount = items.filter((n) => String(n.tipo || "").includes("Plantão")).length;

    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "Não Lidas", value: unread, color: unread > 0 ? "var(--warning-color)" : "var(--accent-ok)", sub: unread > 0 ? "Pendentes de leitura" : "Tudo em dia!" },
      { label: "Portarias", value: portCount, color: "#3498db", sub: "Alertas de diário oficial" },
      { label: "Plantões", value: plCount, color: "#e67e22", sub: "Matutino e semanal" },
      { label: "Total Registrado", value: items.length, sub: "Histórico completo" },
    ]);

    const filtered = items
      .filter((n) => {
        const isRead = Number(n.lida) === 1;
        if (state.status === "unread" && isRead) return false;
        if (state.status === "read" && !isRead) return false;
        if (state.tipo !== "Todos" && n.tipo !== state.tipo) return false;
        return true;
      })
      .sort((a, b) => (state.sort === "desc" ? Number(b.id) - Number(a.id) : Number(a.id) - Number(b.id)));

    badgeEl.textContent = `${filtered.length} ${filtered.length === 1 ? "item" : "itens"}`;

    const totalPages = Math.max(1, Math.ceil(filtered.length / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;
    const start = (state.page - 1) * state.pageSize;
    const pageRows = filtered.slice(start, start + state.pageSize);

    if (!pageRows.length) {
      listEl.innerHTML = `<p class="muted" style="margin:0;">Nenhuma notificação encontrada para os filtros selecionados.</p>`;
    } else {
      listEl.innerHTML = pageRows
        .map((n) => {
          const isRead = Number(n.lida) === 1;
          const meta = tipoMeta(n.tipo);
          const rawDt = n.data_criacao || n.data_evento || "";
          const dtStr = rawDt ? formatDateTimeBr(rawDt) : "Não informado";
          const targetSlug = PAGE_TO_SLUG[n.link_pagina] || "";
          return `
            <article class="card" style="background:var(--bg-dark);border-left:4px solid ${isRead ? "rgba(255,255,255,0.14)" : meta.color};display:grid;grid-template-columns:120px 1fr 195px;gap:14px;align-items:center;">
              <div style="text-align:center;">
                <div style="font-size:1.5rem;line-height:1.1;">${meta.icon}</div>
                <div style="font-size:0.74rem;font-weight:700;color:${meta.color};margin-top:4px;">${escapeHtml(n.tipo || "Alerta")}</div>
                <div style="font-size:0.7rem;margin-top:2px;">${isRead ? "🟢 Lida" : "🔴 Nova"}</div>
              </div>
              <div style="min-width:0;">
                <div style="font-weight:700;font-size:0.92rem;margin-bottom:4px;">${escapeHtml(n.titulo || "Notificação")}</div>
                <div style="font-size:0.84rem;color:var(--text-secondary);line-height:1.45;">${escapeHtml(n.mensagem || "")}</div>
                <div class="muted" style="font-size:0.74rem;margin-top:6px;">🕒 Registrado em: ${escapeHtml(dtStr)}</div>
              </div>
              <div style="display:flex;flex-direction:column;gap:6px;">
                ${targetSlug ? `<button type="button" class="btn btn-sm" data-nt-nav="${escapeHtml(n.id)}" data-slug="${escapeHtml(targetSlug)}">🔗 Acessar Página</button>` : ""}
                ${
                  !isRead
                    ? `<button type="button" class="btn btn-sm" data-nt-read="${escapeHtml(n.id)}">✔ Marcar como Lida</button>`
                    : `<button type="button" class="btn btn-sm" data-nt-unread="${escapeHtml(n.id)}">↩ Marcar Não Lida</button>`
                }
                <button type="button" class="btn btn-sm btn-primary" data-nt-wpp="${escapeHtml(n.id)}">📲 Enviar WhatsApp</button>
              </div>
            </article>
          `;
        })
        .join("");
    }

    renderPagination(pgEl, {
      totalItems: filtered.length,
      page: state.page,
      pageSize: state.pageSize,
      pageSizes: [5, 10, 20, 50, 100],
      onPageChange: (next) => {
        state.page = next;
        renderAll();
      },
      onPageSizeChange: (nextSize) => {
        state.pageSize = nextSize;
        state.page = 1;
        renderAll();
      },
    });
  }

  listEl.addEventListener("click", async (e) => {
    const navBtn = e.target.closest("button[data-nt-nav]");
    if (navBtn) {
      const id = navBtn.dataset.ntNav;
      const slug = navBtn.dataset.slug;
      try {
        await apiFetch(`/api/v1/notificacoes/${encodeURIComponent(id)}/read`, { method: "POST", requireOnline: true, offlineCache: false });
      } catch {
        // segue navegação mesmo se falhar
      }
      if (typeof ctx.navigate === "function") {
        ctx.navigate(slug);
      } else {
        window.location.href = `/?tab=${encodeURIComponent(slug)}`;
      }
      return;
    }

    const readBtn = e.target.closest("button[data-nt-read]");
    if (readBtn) {
      const id = readBtn.dataset.ntRead;
      try {
        await apiFetch(`/api/v1/notificacoes/${encodeURIComponent(id)}/read`, { method: "POST", requireOnline: true, offlineCache: false });
        const found = items.find((n) => String(n.id) === String(id));
        if (found) found.lida = "1";
        showFeedback("Notificação marcada como lida!");
        renderSidebar();
        renderAll();
      } catch (err) {
        showFeedback(`Erro: ${err.message}`, true);
      }
      return;
    }

    const unreadBtn = e.target.closest("button[data-nt-unread]");
    if (unreadBtn) {
      const id = unreadBtn.dataset.ntUnread;
      try {
        await apiFetch(`/api/v1/notificacoes/${encodeURIComponent(id)}/unread`, { method: "POST", requireOnline: true, offlineCache: false });
        const found = items.find((n) => String(n.id) === String(id));
        if (found) found.lida = "0";
        showFeedback("Notificação marcada como não lida!");
        renderSidebar();
        renderAll();
      } catch (err) {
        showFeedback(`Erro: ${err.message}`, true);
      }
      return;
    }

    const wppBtn = e.target.closest("button[data-nt-wpp]");
    if (wppBtn) {
      const id = wppBtn.dataset.ntWpp;
      wppBtn.disabled = true;
      try {
        const res = await apiFetch(`/api/v1/notificacoes/${encodeURIComponent(id)}/send-whatsapp`, {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
        });
        showFeedback(`📲 Notificação enviada no WhatsApp para ${res.data?.sent || 0} destinatário(s)!`);
      } catch (err) {
        showFeedback(`Erro ao enviar WhatsApp: ${err.message}`, true);
      } finally {
        wppBtn.disabled = false;
      }
    }
  });

  renderSidebar();
  renderAll();
}
