/**
 * View dedicada: Doação & Redistribuição — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/redistribuicao.py:
 * - 2 subabas:
 *   1) 📊 Visão Geral (Equipamentos Doados/Baixa/Redistribuição + gráficos + gerador HTML de preparo)
 *   2) 📥 Entrega do DMP (conferência AD/SCCM + cadastro + edição/exclusão + relatório HTML de recebimento)
 * - Sidebar contextual por subaba com ações (🔄 Sincronizar SSE, ⚙️ Configurar/Enviar Planilha)
 *   e todos os filtros (Movimentação, Equipamento, Modelo, Ano, SSD, RAM, Busca)
 * - Modais: Configurar/Enviar Planilha e Relatório HTML (Preparo / Recebimento DMP) com copiar assunto/HTML
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

function getYearFromDate(d) {
  const m = String(d || "").match(/^(\d{4})/);
  return m ? m[1] : "";
}

function formatDateBr(iso) {
  const m = String(iso || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso || "—");
}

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

function buildBarChartHtml(title, mapEntries, barColor = "#3b82f6") {
  if (!mapEntries.length) return "";
  const maxVal = Math.max(1, ...mapEntries.map(([, v]) => v));
  return `
    <div class="card" style="background:var(--bg-dark);padding:14px;">
      <div style="font-weight:700;font-size:0.86rem;margin-bottom:10px;">${escapeHtml(title)}</div>
      <div style="display:flex;flex-direction:column;gap:7px;">
        ${mapEntries
          .map(([label, val]) => {
            const pct = Math.max(2, Math.round((val / maxVal) * 100));
            return `
              <div style="display:grid;grid-template-columns:130px 1fr 48px;gap:8px;align-items:center;font-size:0.78rem;">
                <span style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="${escapeHtml(label)}">${escapeHtml(label)}</span>
                <div style="height:14px;border-radius:5px;background:rgba(255,255,255,0.06);overflow:hidden;">
                  <div style="height:100%;width:${pct}%;background:${barColor};border-radius:5px;"></div>
                </div>
                <strong class="mono" style="text-align:right;">${val}</strong>
              </div>`;
          })
          .join("")}
      </div>
    </div>
  `;
}

export async function renderDoacoes(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Doação &amp; Redistribuição...</div>`;

  let equipamentos = [];
  let entregasDmp = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/doacoes?limit=5000");
    equipamentos = Array.isArray(res.data?.equipamentos) ? res.data.equipamentos : [];
    entregasDmp = Array.isArray(res.data?.entregas_dmp) ? res.data.entregas_dmp : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar doações: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const state = {
    activeTab: "visao_geral", // "visao_geral" | "entrega_dmp"
    // Filtros Visão Geral
    mov: "Todos",
    equip: "Todos",
    modelo: "Todos",
    ano: "Todos",
    ssd: "Todos",
    ram: "Todos",
    search: "",
    // Filtros Entrega DMP
    dmpMov: "Todos",
    dmpSearch: "",
  };

  let checkedDmpRows = [];

  container.innerHTML = `
    <div id="do-sync-log-mount"></div>
    <div id="do-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-dotab="visao_geral" id="do-tab-vg">📊 Visão Geral (Doações / Baixa)</button>
        <button class="btn" data-dotab="entrega_dmp" id="do-tab-dmp">📥 Entrega do DMP</button>
      </div>
    </section>

    <section class="card" id="do-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#do-sync-log-mount"), {
    title: "🔄 Sincronização da Planilha de Doações & Baixa",
  });
  const kpiMount = container.querySelector("#do-kpi-mount");
  const bodyEl = container.querySelector("#do-body");
  const tabVgBtn = container.querySelector("#do-tab-vg");
  const tabDmpBtn = container.querySelector("#do-tab-dmp");

  function runSyncStream() {
    syncAcc.runStream("/api/v1/doacoes/sync/stream", {
      startMessage: "Sincronizando planilha de Doações & Redistribuição...",
      autoHideMs: 1500,
      onDone: async () => {
        await fetchData();
        renderSidebar();
        renderAll();
      },
    });
  }

  async function openConfigModal() {
    if (!ctx.openModal) return;
    let spUrl = "";
    try {
      const cfg = await apiFetch("/api/v1/doacoes/config", { requireOnline: true, offlineCache: false });
      spUrl = cfg.data?.sharepoint_url || "";
    } catch {
      spUrl = "";
    }
    const safeSp = /^https?:\/\//i.test(spUrl) ? spUrl : "";

    const modalBody = ctx.openModal({
      title: "⚙️ Configurar / Enviar Planilha de Doações & Baixa",
      html: `
        <form id="do-cfg-link-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">🌐 Link SharePoint / Atualizar Online</div>
          <input name="sharepoint_url" class="input" value="${escapeHtml(spUrl)}" placeholder="https://...sharepoint.com/..." />
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
            <span id="do-cfg-link-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            ${safeSp ? `<a class="btn" href="${escapeHtml(safeSp)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">Abrir SharePoint ↗</a>` : ""}
            <button type="submit" class="btn">💾 Salvar Link</button>
            <button type="button" id="do-cfg-sync-now" class="btn btn-primary">🚀 Salvar e Sincronizar</button>
          </div>
        </form>

        <form id="do-cfg-up-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">📥 Envio Direto de Planilha (.xlsx / .xls)</div>
          <input name="file" class="input" type="file" accept=".xlsx,.xls" required />
          <div style="display:flex;gap:8px;align-items:center;">
            <span id="do-cfg-up-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            <button type="submit" class="btn btn-primary">⚡ Processar e Gravar no Banco</button>
          </div>
        </form>
      `,
    });

    const linkForm = modalBody.querySelector("#do-cfg-link-form");
    const linkMsg = modalBody.querySelector("#do-cfg-link-msg");
    linkForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        await apiFetch("/api/v1/doacoes/config", {
          method: "PUT",
          requireOnline: true,
          offlineCache: false,
          body: { sharepoint_url: new FormData(linkForm).get("sharepoint_url") || "" },
        });
        linkMsg.textContent = "✅ Link salvo!";
      } catch (err) {
        linkMsg.textContent = `Erro: ${err.message}`;
      }
    });
    modalBody.querySelector("#do-cfg-sync-now").addEventListener("click", async () => {
      try {
        await apiFetch("/api/v1/doacoes/config", {
          method: "PUT",
          requireOnline: true,
          offlineCache: false,
          body: { sharepoint_url: new FormData(linkForm).get("sharepoint_url") || "" },
        });
        ctx.closeModal?.();
        runSyncStream();
      } catch (err) {
        linkMsg.textContent = `Erro: ${err.message}`;
      }
    });

    const upForm = modalBody.querySelector("#do-cfg-up-form");
    const upMsg = modalBody.querySelector("#do-cfg-up-msg");
    upForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      upMsg.textContent = "Processando planilha...";
      try {
        const res = await fetch("/api/v1/doacoes/upload", {
          method: "POST",
          credentials: "same-origin",
          body: new FormData(upForm),
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(data.detail || `HTTP ${res.status}`);
        upMsg.textContent = `✅ ${data.message || "Planilha importada!"}`;
        await fetchData();
        renderSidebar();
        renderAll();
      } catch (err) {
        upMsg.textContent = `Erro: ${err.message}`;
      }
    });
  }

  async function openReportModal(dateStr, mode) {
    if (!ctx.openModal || !dateStr) return;
    try {
      const res = await apiFetch("/api/v1/doacoes/report", {
        method: "POST",
        requireOnline: true,
        offlineCache: false,
        body: { date: dateStr, mode },
      });
      const { subject, html, count } = res.data || {};
      const title = mode === "entrega_dmp"
        ? `📋 Relatório de Recebimento — ${formatDateBr(dateStr)} (${count})`
        : `📋 Texto de Preparo — ${formatDateBr(dateStr)} (${count})`;

      const modalBody = ctx.openModal({
        title,
        html: `
          <div>
            <label class="field-label">Assunto sugerido</label>
            <div style="display:flex;gap:8px;">
              <input id="do-rep-subj" class="input" value="${escapeHtml(subject || "")}" readonly />
              <button type="button" id="do-rep-copy-subj" class="btn">📋 Copiar</button>
            </div>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button type="button" id="do-rep-copy-html" class="btn btn-primary">📄 Copiar HTML formatado</button>
            <button type="button" id="do-rep-dl-html" class="btn">💾 Baixar HTML</button>
          </div>
          <div class="card" style="background:#fff;color:#000;padding:16px;max-height:420px;overflow-y:auto;">${html || ""}</div>
        `,
      });

      modalBody.querySelector("#do-rep-copy-subj").addEventListener("click", () => {
        navigator.clipboard?.writeText(subject || "");
      });
      modalBody.querySelector("#do-rep-copy-html").addEventListener("click", async () => {
        try {
          const item = new ClipboardItem({
            "text/html": new Blob([html || ""], { type: "text/html" }),
            "text/plain": new Blob([html || ""], { type: "text/plain" }),
          });
          await navigator.clipboard.write([item]);
        } catch {
          navigator.clipboard?.writeText(html || "");
        }
      });
      modalBody.querySelector("#do-rep-dl-html").addEventListener("click", () => {
        const blob = new Blob([html || ""], { type: "text/html;charset=utf-8" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `relatorio_${mode}_${dateStr}.html`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      });
    } catch (err) {
      window.alert(`Erro ao gerar relatório: ${err.message}`);
    }
  }

  function openEditEntregaModal(row) {
    if (!ctx.openModal) return;
    const modalBody = ctx.openModal({
      title: `✏️ Editar Entrega DMP — Patrimônio ${row.patrimonio}`,
      html: `
        <form id="do-dmp-edit-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px;">
          <div><label class="field-label">Patrimônio</label><input name="patrimonio" class="input mono" value="${escapeHtml(row.patrimonio || "")}" required /></div>
          <div><label class="field-label">Modelo</label><input name="modelo" class="input" value="${escapeHtml(row.modelo || "")}" /></div>
          <div><label class="field-label">Serial</label><input name="serial_number" class="input mono" value="${escapeHtml(row.serial_number || "")}" /></div>
          <div><label class="field-label">Equipamento</label><input name="equipamento" class="input" value="${escapeHtml(row.equipamento || "")}" /></div>
          <div><label class="field-label">Movimentação</label><input name="tipo_movimentacao" class="input" value="${escapeHtml(row.tipo_movimentacao || "")}" /></div>
          <div><label class="field-label">Data Entrega</label><input name="data_entrega" class="input" type="date" value="${escapeHtml(String(row.data_entrega || "").slice(0, 10))}" /></div>
          <div><label class="field-label">Chamado</label><input name="chamado" class="input mono" value="${escapeHtml(row.chamado || "")}" /></div>
          <div><label class="field-label">SSD</label><input name="ssd" class="input" value="${escapeHtml(row.ssd || "")}" /></div>
          <div><label class="field-label">Memória RAM</label><input name="memoria_ram" class="input" value="${escapeHtml(row.memoria_ram || "")}" /></div>
          <div><label class="field-label">Origem / Unidade</label><input name="origem_unidade" class="input" value="${escapeHtml(row.origem_unidade || "")}" /></div>
          <div style="grid-column:1 / -1;"><label class="field-label">Observações</label><textarea name="observacoes" class="input" rows="2">${escapeHtml(row.observacoes || "")}</textarea></div>
          <div style="grid-column:1 / -1;display:flex;gap:8px;align-items:center;">
            <span id="do-dmp-edit-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            <button type="button" id="do-dmp-del-btn" class="btn btn-danger">🗑️ Excluir</button>
            <button type="submit" class="btn btn-primary">💾 Salvar</button>
          </div>
        </form>
      `,
    });

    const form = modalBody.querySelector("#do-dmp-edit-form");
    const msgEl = modalBody.querySelector("#do-dmp-edit-msg");
    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        await apiFetch(`/api/v1/doacoes/entrega-dmp/${encodeURIComponent(row.id)}`, {
          method: "PATCH",
          requireOnline: true,
          offlineCache: false,
          body: Object.fromEntries(new FormData(form).entries()),
        });
        await fetchData();
        ctx.closeModal?.();
        renderSidebar();
        renderAll();
      } catch (err) {
        msgEl.textContent = `Erro: ${err.message}`;
      }
    });

    modalBody.querySelector("#do-dmp-del-btn").addEventListener("click", async () => {
      if (!window.confirm(`Excluir entrega do patrimônio ${row.patrimonio}?`)) return;
      try {
        await apiFetch(`/api/v1/doacoes/entrega-dmp/${encodeURIComponent(row.id)}`, {
          method: "DELETE",
          requireOnline: true,
          offlineCache: false,
        });
        await fetchData();
        ctx.closeModal?.();
        renderSidebar();
        renderAll();
      } catch (err) {
        msgEl.textContent = `Erro: ${err.message}`;
      }
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const uniq = (list, fn, first = "Todos") => [first, ...new Set(list.map(fn).filter(Boolean))].sort((a, b) => (a === first ? -1 : b === first ? 1 : a.localeCompare(b, "pt-BR")));

    if (state.activeTab === "visao_geral") {
      const movOpts = uniq(equipamentos, (r) => r.tipo_movimentacao);
      const eqOpts = uniq(equipamentos, (r) => r.equipamento);
      const modOpts = uniq(equipamentos, (r) => r.modelo);
      const anoOpts = ["Todos", ...[...new Set(equipamentos.map((r) => getYearFromDate(r.data_movimentacao)).filter(Boolean))].sort((a, b) => Number(b) - Number(a))];
      const ssdOpts = uniq(equipamentos, (r) => r.ssd);
      const ramOpts = uniq(equipamentos, (r) => r.memoria_ram);
      const dates = [...new Set(equipamentos.map((r) => String(r.data_movimentacao || "").slice(0, 10)).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d)))].sort().reverse();

      const sb = ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;">🖥️ Painel de Controle</div>
        <button id="sb-do-sync" class="btn btn-primary" type="button">🔄 Sincronizar Planilha</button>
        <button id="sb-do-cfg" class="btn" type="button">⚙️ Configurar / Enviar Planilha</button>

        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Equipamentos</div>
        <div><label class="field-label">Busca rápida</label><input id="sb-do-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Patrimônio, modelo, chamado..." /></div>
        <div><label class="field-label">Movimentação</label><select id="sb-do-mov" class="input">${movOpts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.mov ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Equipamento</label><select id="sb-do-eq" class="input">${eqOpts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.equip ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Modelo</label><select id="sb-do-mod" class="input">${modOpts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.modelo ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Ano</label><select id="sb-do-ano" class="input">${anoOpts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.ano ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">SSD / Armazenamento</label><select id="sb-do-ssd" class="input">${ssdOpts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.ssd ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Memória RAM</label><select id="sb-do-ram" class="input">${ramOpts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.ram ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <button id="sb-do-clear" class="btn" type="button">🧹 Limpar filtros</button>

        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">📋 Gerador de Texto (Preparo)</div>
        <select id="sb-do-prep-date" class="input">
          ${dates.map((d) => `<option value="${escapeHtml(d)}">${escapeHtml(formatDateBr(d))}</option>`).join("")}
        </select>
        <button id="sb-do-prep-btn" class="btn" type="button" ${dates.length ? "" : "disabled"}>📝 Gerar Texto do Chamado</button>
      `);

      sb.querySelector("#sb-do-sync")?.addEventListener("click", runSyncStream);
      sb.querySelector("#sb-do-cfg")?.addEventListener("click", openConfigModal);
      sb.querySelector("#sb-do-search")?.addEventListener("input", (e) => { state.search = e.target.value; renderAll(); });
      sb.querySelector("#sb-do-mov")?.addEventListener("change", (e) => { state.mov = e.target.value; renderAll(); });
      sb.querySelector("#sb-do-eq")?.addEventListener("change", (e) => { state.equip = e.target.value; renderAll(); });
      sb.querySelector("#sb-do-mod")?.addEventListener("change", (e) => { state.modelo = e.target.value; renderAll(); });
      sb.querySelector("#sb-do-ano")?.addEventListener("change", (e) => { state.ano = e.target.value; renderAll(); });
      sb.querySelector("#sb-do-ssd")?.addEventListener("change", (e) => { state.ssd = e.target.value; renderAll(); });
      sb.querySelector("#sb-do-ram")?.addEventListener("change", (e) => { state.ram = e.target.value; renderAll(); });
      sb.querySelector("#sb-do-clear")?.addEventListener("click", () => {
        state.mov = "Todos"; state.equip = "Todos"; state.modelo = "Todos";
        state.ano = "Todos"; state.ssd = "Todos"; state.ram = "Todos"; state.search = "";
        renderSidebar(); renderAll();
      });
      sb.querySelector("#sb-do-prep-btn")?.addEventListener("click", () => {
        openReportModal(sb.querySelector("#sb-do-prep-date").value, "preparo");
      });
    } else {
      const movOpts = uniq(entregasDmp, (r) => r.tipo_movimentacao);
      const dates = [...new Set(entregasDmp.map((r) => String(r.data_entrega || "").slice(0, 10)).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d)))].sort().reverse();

      const sb = ctx.setSidebarHtml(`
        <div style="font-weight:700;font-size:0.9rem;">📥 Entrega do DMP</div>
        <div style="font-weight:600;font-size:0.8rem;padding-top:4px;">📋 Relatório de Recebimento</div>
        <select id="sb-dmp-rep-date" class="input">
          ${dates.map((d) => `<option value="${escapeHtml(d)}">${escapeHtml(formatDateBr(d))}</option>`).join("")}
        </select>
        <button id="sb-dmp-rep-btn" class="btn btn-primary" type="button" ${dates.length ? "" : "disabled"}>📝 Gerar Relatório</button>

        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros do Histórico</div>
        <div><label class="field-label">Movimentação</label><select id="sb-dmp-mov" class="input">${movOpts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.dmpMov ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">🔎 Buscar Patrimônio / Modelo / Serial</label><input id="sb-dmp-search" class="input" type="search" value="${escapeHtml(state.dmpSearch)}" placeholder="Ex: 69501, Lenovo..." /></div>
        <button id="sb-dmp-clear" class="btn" type="button">🧹 Limpar filtros</button>
      `);

      sb.querySelector("#sb-dmp-rep-btn")?.addEventListener("click", () => {
        openReportModal(sb.querySelector("#sb-dmp-rep-date").value, "entrega_dmp");
      });
      sb.querySelector("#sb-dmp-mov")?.addEventListener("change", (e) => { state.dmpMov = e.target.value; renderAll(); });
      sb.querySelector("#sb-dmp-search")?.addEventListener("input", (e) => { state.dmpSearch = e.target.value; renderAll(); });
      sb.querySelector("#sb-dmp-clear")?.addEventListener("click", () => {
        state.dmpMov = "Todos"; state.dmpSearch = "";
        renderSidebar(); renderAll();
      });
    }
  }

  function renderAll() {
    tabVgBtn.classList.toggle("btn-primary", state.activeTab === "visao_geral");
    tabDmpBtn.classList.toggle("btn-primary", state.activeTab === "entrega_dmp");
    tabVgBtn.textContent = `📊 Visão Geral (${equipamentos.length})`;
    tabDmpBtn.textContent = `📥 Entrega do DMP (${entregasDmp.length})`;

    if (state.activeTab === "visao_geral") {
      const q = state.search.trim().toLowerCase();
      const filtered = equipamentos.filter((r) => {
        if (state.mov !== "Todos" && r.tipo_movimentacao !== state.mov) return false;
        if (state.equip !== "Todos" && r.equipamento !== state.equip) return false;
        if (state.modelo !== "Todos" && r.modelo !== state.modelo) return false;
        if (state.ano !== "Todos" && getYearFromDate(r.data_movimentacao) !== state.ano) return false;
        if (state.ssd !== "Todos" && r.ssd !== state.ssd) return false;
        if (state.ram !== "Todos" && r.memoria_ram !== state.ram) return false;
        if (!q) return true;
        return [r.patrimonio, r.modelo, r.serial_number, r.chamado, r.ssd, r.memoria_ram, r.motivo_baixa]
          .join(" ")
          .toLowerCase()
          .includes(q);
      });

      const doacoes = filtered.filter((r) => String(r.tipo_movimentacao || "").toLowerCase().includes("doa")).length;
      const baixas = filtered.filter((r) => String(r.tipo_movimentacao || "").toLowerCase().includes("baix")).length;

      kpiMount.innerHTML = buildKpiGridHtml([
        { label: "Total (Filtrados / Base)", valueHtml: `${filtered.length} <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${equipamentos.length}</span>`, sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : "Online • FastAPI" },
        { label: "Doações", value: doacoes, color: "var(--accent-ok)", sub: "Movimentações de doação" },
        { label: "Baixas", value: baixas, color: "var(--warning-color)", sub: "Equipamentos baixados" },
        { label: "Entregas DMP", value: entregasDmp.length, color: "var(--info-color)", sub: "Recebidos na Bancada" },
      ]);

      const countBy = (fn) => {
        const m = new Map();
        for (const r of filtered) {
          const k = fn(r) || "Não informado";
          m.set(k, (m.get(k) || 0) + 1);
        }
        return [...m.entries()].sort((a, b) => b[1] - a[1]);
      };

      const movChart = buildBarChartHtml("📊 Distribuição por Movimentação", countBy((r) => r.tipo_movimentacao), "#10b981");
      const yearChart = buildBarChartHtml("📅 Histórico por Ano", countBy((r) => getYearFromDate(r.data_movimentacao)).sort((a, b) => a[0].localeCompare(b[0])), "#3b82f6");

      bodyEl.innerHTML = `
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px;margin-bottom:14px;">
          ${movChart}${yearChart}
        </div>
        <div class="section-header">
          <h2 class="section-title">📋 Detalhamento dos Equipamentos (${filtered.length})</h2>
          <button id="do-csv-vg" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="do-vg-tbl"></div>
      `;

      bodyEl.querySelector("#do-csv-vg").addEventListener("click", () => {
        downloadCsv(
          `doacoes_redistribuicao_${Date.now()}.csv`,
          ["Patrimônio", "Equipamento", "Modelo", "Serial", "Movimentação", "Data", "Chamado", "SSD", "RAM", "Motivo"],
          filtered.map((r) => [r.patrimonio, r.equipamento, r.modelo, r.serial_number, r.tipo_movimentacao, r.data_movimentacao, r.chamado, r.ssd, r.memoria_ram, r.motivo_baixa])
        );
      });

      mountPaginatedTable(bodyEl.querySelector("#do-vg-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhum equipamento encontrado para os filtros aplicados.",
        pageSize: 50,
        columns: [
          { label: "Patrimônio", render: (r) => `<td class="mono"><strong>${escapeHtml(r.patrimonio || "—")}</strong></td>` },
          { label: "Equipamento", render: (r) => `<td>${escapeHtml(r.equipamento || "—")}</td>` },
          { label: "Modelo", render: (r) => `<td>${escapeHtml(r.modelo || "—")}</td>` },
          { label: "Movimentação", render: (r) => `<td><span class="nav-badge">${escapeHtml(r.tipo_movimentacao || "—")}</span></td>` },
          { label: "Data", render: (r) => `<td class="mono">${escapeHtml(formatDateBr(r.data_movimentacao))}</td>` },
          { label: "Chamado", render: (r) => `<td class="mono">${escapeHtml(r.chamado || "—")}</td>` },
          { label: "SSD", render: (r) => `<td>${escapeHtml(r.ssd || "—")}</td>` },
          { label: "RAM", render: (r) => `<td>${escapeHtml(r.memoria_ram || "—")}</td>` },
        ],
      });
    } else {
      const q = state.dmpSearch.trim().toLowerCase();
      const filtered = entregasDmp.filter((r) => {
        if (state.dmpMov !== "Todos" && r.tipo_movimentacao !== state.dmpMov) return false;
        if (!q) return true;
        return [r.patrimonio, r.modelo, r.serial_number, r.chamado, r.origem_unidade, r.observacoes]
          .join(" ")
          .toLowerCase()
          .includes(q);
      });

      kpiMount.innerHTML = buildKpiGridHtml([
        { label: "Recebimentos (Filtrados / Total)", valueHtml: `${filtered.length} <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${entregasDmp.length}</span>`, sub: "Entregas DMP na Bancada" },
        { label: "Equipamentos (Base Doações)", value: equipamentos.length, color: "var(--info-color)", sub: "Planilha consolidada" },
      ]);

      bodyEl.innerHTML = `
        <div class="card" style="background:var(--bg-dark);padding:14px;margin-bottom:14px;">
          <div style="font-weight:700;font-size:0.9rem;margin-bottom:6px;">🔍 Registrar Nova Entrega do DMP (Conferência AD / SCCM)</div>
          <p class="muted" style="margin:0 0 8px;font-size:0.8rem;">Cole os números de patrimônio (um por linha, vírgula ou espaço) para cruzar com AD/SCCM antes de gravar:</p>
          <textarea id="dmp-paste-input" class="input mono" rows="3" placeholder="Ex:&#10;69501&#10;69502, 69503"></textarea>
          <div style="display:flex;gap:8px;margin-top:8px;flex-wrap:wrap;align-items:center;">
            <button id="dmp-check-btn" class="btn btn-primary" type="button">🔍 Conferir Patrimônios no AD / SCCM</button>
            <button id="dmp-save-checked-btn" class="btn" type="button" ${checkedDmpRows.length ? "" : "disabled"}>💾 Gravar Entrega (${checkedDmpRows.length})</button>
            <span id="dmp-check-msg" class="muted" style="font-size:0.8rem;"></span>
          </div>
          <div id="dmp-check-preview" style="margin-top:10px;"></div>
        </div>

        <div class="section-header">
          <h2 class="section-title">📦 Histórico de Equipamentos Recebidos do DMP (${filtered.length})</h2>
          <button id="do-csv-dmp" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="do-dmp-tbl"></div>
      `;

      const checkMsg = bodyEl.querySelector("#dmp-check-msg");
      const previewEl = bodyEl.querySelector("#dmp-check-preview");
      const saveBtn = bodyEl.querySelector("#dmp-save-checked-btn");

      function renderCheckedPreview() {
        saveBtn.disabled = !checkedDmpRows.length;
        saveBtn.textContent = `💾 Gravar Entrega (${checkedDmpRows.length})`;
        if (!checkedDmpRows.length) {
          previewEl.innerHTML = "";
          return;
        }
        mountPaginatedTable(previewEl, {
          rows: checkedDmpRows,
          pageSize: 25,
          columns: [
            { label: "Patrimônio", render: (r) => `<td class="mono"><strong>${escapeHtml(r.patrimonio || "—")}</strong></td>` },
            { label: "Modelo", render: (r) => `<td>${escapeHtml(r.modelo || r.model || "—")}</td>` },
            { label: "Hostname", render: (r) => `<td class="mono">${escapeHtml(r.hostname || r.name || "—")}</td>` },
            { label: "Unidade / OU", render: (r) => `<td>${escapeHtml(r.origem_unidade || r.ou || "—")}</td>` },
            { label: "Usuário Ant.", render: (r) => `<td>${escapeHtml(r.usuario_anterior || r.last_logon_user || "—")}</td>` },
          ],
        });
      }
      renderCheckedPreview();

      bodyEl.querySelector("#dmp-check-btn").addEventListener("click", async () => {
        const raw = bodyEl.querySelector("#dmp-paste-input").value.trim();
        if (!raw) {
          checkMsg.textContent = "Informe ao menos um patrimônio.";
          return;
        }
        checkMsg.textContent = "Consultando AD / SCCM...";
        try {
          const res = await apiFetch("/api/v1/doacoes/entrega-dmp/check", {
            method: "POST",
            requireOnline: true,
            offlineCache: false,
            body: { patrimonios: raw },
          });
          checkedDmpRows = Array.isArray(res.data?.items) ? res.data.items : [];
          checkMsg.textContent = `✅ ${checkedDmpRows.length} patrimônio(s) conferido(s)!`;
          renderCheckedPreview();
        } catch (err) {
          checkMsg.textContent = `Erro: ${err.message}`;
        }
      });

      saveBtn.addEventListener("click", async () => {
        if (!checkedDmpRows.length) return;
        const today = new Date().toISOString().slice(0, 10);
        const records = checkedDmpRows.map((r) => ({
          patrimonio: r.patrimonio || "",
          modelo: r.modelo || r.model || "",
          serial_number: r.serial_number || "",
          equipamento: r.equipamento || "Notebook",
          tipo_movimentacao: "Doação",
          data_entrega: today,
          origem_unidade: r.origem_unidade || r.ou || "",
          usuario_anterior: r.usuario_anterior || r.last_logon_user || "",
          hostname: r.hostname || r.name || "",
        }));
        checkMsg.textContent = "Gravando entrega...";
        try {
          const res = await apiFetch("/api/v1/doacoes/entrega-dmp", {
            method: "POST",
            requireOnline: true,
            offlineCache: false,
            body: { records },
          });
          checkedDmpRows = [];
          checkMsg.textContent = `🎉 ${res.data?.saved || 0} registro(s) gravado(s)!`;
          await fetchData();
          renderSidebar();
          renderAll();
        } catch (err) {
          checkMsg.textContent = `Erro: ${err.message}`;
        }
      });

      bodyEl.querySelector("#do-csv-dmp").addEventListener("click", () => {
        downloadCsv(
          `entregas_dmp_${Date.now()}.csv`,
          ["Patrimônio", "Equipamento", "Modelo", "Serial", "Movimentação", "Data Entrega", "Chamado", "Origem"],
          filtered.map((r) => [r.patrimonio, r.equipamento, r.modelo, r.serial_number, r.tipo_movimentacao, r.data_entrega, r.chamado, r.origem_unidade])
        );
      });

      const tblMount = bodyEl.querySelector("#do-dmp-tbl");
      mountPaginatedTable(tblMount, {
        rows: filtered,
        emptyMessage: "Nenhuma entrega DMP registrada.",
        pageSize: 25,
        columns: [
          { label: "Ação", render: (r) => `<td><button type="button" class="btn btn-sm" data-dmp-edit="${escapeHtml(r.id)}">✏️ Editar</button></td>` },
          { label: "Patrimônio", render: (r) => `<td class="mono"><strong>${escapeHtml(r.patrimonio || "—")}</strong></td>` },
          { label: "Equipamento", render: (r) => `<td>${escapeHtml(r.equipamento || "—")}</td>` },
          { label: "Modelo", render: (r) => `<td>${escapeHtml(r.modelo || "—")}</td>` },
          { label: "Movimentação", render: (r) => `<td><span class="nav-badge">${escapeHtml(r.tipo_movimentacao || "—")}</span></td>` },
          { label: "Data", render: (r) => `<td class="mono">${escapeHtml(formatDateBr(r.data_entrega))}</td>` },
          { label: "Chamado", render: (r) => `<td class="mono">${escapeHtml(r.chamado || "—")}</td>` },
          { label: "Origem", render: (r) => `<td>${escapeHtml(r.origem_unidade || "—")}</td>` },
        ],
      });

      tblMount.addEventListener("click", (e) => {
        const btn = e.target.closest("button[data-dmp-edit]");
        if (!btn) return;
        const found = filtered.find((r) => String(r.id) === String(btn.dataset.dmpEdit));
        if (found) openEditEntregaModal(found);
      });
    }
  }

  [tabVgBtn, tabDmpBtn].forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.dotab;
      renderSidebar();
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
