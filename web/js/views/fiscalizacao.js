/**
 * View dedicada: Fiscalização de Contratos & Processos SAJ — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/fiscalizacao.py:
 * - KPIs peculiares por Fiscal (cards centralizados com borda #ff4b4b mostrando total + Titular / Suplente)
 * - Sidebar: Filtrar por Fiscal, Busca (Nº SAJ, Objeto, Contrato), 🔄 Sincronizar Planilha (SSE)
 *   e ⚙️ Configurar / Enviar Planilha (SharePoint + upload Excel)
 * - 4 subabas:
 *   1) 📋 Indicações de Fiscais (paginada + CSV)
 *   2) 📈 Gráficos & Estatísticas (Titularidades, Suplências, Carga Total, Agrupamento por Objeto)
 *   3) 📰 Publicações & Portarias (clicar na linha abre modal consultando API pública do MPMS com destaque verde nos fiscais + PDF)
 *   4) 📊 Tabela Contadora
 */

import { apiFetch } from "../api.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

function shortFiscalName(fullName) {
  const parts = String(fullName || "").trim().split(/\s+/).filter(Boolean);
  if (parts.length <= 1) return parts[0] || "Fiscal";
  return `${parts[0]} ${parts[parts.length - 1]}`;
}

function formatDateBr(raw) {
  const m = String(raw || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(raw || "—");
}

function categorizeObjeto(desc) {
  const d = String(desc || "").toLowerCase();
  if (d.includes("monitor")) return "🖥️ Monitores";
  if (d.includes("desktop") || d.includes("computador")) return "💻 Desktops / Computadores";
  if (d.includes("fone") || d.includes("headset")) return "🎧 Fones / Headsets";
  if (d.includes("webcam") || d.includes("mouse") || d.includes("teclado")) return "🖱️ Periféricos (Webcam/Mouse/Teclado)";
  if (d.includes("notebook") || d.includes("laptop")) return "💻 Notebooks";
  if (d.includes("telefone") || d.includes("ramal")) return "📞 Telefonia / Ramais";
  if (d.includes("hd") || d.includes("ssd")) return "💾 Armazenamento (HD/SSD)";
  if (d.includes("internet") || d.includes("satélite") || d.includes("satelite")) return "📡 Internet / Conectividade";
  if (d.includes("scanner") || d.includes("impress")) return "🖨️ Scanners / Impressão";
  if (d.includes("tablet")) return "📱 Tablets";
  return "📦 Outros Suprimentos / Serviços";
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

function highlightNamesHtml(text, names) {
  let safe = escapeHtml(text || "");
  for (const name of names || []) {
    const clean = String(name || "").trim();
    if (clean.length <= 3) continue;
    const escapedName = escapeHtml(clean).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    safe = safe.replace(
      new RegExp(escapedName, "gi"),
      (match) => `<strong style="color:#00e676;background:rgba(0,230,118,0.14);padding:1px 4px;border-radius:4px;">🟢 ${match}</strong>`
    );
  }
  return safe;
}

function buildBarChartHtml(title, entries, barColor = "#3b82f6") {
  if (!entries.length) return "";
  const maxVal = Math.max(1, ...entries.map(([, v]) => v));
  return `
    <div class="card" style="background:var(--bg-dark);padding:14px;">
      <div style="font-weight:700;font-size:0.86rem;margin-bottom:10px;">${escapeHtml(title)}</div>
      <div style="display:flex;flex-direction:column;gap:7px;">
        ${entries
          .map(([label, val]) => {
            const pct = Math.max(2, Math.round((val / maxVal) * 100));
            return `
              <div style="display:grid;grid-template-columns:minmax(140px,220px) 1fr 40px;gap:8px;align-items:center;font-size:0.78rem;">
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

export async function renderFiscalizacao(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Fiscalização de Contratos...</div>`;

  let indicacoes = [];
  let publicacoes = [];
  let contador = [];
  let fiscaisFoco = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/fiscalizacao", { offlineCache: true });
    indicacoes = Array.isArray(res.data?.indicacoes) ? res.data.indicacoes : [];
    publicacoes = Array.isArray(res.data?.publicacoes) ? res.data.publicacoes : [];
    contador = Array.isArray(res.data?.contador) ? res.data.contador : [];
    fiscaisFoco = Array.isArray(res.data?.fiscais_foco) ? res.data.fiscais_foco : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar fiscalização: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const state = {
    activeTab: "indicacoes", // "indicacoes" | "graficos" | "publicacoes" | "contadora"
    fiscal: "Todos",
    search: "",
  };

  container.innerHTML = `
    <div id="fi-sync-log-mount"></div>
    <section>
      <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:6px;margin-bottom:8px;">
        <h2 class="section-title" style="margin:0;">📊 Resumo de Contratos por Fiscal</h2>
        <span id="fi-source-hint" class="muted" style="font-size:0.74rem;">${fromCache ? `Cache (${escapeHtml(formatRelativeTime(savedAt))})` : "Atualizado do servidor"}</span>
      </div>
      <div id="fi-kpi-mount" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;"></div>
    </section>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-fitab="indicacoes" id="fi-tab-ind">📋 Indicações de Fiscais</button>
        <button class="btn" data-fitab="graficos" id="fi-tab-graf">📈 Gráficos &amp; Estatísticas</button>
        <button class="btn" data-fitab="publicacoes" id="fi-tab-pub">📰 Publicações &amp; Portarias</button>
        <button class="btn" data-fitab="contadora" id="fi-tab-cont">📊 Tabela Contadora</button>
      </div>
    </section>

    <section class="card" id="fi-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#fi-sync-log-mount"), {
    title: "🔄 Sincronização da Planilha de Fiscalização",
  });
  const kpiMount = container.querySelector("#fi-kpi-mount");
  const bodyEl = container.querySelector("#fi-body");
  const tabBtns = container.querySelectorAll("button[data-fitab]");

  function runSyncStream() {
    syncAcc.runStream("/api/v1/fiscalizacao/sync/stream", {
      startMessage: "Sincronizando planilha de Fiscalização...",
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
      const cfg = await apiFetch("/api/v1/fiscalizacao/config", { requireOnline: true, offlineCache: false });
      spUrl = cfg.data?.sharepoint_url || "";
    } catch {
      spUrl = "";
    }
    const safeSp = /^https?:\/\//i.test(spUrl) ? spUrl : "";

    const modalBody = ctx.openModal({
      title: "⚙️ Configurar / Enviar Planilha de Fiscalização",
      html: `
        <form id="fi-cfg-link-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">🌐 Link SharePoint / Atualizar Online</div>
          <input name="sharepoint_url" class="input" value="${escapeHtml(spUrl)}" placeholder="https://...sharepoint.com/..." />
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
            <span id="fi-cfg-link-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            ${safeSp ? `<a class="btn" href="${escapeHtml(safeSp)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">Abrir SharePoint ↗</a>` : ""}
            <button type="submit" class="btn">💾 Salvar Link</button>
            <button type="button" id="fi-cfg-sync-now" class="btn btn-primary">🚀 Salvar e Sincronizar</button>
          </div>
        </form>

        <form id="fi-cfg-up-form" class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
          <div style="font-weight:700;font-size:0.86rem;">📥 Envio Direto de Planilha (.xlsx / .xls)</div>
          <input name="file" class="input" type="file" accept=".xlsx,.xls" required />
          <div style="display:flex;gap:8px;align-items:center;">
            <span id="fi-cfg-up-msg" class="muted" style="font-size:0.78rem;margin-right:auto;"></span>
            <button type="submit" class="btn btn-primary">⚡ Processar e Gravar no Banco</button>
          </div>
        </form>
      `,
    });

    const linkForm = modalBody.querySelector("#fi-cfg-link-form");
    const linkMsg = modalBody.querySelector("#fi-cfg-link-msg");
    linkForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        await apiFetch("/api/v1/fiscalizacao/config", {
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
    modalBody.querySelector("#fi-cfg-sync-now").addEventListener("click", async () => {
      try {
        await apiFetch("/api/v1/fiscalizacao/config", {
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

    const upForm = modalBody.querySelector("#fi-cfg-up-form");
    const upMsg = modalBody.querySelector("#fi-cfg-up-msg");
    upForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      upMsg.textContent = "Processando abas 'Indicações', 'Publicações' e 'Contador'...";
      try {
        const res = await fetch("/api/v1/fiscalizacao/upload", {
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

  async function openPortariaModal(portariaNome, fiscalTitular, fiscalSuplente) {
    if (!ctx.openModal) return;
    if (!portariaNome) {
      window.alert("Essa linha não possui uma portaria para consultar.");
      return;
    }

    const modalBody = ctx.openModal({
      title: `📄 Detalhes da Portaria — MPMS`,
      html: `<div class="muted">Consultando <code>${escapeHtml(portariaNome)}</code> na API pública do MPMS...</div>`,
    });

    try {
      const res = await apiFetch(
        `/api/v1/fiscalizacao/portaria-consulta?nome=${encodeURIComponent(portariaNome)}`,
        { requireOnline: true, offlineCache: false }
      );
      const atos = Array.isArray(res.data?.atos) ? res.data.atos : [];
      if (!atos.length) {
        modalBody.innerHTML = `<div class="card" style="padding:12px;">⚠️ Nenhum resultado encontrado no MPMS para <code>${escapeHtml(portariaNome)}</code>.</div>`;
        return;
      }

      const highlightNames = [fiscalTitular, fiscalSuplente].filter(Boolean);
      modalBody.innerHTML = `
        <div class="muted" style="font-size:0.8rem;">✅ <strong>${res.data.total || atos.length}</strong> resultado(s) encontrado(s) para <code>${escapeHtml(portariaNome)}</code>.</div>
        ${atos
          .map((ato) => {
            const safePdf = /^https?:\/\//i.test(String(ato.pdf_url || "").trim()) ? String(ato.pdf_url).trim() : "";
            return `
              <div class="card" style="padding:12px;display:flex;flex-direction:column;gap:8px;">
                <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:8px;font-size:0.82rem;">
                  <div><span class="muted">Número do Ato:</span><br/><strong class="mono">${escapeHtml(ato.numero)}</strong></div>
                  <div><span class="muted">Data do Ato:</span><br/>${escapeHtml(ato.data_ato)}</div>
                  <div><span class="muted">Publicação:</span><br/>${escapeHtml(ato.data_publicacao)}</div>
                  <div><span class="muted">Origem:</span><br/>${escapeHtml(ato.origem)}</div>
                  <div><span class="muted">Tipo / Subtipo:</span><br/>${escapeHtml(ato.tipo)} / ${escapeHtml(ato.subtipo)}</div>
                  ${ato.setor ? `<div><span class="muted">Setor:</span><br/>${escapeHtml(ato.setor)}</div>` : ""}
                </div>
                ${
                  ato.descricao
                    ? `<details open class="card" style="padding:10px;background:var(--bg-dark);">
                        <summary style="cursor:pointer;font-weight:700;font-size:0.84rem;">📝 Portaria nº ${escapeHtml(ato.numero)} (Descrição)</summary>
                        <div style="margin-top:8px;font-size:0.84rem;white-space:pre-wrap;line-height:1.55;">${highlightNamesHtml(ato.descricao, highlightNames)}</div>
                      </details>`
                    : ""
                }
                ${
                  safePdf
                    ? `<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;padding-top:4px;">
                        <span class="muted" style="font-size:0.78rem;">📎 ${escapeHtml(ato.pdf_nome || "Anexo PDF")}</span>
                        <a class="btn btn-primary btn-sm" href="${escapeHtml(safePdf)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">⬇️ Baixar / Abrir PDF ↗</a>
                      </div>`
                    : ""
                }
              </div>
            `;
          })
          .join("")}
      `;
    } catch (err) {
      modalBody.innerHTML = `<p class="auth-error">Erro ao consultar portaria: ${escapeHtml(err.message)}</p>`;
    }
  }

  function renderFiscalKpis() {
    if (!fiscaisFoco.length) {
      kpiMount.innerHTML = "";
      return;
    }
    kpiMount.innerHTML = fiscaisFoco
      .map((fiscal) => {
        const countTitular = indicacoes.filter((r) => String(r["Fiscal titular"] || "").trim() === fiscal).length;
        const countSuplente = indicacoes.filter((r) => String(r["Fiscal suplente"] || "").trim() === fiscal).length;
        const total = countTitular + countSuplente;
        const isActive = state.fiscal === fiscal;
        return `
          <div class="card" data-kpi-fiscal="${escapeHtml(fiscal)}" style="text-align:center;cursor:pointer;border:1.5px solid #ff4b4b;background:${isActive ? "rgba(255,75,75,0.14)" : "var(--card-bg)"};padding:14px;" title="Clique para filtrar por ${escapeHtml(fiscal)}">
            <div style="font-size:0.82rem;font-weight:700;color:#ff4b4b;margin-bottom:4px;">👤 ${escapeHtml(shortFiscalName(fiscal))}</div>
            <div style="font-size:1.75rem;font-weight:800;line-height:1.1;">${total}</div>
            <div class="muted" style="font-size:0.72rem;margin-top:2px;">processos</div>
            <div style="display:flex;justify-content:space-around;margin-top:10px;padding-top:8px;border-top:1px solid var(--card-border);font-size:0.78rem;">
              <span>📌 Titular: <strong>${countTitular}</strong></span>
              <span>🔄 Suplente: <strong>${countSuplente}</strong></span>
            </div>
          </div>
        `;
      })
      .join("");

    // Clicar no card alterna filtro pelo fiscal
    kpiMount.querySelectorAll("[data-kpi-fiscal]").forEach((card) => {
      card.addEventListener("click", () => {
        const f = card.dataset.kpiFiscal;
        state.fiscal = state.fiscal === f ? "Todos" : f;
        renderSidebar();
        renderAll();
      });
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const opcoes = ["Todos", ...fiscaisFoco];
    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">⚙️ Ações e Sincronização</div>
      <button id="sb-fi-sync" class="btn btn-primary" type="button">🔄 Sincronizar Planilha</button>
      <button id="sb-fi-cfg" class="btn" type="button">⚙️ Configurar / Enviar Planilha</button>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Contratos</div>
      <div>
        <label class="field-label" for="sb-fi-fiscal">👤 Filtrar por Fiscal</label>
        <select id="sb-fi-fiscal" class="input">
          ${opcoes.map((f) => `<option value="${escapeHtml(f)}" ${f === state.fiscal ? "selected" : ""}>${escapeHtml(f)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-fi-search">🔍 Buscar por Nº SAJ, Objeto ou Contrato</label>
        <input id="sb-fi-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Ex: 02.2024, monitor, notebook..." />
      </div>
      <button id="sb-fi-clear" class="btn" type="button">🧹 Limpar filtros</button>
    `);

    sb.querySelector("#sb-fi-sync")?.addEventListener("click", runSyncStream);
    sb.querySelector("#sb-fi-cfg")?.addEventListener("click", openConfigModal);
    sb.querySelector("#sb-fi-fiscal")?.addEventListener("change", (e) => {
      state.fiscal = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-fi-search")?.addEventListener("input", (e) => {
      state.search = e.target.value;
      renderAll();
    });
    sb.querySelector("#sb-fi-clear")?.addEventListener("click", () => {
      state.fiscal = "Todos";
      state.search = "";
      renderSidebar();
      renderAll();
    });
  }

  function applyFilters(rows) {
    const q = state.search.trim().toLowerCase();
    return rows.filter((r) => {
      if (state.fiscal !== "Todos") {
        const tit = String(r["Fiscal titular"] || "").trim();
        const sup = String(r["Fiscal suplente"] || "").trim();
        if (tit !== state.fiscal && sup !== state.fiscal) return false;
      }
      if (!q) return true;
      return Object.values(r).join(" ").toLowerCase().includes(q);
    });
  }

  function renderAll() {
    renderFiscalKpis();
    tabBtns.forEach((b) => b.classList.toggle("btn-primary", b.dataset.fitab === state.activeTab));

    if (state.activeTab === "indicacoes") {
      const filtered = applyFilters(indicacoes);
      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">📋 Processos e Indicações (${filtered.length} registros)</h2>
          <button id="fi-csv-ind" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="fi-ind-tbl"></div>
      `;
      bodyEl.querySelector("#fi-csv-ind").addEventListener("click", () => {
        const cols = indicacoes.length ? Object.keys(indicacoes[0]) : [];
        downloadCsv(`contratos_fiscais_${Date.now()}.csv`, cols, filtered.map((r) => cols.map((c) => r[c] ?? "")));
      });
      mountPaginatedTable(bodyEl.querySelector("#fi-ind-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhum registro encontrado para os filtros selecionados.",
        pageSize: 25,
      });
    } else if (state.activeTab === "graficos") {
      const compMap = new Map();
      const ensure = (name) => {
        if (!compMap.has(name)) compMap.set(name, { titular: 0, suplente: 0 });
        return compMap.get(name);
      };
      for (const r of indicacoes) {
        const t = String(r["Fiscal titular"] || "").trim();
        const s = String(r["Fiscal suplente"] || "").trim();
        if (t) ensure(t).titular += 1;
        if (s) ensure(s).suplente += 1;
      }
      const compEntries = [...compMap.entries()].sort((a, b) => (b[1].titular + b[1].suplente) - (a[1].titular + a[1].suplente));

      const objMap = new Map();
      for (const r of indicacoes) {
        const cat = categorizeObjeto(r.Objeto);
        objMap.set(cat, (objMap.get(cat) || 0) + 1);
      }
      const objEntries = [...objMap.entries()].sort((a, b) => b[1] - a[1]);

      bodyEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">📈 Visão Geral da Carga de Trabalho dos Fiscais</h2>
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(290px,1fr));gap:12px;margin-top:12px;">
          ${buildBarChartHtml("📌 Distribuição de Titularidades", compEntries.map(([k, v]) => [shortFiscalName(k), v.titular]), "#ff4b4b")}
          ${buildBarChartHtml("🔄 Distribuição de Suplências", compEntries.map(([k, v]) => [shortFiscalName(k), v.suplente]), "#3b82f6")}
          ${buildBarChartHtml("📊 Carga Total Comparativa", compEntries.map(([k, v]) => [shortFiscalName(k), v.titular + v.suplente]), "#10b981")}
        </div>
        <h2 class="section-title" style="margin-top:20px;">📦 Agrupamento por Tipo de Objeto / Equipamento</h2>
        <div style="margin-top:10px;">
          ${buildBarChartHtml("Quantidade de Processos por Categoria", objEntries, "#8b5cf6")}
        </div>
      `;
    } else if (state.activeTab === "publicacoes") {
      const filtered = applyFilters(publicacoes);
      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title" style="margin:0;">📰 Publicações em Diário Oficial &amp; Portarias (${filtered.length})</h2>
            <div class="muted" style="font-size:0.78rem;">Clique em qualquer linha ou no botão <strong>📖 Consultar</strong> para abrir a portaria no MPMS com destaque nos fiscais.</div>
          </div>
          <button id="fi-csv-pub" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="fi-pub-tbl"></div>
      `;
      bodyEl.querySelector("#fi-csv-pub").addEventListener("click", () => {
        const cols = publicacoes.length ? Object.keys(publicacoes[0]) : [];
        downloadCsv(`publicacoes_fiscais_${Date.now()}.csv`, cols, filtered.map((r) => cols.map((c) => r[c] ?? "")));
      });
      const tblMount = bodyEl.querySelector("#fi-pub-tbl");
      mountPaginatedTable(tblMount, {
        rows: filtered,
        emptyMessage: "Nenhuma publicação/portaria encontrada.",
        pageSize: 25,
        columns: [
          {
            label: "Ação",
            render: (r) => {
              const idx = filtered.indexOf(r);
              return `<td><button type="button" class="btn btn-sm" data-pub-idx="${idx}" style="white-space:nowrap;">📖 Consultar</button></td>`;
            },
          },
          { label: "Nº SAJ", render: (r) => `<td class="mono">${escapeHtml(r["nº Saj"] || "—")}</td>` },
          { label: "Fiscal Titular", render: (r) => `<td>${escapeHtml(r["Fiscal titular"] || "—")}</td>` },
          { label: "Fiscal Suplente", render: (r) => `<td>${escapeHtml(r["Fiscal suplente"] || "—")}</td>` },
          { label: "Objeto / Empenho", render: (r) => `<td>${escapeHtml(r.Objeto || "—")}</td>` },
          { label: "Portaria", render: (r) => `<td><strong>${escapeHtml(r.Portaria || "—")}</strong></td>` },
          { label: "Data Portaria", render: (r) => `<td class="mono">${escapeHtml(formatDateBr(r["Data Portaria"]))}</td>` },
        ],
      });
      tblMount.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-pub-idx]") || e.target.closest("tbody tr")?.querySelector("button[data-pub-idx]");
        if (!btn) return;
        const row = filtered[Number(btn.dataset.pubIdx)];
        if (row) openPortariaModal(row.Portaria, row["Fiscal titular"], row["Fiscal suplente"]);
      });
      tblMount.querySelectorAll("tbody tr").forEach((tr) => { tr.style.cursor = "pointer"; });
    } else {
      bodyEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">📊 Tabela de Contagem Geral</h2>
        <div id="fi-cont-tbl"></div>
      `;
      mountPaginatedTable(bodyEl.querySelector("#fi-cont-tbl"), {
        rows: contador,
        emptyMessage: "Aba Contador indisponível ou vazia na planilha.",
        pageSize: 25,
      });
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.fitab;
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
