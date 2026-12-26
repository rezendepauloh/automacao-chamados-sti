/**
 * View dedicada: Gestão de Impressoras & Dispositivos (PaperCut) — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/impressoras.py:
 * - Sidebar: 🔄 Sincronizar Impressoras (SSE), Busca, Servidor, Tipo de Ativo, Status,
 *   Localização (multi-select), Fabricante / Modelo (multi-select) e Limpar filtros
 * - 5 KPIs: Total de Ativos, Filas de Impressão, MFDs, Dispositivos OK e Alertas / Erro
 * - 2 subabas:
 *   1) 📋 Tabela Completa (paginação, links IPv4 clicáveis, CSV e clique na linha → modal)
 *   2) 📊 Gráficos & Estatísticas (Tipo, Status, Servidor e Top Modelos)
 * - Modal "🖨️ Ficha Técnica do Ativo / Impressora" com 🌐 Interface Web e 📡 Testar Ping
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatDateTimeBr, formatRelativeTime } from "../format.js";

const IPV4_RE = /^(\d{1,3}\.){3}\d{1,3}$/;
const OK_STATUSES = new Set(["ok", "online", "ativo", "ready", "pronto"]);

function getPrinterUrl(ipRaw) {
  const s = String(ipRaw || "").trim();
  if (!s) return "";
  if (IPV4_RE.test(s)) return `https://${s}`;
  if (s.startsWith("http://") || s.startsWith("https://")) return s;
  return "";
}

function getCleanIp(ipRaw) {
  return String(ipRaw || "").replace(/^https?:\/\//i, "").trim().split("/")[0];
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

function checkboxGroupHtml(group, values, selectedSet) {
  if (!values.length) return `<span class="muted" style="font-size:0.76rem;">Sem opções</span>`;
  return values
    .map(
      (v) => `
      <label style="display:flex;align-items:center;gap:6px;font-size:0.76rem;cursor:pointer;padding:2px 0;">
        <input type="checkbox" data-imp-group="${group}" value="${escapeHtml(v)}" ${selectedSet.has(v) ? "checked" : ""} />
        <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="${escapeHtml(v)}">${escapeHtml(v)}</span>
      </label>`
    )
    .join("");
}

function buildBarChartHtml(title, entries, barColor = "#3b82f6", limit = 12) {
  if (!entries.length) return "";
  const slice = entries.slice(0, limit);
  const maxVal = Math.max(1, ...slice.map(([, v]) => v));
  return `
    <div class="card" style="background:var(--bg-dark);padding:14px;">
      <div style="font-weight:700;font-size:0.86rem;margin-bottom:10px;">${escapeHtml(title)}</div>
      <div style="display:flex;flex-direction:column;gap:7px;">
        ${slice
          .map(([label, val]) => {
            const pct = Math.max(2, Math.round((val / maxVal) * 100));
            return `
              <div style="display:grid;grid-template-columns:minmax(120px,190px) 1fr 48px;gap:8px;align-items:center;font-size:0.78rem;">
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

export async function renderImpressoras(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Impressoras (PaperCut)...</div>`;

  let items = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/impressoras");
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar Impressoras: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const state = {
    activeTab: "tabela", // "tabela" | "graficos"
    search: "",
    servidor: "Todos",
    tipo: "Todos",
    status: "Todos",
    selLocais: new Set(),
    selModelos: new Set(),
  };

  container.innerHTML = `
    <div id="imp-sync-log-mount"></div>
    <div id="imp-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-imptab="tabela" id="imp-tab-tbl">📋 Tabela Completa</button>
        <button class="btn" data-imptab="graficos" id="imp-tab-graf">📊 Gráficos &amp; Estatísticas</button>
      </div>
    </section>

    <section class="card" id="imp-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#imp-sync-log-mount"), {
    title: "🔄 Sincronização do PaperCut (Impressoras)",
  });
  const kpiMount = container.querySelector("#imp-kpi-mount");
  const bodyEl = container.querySelector("#imp-body");
  const tabBtns = container.querySelectorAll("button[data-imptab]");

  function openPrinterModal(p) {
    if (!ctx.openModal) return;
    const urlWeb = getPrinterUrl(p.ip_host);
    const cleanIp = getCleanIp(p.ip_host);
    const canPing = Boolean(cleanIp && (IPV4_RE.test(cleanIp) || urlWeb));

    const modalBody = ctx.openModal({
      title: `🖨️ ${p.nome || "Impressora"}`,
      html: `
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">📌 Tipo de Ativo:</span><br/><strong>${escapeHtml(p.tipo || "—")}</strong></div>
          <div><span class="muted">🟢 Status:</span><br/><span class="nav-badge">${escapeHtml(p.status || "—")}</span></div>
          <div><span class="muted">🏢 Localização:</span><br/>${escapeHtml(p.localizacao || "—")}</div>
          <div><span class="muted">⚙️ Modelo / Fabricante:</span><br/>${escapeHtml(p.modelo || "—")}</div>
          <div><span class="muted">🖥️ Servidor:</span><br/><span class="mono">${escapeHtml(p.servidor || "—")}</span></div>
          <div><span class="muted">📊 Páginas Impressas:</span><br/><strong class="mono">${Number(p.total_paginas || 0).toLocaleString("pt-BR")}</strong></div>
          <div><span class="muted">🕒 Atualizado em:</span><br/>${escapeHtml(p.data_atualizacao ? formatDateTimeBr(p.data_atualizacao) : "—")}</div>
          <div><span class="muted">🌐 IP / Hostname:</span><br/><span class="mono">${escapeHtml(p.ip_host || "Não cadastrado")}</span></div>
        </div>

        ${
          canPing
            ? `<div class="card" style="padding:12px;display:flex;flex-direction:column;gap:10px;">
                <div style="display:flex;gap:8px;flex-wrap:wrap;">
                  ${urlWeb ? `<a class="btn btn-primary" href="${escapeHtml(urlWeb)}" target="_blank" rel="noopener noreferrer" style="flex:1;text-decoration:none;">🌐 Interface Web ↗</a>` : ""}
                  <button type="button" id="imp-modal-ping-btn" class="btn" style="flex:1;">📡 Testar Ping (${escapeHtml(cleanIp)})</button>
                </div>
                <div id="imp-modal-ping-out" class="hidden"></div>
              </div>`
            : `<div class="muted" style="font-size:0.8rem;">⚠️ Este dispositivo não possui endereço IPv4 configurado para teste de conectividade.</div>`
        }

        ${
          p.filas_relacionadas || p.detalhes_extra
            ? `<details class="card" style="padding:10px;background:var(--bg-dark);">
                <summary style="cursor:pointer;font-weight:600;font-size:0.82rem;">ℹ️ Informações adicionais</summary>
                <div class="muted" style="font-size:0.78rem;margin-top:6px;white-space:pre-wrap;">${escapeHtml([p.filas_relacionadas, p.detalhes_extra].filter(Boolean).join("\n"))}</div>
              </details>`
            : ""
        }
      `,
    });

    const pingBtn = modalBody.querySelector("#imp-modal-ping-btn");
    const pingOut = modalBody.querySelector("#imp-modal-ping-out");
    pingBtn?.addEventListener("click", async () => {
      pingBtn.disabled = true;
      pingOut.className = "muted";
      pingOut.textContent = `Disparando 4 pacotes de ping para ${cleanIp}...`;
      pingOut.classList.remove("hidden");
      try {
        const res = await apiFetch("/api/v1/impressoras/ping", {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
          body: { host: cleanIp },
        });
        const online = Boolean(res.data?.online);
        const output = res.data?.output || "";
        pingOut.className = "card";
        pingOut.style.cssText = online
          ? "padding:10px;border-color:rgba(0,230,118,0.45);background:rgba(0,230,118,0.08);"
          : "padding:10px;border-color:rgba(255,82,82,0.45);background:rgba(255,82,82,0.08);";
        pingOut.innerHTML = `
          <div style="font-weight:700;font-size:0.82rem;margin-bottom:6px;color:${online ? "var(--accent-ok)" : "var(--danger-color)"};">
            ${online ? "🟢 ONLINE / Alcançável" : "🔴 OFFLINE / Inalcançável"}
          </div>
          <pre class="mono" style="margin:0;font-size:0.74rem;white-space:pre-wrap;max-height:180px;overflow:auto;">${escapeHtml(output)}</pre>
        `;
      } catch (err) {
        pingOut.className = "auth-error";
        pingOut.textContent = `Erro: ${err.message}`;
      } finally {
        pingBtn.disabled = false;
      }
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const uniq = (fn, first = null) => {
      const vals = [...new Set(items.map(fn).filter(Boolean))].sort((a, b) => a.localeCompare(b, "pt-BR"));
      return first ? [first, ...vals] : vals;
    };
    const servidores = uniq((p) => p.servidor, "Todos");
    const tipos = uniq((p) => p.tipo, "Todos");
    const statuses = uniq((p) => p.status, "Todos");
    const locais = uniq((p) => p.localizacao);
    const modelos = uniq((p) => p.modelo);

    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">⚙️ Ações e Coleta</div>
      <button id="sb-imp-sync" class="btn btn-primary" type="button">🔄 Sincronizar Impressoras</button>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Impressoras</div>
      <div>
        <label class="field-label" for="sb-imp-search">🔎 Buscar (Nome, Servidor, Modelo, IP)</label>
        <input id="sb-imp-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Ex: amambai, srv-1219, 10.111..." />
      </div>
      <div>
        <label class="field-label" for="sb-imp-srv">Servidor de Impressão</label>
        <select id="sb-imp-srv" class="input">${servidores.map((s) => `<option value="${escapeHtml(s)}" ${s === state.servidor ? "selected" : ""}>${escapeHtml(s)}</option>`).join("")}</select>
      </div>
      <div>
        <label class="field-label" for="sb-imp-tipo">Tipo de Ativo</label>
        <select id="sb-imp-tipo" class="input">${tipos.map((t) => `<option value="${escapeHtml(t)}" ${t === state.tipo ? "selected" : ""}>${escapeHtml(t)}</option>`).join("")}</select>
      </div>
      <div>
        <label class="field-label" for="sb-imp-status">Status</label>
        <select id="sb-imp-status" class="input">${statuses.map((s) => `<option value="${escapeHtml(s)}" ${s === state.status ? "selected" : ""}>${escapeHtml(s)}</option>`).join("")}</select>
      </div>

      <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
        <summary style="cursor:pointer;font-size:0.78rem;font-weight:600;">Localização (${locais.length})</summary>
        <div style="max-height:150px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("local", locais, state.selLocais)}</div>
      </details>

      <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
        <summary style="cursor:pointer;font-size:0.78rem;font-weight:600;">Fabricante / Modelo (${modelos.length})</summary>
        <div style="max-height:150px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("modelo", modelos, state.selModelos)}</div>
      </details>

      <button id="sb-imp-clear" class="btn" type="button">🧹 Limpar filtros</button>
    `);

    sb.querySelector("#sb-imp-sync")?.addEventListener("click", () => {
      const btn = sb.querySelector("#sb-imp-sync");
      btn.disabled = true;
      syncAcc.runStream("/api/v1/impressoras/sync/stream", {
        startMessage: "Iniciando coleta e unificação do PaperCut...",
        autoHideMs: 1500,
        onDone: async () => {
          try {
            await fetchData();
            renderSidebar();
            renderAll();
          } finally {
            btn.disabled = false;
          }
        },
      });
    });

    sb.querySelector("#sb-imp-search")?.addEventListener("input", (e) => { state.search = e.target.value; renderAll(); });
    sb.querySelector("#sb-imp-srv")?.addEventListener("change", (e) => { state.servidor = e.target.value; renderAll(); });
    sb.querySelector("#sb-imp-tipo")?.addEventListener("change", (e) => { state.tipo = e.target.value; renderAll(); });
    sb.querySelector("#sb-imp-status")?.addEventListener("change", (e) => { state.status = e.target.value; renderAll(); });

    sb.querySelectorAll("input[data-imp-group]").forEach((cb) => {
      cb.addEventListener("change", (e) => {
        const set = e.target.dataset.impGroup === "local" ? state.selLocais : state.selModelos;
        if (e.target.checked) set.add(e.target.value);
        else set.delete(e.target.value);
        renderAll();
      });
    });

    sb.querySelector("#sb-imp-clear")?.addEventListener("click", () => {
      state.search = "";
      state.servidor = "Todos";
      state.tipo = "Todos";
      state.status = "Todos";
      state.selLocais.clear();
      state.selModelos.clear();
      renderSidebar();
      renderAll();
    });
  }

  function renderAll() {
    tabBtns.forEach((b) => b.classList.toggle("btn-primary", b.dataset.imptab === state.activeTab));

    const q = state.search.trim().toLowerCase();
    const filtered = items.filter((p) => {
      if (state.servidor !== "Todos" && p.servidor !== state.servidor) return false;
      if (state.tipo !== "Todos" && p.tipo !== state.tipo) return false;
      if (state.status !== "Todos" && p.status !== state.status) return false;
      if (state.selLocais.size && !state.selLocais.has(p.localizacao)) return false;
      if (state.selModelos.size && !state.selModelos.has(p.modelo)) return false;
      if (!q) return true;
      return [p.nome, p.servidor, p.modelo, p.localizacao, p.ip_host].join(" ").toLowerCase().includes(q);
    });

    const totalAtivos = filtered.length;
    const totalFilas = filtered.filter((p) => p.tipo === "Fila de Impressão").length;
    const totalMfds = totalAtivos - totalFilas;
    const totalOk = filtered.filter((p) => OK_STATUSES.has(String(p.status || "").trim().toLowerCase())).length;
    const totalErros = totalAtivos - totalOk;

    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "TOTAL DE ATIVOS", value: totalAtivos, color: "#3b82f6", sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : `Base: ${items.length}` },
      { label: "FILAS DE IMPRESSÃO", value: totalFilas, color: "#8b5cf6" },
      { label: "DISPOSITIVOS (MFDs)", value: totalMfds, color: "#ec4899" },
      { label: "DISPOSITIVOS OK", value: totalOk, color: "#10b981" },
      { label: "ALERTAS / COM ERRO", value: totalErros, color: "#ef4444" },
    ]);

    if (state.activeTab === "tabela") {
      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title" style="margin:0;">Listagem de Impressoras (${filtered.length} registros)</h2>
            <div class="muted" style="font-size:0.78rem;">Clique em qualquer linha ou em <strong>👁️ Detalhes</strong> para abrir a ficha técnica e testar ping.</div>
          </div>
          <button id="imp-csv-btn" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="imp-table-mount"></div>
      `;

      bodyEl.querySelector("#imp-csv-btn").addEventListener("click", () => {
        downloadCsv(
          `impressoras_papercut_${Date.now()}.csv`,
          ["Nome / Ativo", "Tipo", "Status", "Modelo", "Localização", "IP / Hostname", "Servidor", "Total Páginas", "Atualizado"],
          filtered.map((p) => [p.nome, p.tipo, p.status, p.modelo, p.localizacao, p.ip_host, p.servidor, p.total_paginas, p.data_atualizacao])
        );
      });

      const tblMount = bodyEl.querySelector("#imp-table-mount");
      mountPaginatedTable(tblMount, {
        rows: filtered,
        emptyMessage: "Nenhuma impressora encontrada para os filtros aplicados.",
        pageSize: 50,
        columns: [
          {
            label: "Ação",
            render: (p) => `<td><button type="button" class="btn btn-sm" data-imp-id="${escapeHtml(p.id)}" style="white-space:nowrap;">👁️ Detalhes</button></td>`,
          },
          { label: "Nome / Ativo", render: (p) => `<td class="mono"><strong>${escapeHtml(p.nome || "—")}</strong></td>` },
          { label: "Tipo", render: (p) => `<td>${escapeHtml(p.tipo || "—")}</td>` },
          { label: "Status", render: (p) => `<td><span class="nav-badge">${escapeHtml(p.status || "—")}</span></td>` },
          { label: "Modelo / Fabricante", render: (p) => `<td>${escapeHtml(p.modelo || "—")}</td>` },
          { label: "Localização", render: (p) => `<td>${escapeHtml(p.localizacao || "—")}</td>` },
          {
            label: "IP / Hostname",
            render: (p) => {
              const url = getPrinterUrl(p.ip_host);
              if (url) {
                return `<td class="mono"><a href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer" style="color:#60a5fa;text-decoration:none;">${escapeHtml(getCleanIp(p.ip_host))} ↗</a></td>`;
              }
              return `<td class="mono muted">${escapeHtml(p.ip_host || "—")}</td>`;
            },
          },
          { label: "Servidor", render: (p) => `<td class="mono">${escapeHtml(p.servidor || "—")}</td>` },
          { label: "Páginas", render: (p) => `<td class="mono">${Number(p.total_paginas || 0).toLocaleString("pt-BR")}</td>` },
        ],
      });

      tblMount.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-imp-id]") || e.target.closest("tbody tr")?.querySelector("button[data-imp-id]");
        if (!btn) return;
        const found = filtered.find((x) => String(x.id) === String(btn.dataset.impId));
        if (found) openPrinterModal(found);
      });
      tblMount.querySelectorAll("tbody tr").forEach((tr) => { tr.style.cursor = "pointer"; });
    } else {
      const countBy = (fn) => {
        const m = new Map();
        for (const r of filtered) {
          const k = fn(r) || "Não informado";
          m.set(k, (m.get(k) || 0) + 1);
        }
        return [...m.entries()].sort((a, b) => b[1] - a[1]);
      };

      bodyEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">📊 Análise Gráfica de Impressoras</h2>
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px;margin-top:12px;">
          ${buildBarChartHtml("📌 Dispositivos por Tipo", countBy((p) => p.tipo), "#8b5cf6")}
          ${buildBarChartHtml("🟢 Dispositivos por Status", countBy((p) => p.status), "#10b981")}
          ${buildBarChartHtml("🖥️ Por Servidor de Impressão", countBy((p) => p.servidor), "#3b82f6")}
          ${buildBarChartHtml("⚙️ Top Modelos / Fabricantes", countBy((p) => p.modelo), "#ec4899")}
        </div>
      `;
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.imptab;
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
