/**
 * View dedicada: Inventário SCCM (Ativos e Conformidade) — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/sccm.py:
 * - 5 subabas:
 *   1) 💻 Dispositivos (KPIs: Total, Ativos, Win11, Win10 + filtros SO/Modelo/Ativos/Busca + modal completo)
 *   2) 👤 Usuários
 *   3) 📁 Coleções de Dispositivos
 *   4) 👥 Coleções de Usuários
 *   5) 🛡️ Configurações & Conformidade
 * - Modal "🔍 Ficha Técnica & Ações Rápidas do Computador" com 6 ações bancada://,
 *   3 colunas técnicas (Hardware, Sistema/Agente, Rede/Domínio), links cruzados pro AD e JSON bruto WMI
 * - Sidebar fixa: 📋 Localizar Patrimônios (DMP), ⚡ Sincronizar via Bancada (Windows) e 📥 Importar Dados Coletados
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatDateTimeBr, formatRelativeTime } from "../format.js";

function formatSccmDt(raw) {
  const s = String(raw || "").trim();
  if (!s) return "—";
  const digits = s.split(".")[0];
  if (digits.length === 14 && /^\d+$/.test(digits)) {
    return `${digits.slice(6, 8)}/${digits.slice(4, 6)}/${digits.slice(0, 4)} ${digits.slice(8, 10)}:${digits.slice(10, 12)}:${digits.slice(12, 14)}`;
  }
  return formatDateTimeBr(s);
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

export async function renderSccm(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Inventário SCCM...</div>`;

  let devices = [];
  let users = [];
  let colsDev = [];
  let colsUsr = [];
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const res = await apiFetch("/api/v1/sccm/full", { offlineCache: true });
    const d = res.data || {};
    devices = Array.isArray(d.devices) ? d.devices : [];
    users = Array.isArray(d.users) ? d.users : [];
    colsDev = Array.isArray(d.collections_devices) ? d.collections_devices : [];
    colsUsr = Array.isArray(d.collections_users) ? d.collections_users : [];
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchData();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar SCCM: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const state = {
    activeTab: "dispositivos", // "dispositivos" | "usuarios" | "colecoes_dispositivos" | "colecoes_usuarios" | "conformidade"
    // Dispositivos
    devSearch: "",
    devSo: "Todos",
    devModel: "Todos",
    devOnlyActive: false,
    // Usuários
    usrSearch: "",
    // Coleções
    colSearch: "",
    colOnlyWithMembers: false,
    // Conformidade
    confStatus: "Todos",
  };

  container.innerHTML = `
    <div id="sc-feedback" class="hidden"></div>
    <div id="sc-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-sctab="dispositivos">💻 Dispositivos (${devices.length})</button>
        <button class="btn" data-sctab="usuarios">👤 Usuários (${users.length})</button>
        <button class="btn" data-sctab="colecoes_dispositivos">📁 Coleções de Dispositivos (${colsDev.length})</button>
        <button class="btn" data-sctab="colecoes_usuarios">👥 Coleções de Usuários (${colsUsr.length})</button>
        <button class="btn" data-sctab="conformidade">🛡️ Configurações &amp; Conformidade</button>
      </div>
    </section>

    <section class="card" id="sc-body"></section>
  `;

  const feedbackEl = container.querySelector("#sc-feedback");
  const kpiMount = container.querySelector("#sc-kpi-mount");
  const bodyEl = container.querySelector("#sc-body");
  const tabBtns = container.querySelectorAll("button[data-sctab]");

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

  function openDmpReportModal() {
    if (!ctx.openModal) return;
    const modalBody = ctx.openModal({
      title: "📋 Localizar Patrimônios (DMP — SCCM / AD)",
      html: `
        <p class="muted" style="margin:0;font-size:0.82rem;">Cole números de patrimônio (um por linha, vírgula ou espaço) para cruzar com SCCM e AD.</p>
        <textarea id="sc-dmp-input" class="input mono" rows="4" placeholder="69501&#10;69502, 69503"></textarea>
        <div style="display:flex;gap:8px;align-items:center;">
          <button type="button" id="sc-dmp-run" class="btn btn-primary">🔍 Consultar</button>
          <span id="sc-dmp-msg" class="muted" style="font-size:0.8rem;"></span>
        </div>
        <div id="sc-dmp-out"></div>
      `,
    });
    const outEl = modalBody.querySelector("#sc-dmp-out");
    const msgEl = modalBody.querySelector("#sc-dmp-msg");
    modalBody.querySelector("#sc-dmp-run").addEventListener("click", async () => {
      const raw = modalBody.querySelector("#sc-dmp-input").value.trim();
      if (!raw) return;
      msgEl.textContent = "Consultando...";
      try {
        const res = await apiFetch("/api/v1/doacoes/entrega-dmp/check", {
          method: "POST",
          requireOnline: true,
          offlineCache: false,
          body: { patrimonios: raw },
        });
        const rows = Array.isArray(res.data?.items) ? res.data.items : [];
        msgEl.textContent = `✅ ${rows.length} patrimônio(s) retornado(s).`;
        mountPaginatedTable(outEl, { rows, emptyMessage: "Nenhum patrimônio localizado.", pageSize: 25 });
      } catch (err) {
        msgEl.textContent = `Erro: ${err.message}`;
      }
    });
  }

  function openDeviceModal(d) {
    if (!ctx.openModal) return;
    const name = d.name || "N/A";
    const user = d.last_logon_user || "Não identificado";
    const isActive = Number(d.client_active) === 1 || d.client_active === true || d.client_active === "1";
    const modelDisp =
      d.model_normalized && d.model_normalized !== d.model
        ? `${escapeHtml(d.model_normalized)} <span class="muted" style="font-size:0.76rem;">(${escapeHtml(d.model)})</span>`
        : escapeHtml(d.model || "Não informado no SCCM");

    let rawPretty = "";
    if (d.raw_json) {
      try {
        rawPretty = JSON.stringify(typeof d.raw_json === "string" ? JSON.parse(d.raw_json) : d.raw_json, null, 2);
      } catch {
        rawPretty = String(d.raw_json);
      }
    }

    const modalBody = ctx.openModal({
      title: `🔍 Ficha Técnica — ${name}`,
      html: `
        <div class="card" style="background:rgba(14,165,233,0.08);border-left:4px solid #0284c7;padding:12px 16px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
          <div>
            <div style="font-size:1.15rem;font-weight:700;">🖥️ ${escapeHtml(name)}</div>
            <div class="muted" style="font-size:0.8rem;">Último Usuário: <strong style="color:#38bdf8;">${escapeHtml(user)}</strong> • Site AD: <strong>${escapeHtml(d.ad_site_name || "N/A")}</strong></div>
          </div>
          <span class="nav-badge" style="color:${isActive ? "var(--accent-ok)" : "var(--danger-color)"};">${isActive ? "🟢 Cliente SCCM Ativo" : "🔴 Sem Comunicação Recente"}</span>
        </div>

        <div>
          <div style="font-weight:700;font-size:0.82rem;margin-bottom:6px;">⚡ Ações Remotas Instantâneas (<code>bancada://</code>)</div>
          <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(125px,1fr));gap:6px;">
            <a class="btn btn-sm" href="bancada://run?tool=cmrc&host=${encodeURIComponent(name)}" style="text-decoration:none;">🎮 Controle Remoto</a>
            <a class="btn btn-sm" href="bancada://run?tool=rdp&host=${encodeURIComponent(name)}" style="text-decoration:none;">🖥️ Conexão RDP</a>
            <a class="btn btn-sm" href="bancada://run?tool=explorer&host=${encodeURIComponent(name)}" style="text-decoration:none;">📂 Explorer C$</a>
            <a class="btn btn-sm" href="bancada://run?tool=ping&host=${encodeURIComponent(name)}" style="text-decoration:none;">⚡ Teste Ping</a>
            <a class="btn btn-sm" href="bancada://run?tool=analisador&host=${encodeURIComponent(name)}" style="text-decoration:none;">🛠️ Analisador</a>
            <a class="btn btn-sm btn-danger" href="bancada://run?tool=remover_ad_sccm&host=${encodeURIComponent(name)}" style="text-decoration:none;">🗑️ Limpar AD/SCCM</a>
          </div>
        </div>

        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px;font-size:0.82rem;">
          <div class="card" style="padding:12px;">
            <div style="font-weight:700;margin-bottom:6px;">⚙️ Hardware &amp; Peças</div>
            <div><span class="muted">Fabricante:</span> ${escapeHtml(d.manufacturer || "Não informado")}</div>
            <div><span class="muted">Modelo:</span> ${modelDisp}</div>
            <div><span class="muted">CPU:</span> ${escapeHtml(d.processor || "Pendente")}</div>
            <div><span class="muted">RAM:</span> ${escapeHtml(d.memory_ram || "Pendente")}</div>
            <div><span class="muted">Discos:</span> ${escapeHtml(d.disk_drives || "Pendente")}</div>
          </div>
          <div class="card" style="padding:12px;">
            <div style="font-weight:700;margin-bottom:6px;">💻 Sistema &amp; Agente</div>
            <div><span class="muted">SO:</span> ${escapeHtml(d.operating_system || "—")}</div>
            <div><span class="muted">Build:</span> <code class="mono">${escapeHtml(d.os_version || "—")}</code></div>
            <div><span class="muted">Cliente SCCM:</span> <code class="mono">${escapeHtml(d.client_version || "—")}</code></div>
            <div><span class="muted">Último Check-in:</span> ${escapeHtml(formatSccmDt(d.last_active_time))}</div>
            <div><span class="muted">Resource ID:</span> <code class="mono">${escapeHtml(d.resource_id || "—")}</code></div>
          </div>
          <div class="card" style="padding:12px;">
            <div style="font-weight:700;margin-bottom:6px;">🌐 Rede &amp; Domínio</div>
            <div><span class="muted">IP(s):</span> <code class="mono" style="word-break:break-all;">${escapeHtml(d.ip_addresses || "—")}</code></div>
            <div><span class="muted">MAC:</span> <code class="mono">${escapeHtml(d.mac_addresses || "—")}</code></div>
            <div><span class="muted">Site AD:</span> ${escapeHtml(d.ad_site_name || "—")}</div>
            <div><span class="muted">Domínio:</span> <code class="mono">MPE</code></div>
          </div>
        </div>

        ${d.distinguished_name ? `<div class="muted mono" style="font-size:0.74rem;word-break:break-all;">🌳 <strong>DN:</strong> ${escapeHtml(d.distinguished_name)}</div>` : ""}

        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn btn-sm" id="sc-goto-ad" style="flex:1;">🌳 Abrir Active Directory</button>
        </div>

        ${
          rawPretty
            ? `<details class="card" style="padding:10px;background:var(--bg-dark);">
                <summary style="cursor:pointer;font-weight:600;font-size:0.82rem;">📄 Ver Dados Brutos WMI/CIM do SCCM</summary>
                <pre class="mono" style="margin:8px 0 0;font-size:0.72rem;max-height:240px;overflow:auto;">${escapeHtml(rawPretty)}</pre>
              </details>`
            : ""
        }
      `,
    });

    modalBody.querySelector("#sc-goto-ad")?.addEventListener("click", () => {
      ctx.closeModal?.();
      if (typeof ctx.navigate === "function") ctx.navigate("active-directory");
    });
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    let filtersHtml = "";

    if (state.activeTab === "dispositivos") {
      const models = ["Todos", ...new Set(devices.map((d) => d.model).filter(Boolean))].sort((a, b) => (a === "Todos" ? -1 : a.localeCompare(b, "pt-BR")));
      filtersHtml = `
        <div style="font-weight:700;font-size:0.9rem;">🔍 Filtros — Dispositivos</div>
        <div><label class="field-label">🔎 Estação, Usuário, IP ou Modelo</label><input id="sb-sc-dev-q" class="input" type="search" value="${escapeHtml(state.devSearch)}" placeholder="Ex: PGJ-NT, ThinkCentre..." /></div>
        <div><label class="field-label">💻 Sistema Operacional</label><select id="sb-sc-dev-so" class="input">
          ${["Todos", "Windows 11", "Windows 10", "Windows Server"].map((v) => `<option value="${v}" ${v === state.devSo ? "selected" : ""}>${v}</option>`).join("")}
        </select></div>
        <div><label class="field-label">⚙️ Modelo de Hardware</label><select id="sb-sc-dev-mod" class="input">
          ${models.map((v) => `<option value="${escapeHtml(v)}" ${v === state.devModel ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}
        </select></div>
        <label style="display:flex;align-items:center;gap:6px;font-size:0.78rem;cursor:pointer;"><input type="checkbox" id="sb-sc-dev-act" ${state.devOnlyActive ? "checked" : ""} /> Apenas Clientes Ativos</label>
        <button id="sb-sc-clear" class="btn" type="button">🧹 Limpar filtros</button>
      `;
    } else if (state.activeTab === "usuarios") {
      filtersHtml = `
        <div style="font-weight:700;font-size:0.9rem;">🔍 Filtros — Usuários</div>
        <div><label class="field-label">🔎 Buscar Login, Nome ou DN</label><input id="sb-sc-usr-q" class="input" type="search" value="${escapeHtml(state.usrSearch)}" /></div>
      `;
    } else if (state.activeTab === "colecoes_dispositivos" || state.activeTab === "colecoes_usuarios") {
      filtersHtml = `
        <div style="font-weight:700;font-size:0.9rem;">🔍 Filtros — Coleções</div>
        <div><label class="field-label">🔎 Buscar Coleção</label><input id="sb-sc-col-q" class="input" type="search" value="${escapeHtml(state.colSearch)}" /></div>
        <label style="display:flex;align-items:center;gap:6px;font-size:0.78rem;cursor:pointer;"><input type="checkbox" id="sb-sc-col-mem" ${state.colOnlyWithMembers ? "checked" : ""} /> Apenas com Membros (&gt; 0)</label>
      `;
    } else {
      filtersHtml = `
        <div style="font-weight:700;font-size:0.9rem;">🔍 Status do Agente</div>
        <div style="display:flex;flex-direction:column;gap:4px;font-size:0.78rem;">
          ${["Todos", "Apenas Ativos", "Apenas Inativos (Alerta)"].map((opt) => `<label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="radio" name="sb-sc-conf" value="${escapeHtml(opt)}" ${state.confStatus === opt ? "checked" : ""} /> ${escapeHtml(opt)}</label>`).join("")}
        </div>
      `;
    }

    const actionsHtml = `
      <div style="font-weight:600;font-size:0.8rem;padding-top:8px;border-top:1px solid var(--card-border);">🏢 Relatórios Especiais</div>
      <button id="sb-sc-dmp" class="btn" type="button">📋 Localizar Patrimônios (DMP)</button>
      <div style="font-weight:600;font-size:0.8rem;padding-top:8px;border-top:1px solid var(--card-border);">🔄 Sincronização SCCM</div>
      <a class="btn btn-primary" href="bancada://run?tool=sccm_sync&host=srv-1046.in.mpe.ms.gov.br" style="text-decoration:none;">⚡ Sincronizar via Bancada</a>
      <button id="sb-sc-import" class="btn" type="button">📥 Importar Dados Coletados</button>
    `;

    const sb = ctx.setSidebarHtml(`${filtersHtml}${actionsHtml}`);
    sb.querySelector("#sb-sc-dmp")?.addEventListener("click", openDmpReportModal);
    sb.querySelector("#sb-sc-import")?.addEventListener("click", async () => {
      showFeedback("Importando sccm_inventory.json...");
      try {
        const res = await apiFetch("/api/v1/sccm/import", { method: "POST", requireOnline: true, offlineCache: false });
        const d = res.data || {};
        if (d.devices || d.collections || d.users) {
          showFeedback(`✅ Importados: ${d.devices || 0} computadores, ${d.users || 0} usuários e ${d.collections || 0} coleções!`);
          await fetchData();
          renderSidebar();
          renderAll();
        } else {
          showFeedback("⚠️ Nenhum arquivo novo encontrado. Dispare a sincronização acima primeiro.", true);
        }
      } catch (err) {
        showFeedback(`Erro ao importar: ${err.message}`, true);
      }
    });

    sb.querySelector("#sb-sc-dev-q")?.addEventListener("input", (e) => { state.devSearch = e.target.value; renderAll(); });
    sb.querySelector("#sb-sc-dev-so")?.addEventListener("change", (e) => { state.devSo = e.target.value; renderAll(); });
    sb.querySelector("#sb-sc-dev-mod")?.addEventListener("change", (e) => { state.devModel = e.target.value; renderAll(); });
    sb.querySelector("#sb-sc-dev-act")?.addEventListener("change", (e) => { state.devOnlyActive = e.target.checked; renderAll(); });
    sb.querySelector("#sb-sc-clear")?.addEventListener("click", () => {
      state.devSearch = ""; state.devSo = "Todos"; state.devModel = "Todos"; state.devOnlyActive = false;
      renderSidebar(); renderAll();
    });

    sb.querySelector("#sb-sc-usr-q")?.addEventListener("input", (e) => { state.usrSearch = e.target.value; renderAll(); });
    sb.querySelector("#sb-sc-col-q")?.addEventListener("input", (e) => { state.colSearch = e.target.value; renderAll(); });
    sb.querySelector("#sb-sc-col-mem")?.addEventListener("change", (e) => { state.colOnlyWithMembers = e.target.checked; renderAll(); });
    sb.querySelectorAll('input[name="sb-sc-conf"]').forEach((r) => {
      r.addEventListener("change", (e) => { state.confStatus = e.target.value; renderAll(); });
    });
  }

  function renderAll() {
    tabBtns.forEach((b) => b.classList.toggle("btn-primary", b.dataset.sctab === state.activeTab));

    if (state.activeTab === "dispositivos") {
      const q = state.devSearch.trim().toLowerCase();
      const win11 = devices.filter((d) => String(d.operating_system || "").toLowerCase().includes("windows 11")).length;
      const win10 = devices.filter((d) => String(d.operating_system || "").toLowerCase().includes("windows 10")).length;
      const ativos = devices.filter((d) => Number(d.client_active) === 1 || d.client_active === true || d.client_active === "1").length;

      kpiMount.innerHTML = buildKpiGridHtml([
        { label: "TOTAL DE COMPUTADORES", value: devices.length.toLocaleString("pt-BR"), color: "#0ea5e9", sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : "no inventário SCCM" },
        { label: "CLIENTES ATIVOS", value: ativos.toLocaleString("pt-BR"), color: "#10b981", sub: "comunicação recente" },
        { label: "WINDOWS 11", value: win11.toLocaleString("pt-BR"), color: "#8b5cf6", sub: "estações corporativas" },
        { label: "WINDOWS 10", value: win10.toLocaleString("pt-BR"), color: "#f59e0b", sub: "estações corporativas" },
      ]);

      const filtered = devices.filter((d) => {
        if (state.devSo !== "Todos" && !String(d.operating_system || "").toLowerCase().includes(state.devSo.toLowerCase())) return false;
        if (state.devModel !== "Todos" && !String(d.model || "").toLowerCase().includes(state.devModel.toLowerCase())) return false;
        const isAct = Number(d.client_active) === 1 || d.client_active === true || d.client_active === "1";
        if (state.devOnlyActive && !isAct) return false;
        if (!q) return true;
        return [d.name, d.last_logon_user, d.ip_addresses, d.model, d.manufacturer, d.raw_json].join(" ").toLowerCase().includes(q);
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title" style="margin:0;">💻 Dispositivos (${filtered.length})</h2>
            <div class="muted" style="font-size:0.78rem;">Clique em qualquer linha ou em <strong>👁️ Detalhes</strong> para abrir a ficha técnica e ações <code>bancada://</code>.</div>
          </div>
          <button id="sc-csv-dev" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="sc-dev-tbl"></div>
      `;
      bodyEl.querySelector("#sc-csv-dev").addEventListener("click", () => {
        downloadCsv(
          `sccm_dispositivos_${Date.now()}.csv`,
          ["Nome", "Último Usuário", "IPs", "Modelo", "SO", "Ativo", "Site AD"],
          filtered.map((d) => [d.name, d.last_logon_user, d.ip_addresses, d.model, d.operating_system, d.client_active, d.ad_site_name])
        );
      });
      const tbl = bodyEl.querySelector("#sc-dev-tbl");
      mountPaginatedTable(tbl, {
        rows: filtered,
        emptyMessage: "Nenhum computador encontrado para os filtros aplicados.",
        pageSize: 50,
        columns: [
          { label: "Ação", render: (d) => `<td><button type="button" class="btn btn-sm" data-dev-name="${escapeHtml(d.name)}">👁️ Detalhes</button></td>` },
          { label: "Computador", render: (d) => `<td class="mono"><strong>${escapeHtml(d.name || "—")}</strong></td>` },
          { label: "Último Usuário", render: (d) => `<td>${escapeHtml(d.last_logon_user || "—")}</td>` },
          { label: "IP(s)", render: (d) => `<td class="mono" style="font-size:0.76rem;max-width:220px;">${escapeHtml(d.ip_addresses || "—")}</td>` },
          { label: "Modelo", render: (d) => `<td>${escapeHtml(d.model_normalized || d.model || "—")}</td>` },
          { label: "SO", render: (d) => `<td>${escapeHtml(d.operating_system || "—")}</td>` },
          {
            label: "Ativo",
            render: (d) => {
              const ok = Number(d.client_active) === 1 || d.client_active === true || d.client_active === "1";
              return `<td><span class="nav-badge" style="color:${ok ? "var(--accent-ok)" : "var(--danger-color)"};">${ok ? "Sim" : "Não"}</span></td>`;
            },
          },
          { label: "Site AD", render: (d) => `<td class="mono">${escapeHtml(d.ad_site_name || "—")}</td>` },
        ],
      });
      tbl.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-dev-name]") || e.target.closest("tbody tr")?.querySelector("button[data-dev-name]");
        if (!btn) return;
        const found = filtered.find((x) => String(x.name) === String(btn.dataset.devName));
        if (found) openDeviceModal(found);
      });
      tbl.querySelectorAll("tbody tr").forEach((tr) => { tr.style.cursor = "pointer"; });
    } else if (state.activeTab === "usuarios") {
      kpiMount.innerHTML = buildKpiGridHtml([
        { label: "TOTAL DE USUÁRIOS", value: users.length.toLocaleString("pt-BR"), color: "#0ea5e9", sub: "catalogados no SCCM" },
        { label: "DOMÍNIO CORPORATIVO", value: "MPE", color: "#10b981", sub: "mpe.ms.gov.br" },
      ]);
      const q = state.usrSearch.trim().toLowerCase();
      const filtered = users.filter((u) => !q || [u.user_name, u.full_user_name, u.distinguished_name].join(" ").toLowerCase().includes(q));
      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">👤 Usuários SCCM (${filtered.length})</h2>
          <button id="sc-csv-usr" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="sc-usr-tbl"></div>
      `;
      bodyEl.querySelector("#sc-csv-usr").addEventListener("click", () => {
        downloadCsv(`sccm_usuarios_${Date.now()}.csv`, ["Login", "Nome Completo", "Domínio", "DN"], filtered.map((u) => [u.user_name, u.full_user_name, u.windows_nt_domain, u.distinguished_name]));
      });
      mountPaginatedTable(bodyEl.querySelector("#sc-usr-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhum usuário encontrado.",
        pageSize: 50,
        columns: [
          { label: "Login", render: (u) => `<td class="mono"><strong>${escapeHtml(u.user_name || "—")}</strong></td>` },
          { label: "Nome Completo", render: (u) => `<td>${escapeHtml(u.full_user_name || "—")}</td>` },
          { label: "Domínio", render: (u) => `<td class="mono">${escapeHtml(u.windows_nt_domain || "—")}</td>` },
          { label: "Distinguished Name", render: (u) => `<td class="mono muted" style="font-size:0.74rem;word-break:break-all;">${escapeHtml(u.distinguished_name || "—")}</td>` },
        ],
      });
    } else if (state.activeTab === "colecoes_dispositivos" || state.activeTab === "colecoes_usuarios") {
      const isDev = state.activeTab === "colecoes_dispositivos";
      const list = isDev ? colsDev : colsUsr;
      const tipoLbl = isDev ? "DISPOSITIVOS" : "USUÁRIOS";
      const totalMembros = list.reduce((s, c) => s + (Number(c.member_count) || 0), 0);

      kpiMount.innerHTML = buildKpiGridHtml([
        { label: `COLEÇÕES DE ${tipoLbl}`, value: list.length.toLocaleString("pt-BR"), color: "#0ea5e9", sub: "ativas no SCCM" },
        { label: "TOTAL DE MEMBROS", value: totalMembros.toLocaleString("pt-BR"), color: "#8b5cf6", sub: "somatória de membros" },
      ]);

      const q = state.colSearch.trim().toLowerCase();
      const filtered = list.filter((c) => {
        if (state.colOnlyWithMembers && (Number(c.member_count) || 0) <= 0) return false;
        if (!q) return true;
        return [c.name, c.collection_id, c.comment].join(" ").toLowerCase().includes(q);
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">${isDev ? "📁" : "👥"} Coleções de ${isDev ? "Dispositivos" : "Usuários"} (${filtered.length})</h2>
          <button id="sc-csv-col" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="sc-col-tbl"></div>
      `;
      bodyEl.querySelector("#sc-csv-col").addEventListener("click", () => {
        downloadCsv(`sccm_colecoes_${Date.now()}.csv`, ["Nome", "Membros", "ID", "Comentário", "Última Atualização"], filtered.map((c) => [c.name, c.member_count, c.collection_id, c.comment, c.last_refresh_time]));
      });
      mountPaginatedTable(bodyEl.querySelector("#sc-col-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhuma coleção encontrada.",
        pageSize: 50,
        columns: [
          { label: "Nome da Coleção", render: (c) => `<td><strong>${escapeHtml(c.name || "—")}</strong></td>` },
          { label: "Membros", render: (c) => `<td class="mono">${escapeHtml(c.member_count ?? 0)}</td>` },
          { label: "ID", render: (c) => `<td class="mono">${escapeHtml(c.collection_id || "—")}</td>` },
          { label: "Comentário", render: (c) => `<td class="muted" style="font-size:0.78rem;">${escapeHtml(c.comment || "—")}</td>` },
          { label: "Atualização", render: (c) => `<td class="mono">${escapeHtml(formatSccmDt(c.last_refresh_time))}</td>` },
        ],
      });
    } else {
      const total = devices.length;
      const ativos = devices.filter((d) => Number(d.client_active) === 1 || d.client_active === true || d.client_active === "1").length;
      const inativos = total - ativos;
      const taxa = total > 0 ? ((ativos / total) * 100).toFixed(1) : "0.0";

      kpiMount.innerHTML = buildKpiGridHtml([
        { label: "CONFORMIDADE DO AGENTE", value: `${taxa}%`, color: "#10b981", sub: "agentes saudáveis" },
        { label: "AGENTES EM DIA", value: ativos.toLocaleString("pt-BR"), color: "#0ea5e9", sub: "respondendo ao site" },
        { label: "AGENTES COM ALERTA", value: inativos.toLocaleString("pt-BR"), color: "#ef4444", sub: "sem check-in recente" },
      ]);

      const filtered = devices.filter((d) => {
        const ok = Number(d.client_active) === 1 || d.client_active === true || d.client_active === "1";
        if (state.confStatus === "Apenas Ativos") return ok;
        if (state.confStatus === "Apenas Inativos (Alerta)") return !ok;
        return true;
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">🛡️ Diagnóstico de Conformidade (${filtered.length})</h2>
          <button id="sc-csv-conf" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="sc-conf-tbl"></div>
      `;
      bodyEl.querySelector("#sc-csv-conf").addEventListener("click", () => {
        downloadCsv(`sccm_conformidade_${Date.now()}.csv`, ["Computador", "Usuário", "IP", "Modelo", "SO", "Última Atividade"], filtered.map((d) => [d.name, d.last_logon_user, d.ip_addresses, d.model, d.operating_system, d.last_active_time]));
      });
      mountPaginatedTable(bodyEl.querySelector("#sc-conf-tbl"), {
        rows: filtered,
        emptyMessage: "Nenhuma estação encontrada.",
        pageSize: 50,
        columns: [
          { label: "Computador", render: (d) => `<td class="mono"><strong>${escapeHtml(d.name || "—")}</strong></td>` },
          { label: "Último Usuário", render: (d) => `<td>${escapeHtml(d.last_logon_user || "—")}</td>` },
          { label: "IP", render: (d) => `<td class="mono" style="font-size:0.76rem;">${escapeHtml(d.ip_addresses || "—")}</td>` },
          { label: "Modelo", render: (d) => `<td>${escapeHtml(d.model_normalized || d.model || "—")}</td>` },
          { label: "SO", render: (d) => `<td>${escapeHtml(d.operating_system || "—")}</td>` },
          { label: "Última Atividade", render: (d) => `<td class="mono">${escapeHtml(formatSccmDt(d.last_active_time))}</td>` },
        ],
      });
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.sctab;
      renderSidebar();
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
