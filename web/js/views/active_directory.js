/**
 * View dedicada: Active Directory (AD / LDAP) — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/active_directory.py:
 * - 6 subabas:
 *   1) 🌳 Árvore de OUs (hierarquia interativa expansível com busca e contagem)
 *   2) 👥 Organograma de Pessoas (hierarquia gestor → liderados com busca)
 *   3) 👤 Usuários & Contas (Status, Departamento, Escritório, Busca + modal completo com UAC)
 *   4) 💻 Computadores & Servidores (Status, Tipo, SO, Inatividade, Busca + modal completo com UAC)
 *   5) 🛡️ Grupos de Segurança (Busca + modal com membros via GET /api/v1/ad/group-members)
 *   6) ⚙️ Sincronização & Diagnóstico (status ad_sync_meta, Testar LDAP e Sync SSE)
 * - Ação fixa na sidebar: 📋 Localizar Patrimônios (DMP)
 */

import { apiFetch } from "../api.js";
import { renderGoJsOrgChart, renderGoJsOuTree } from "../components/gojs-diagrams.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatDateTimeBr, formatRelativeTime } from "../format.js";

function explainUac(uacRaw) {
  const n = Number(uacRaw);
  if (!Number.isFinite(n) || n <= 0) return "—";
  const flags = [];
  if (n & 0x0002) flags.push("Conta Desativada");
  else flags.push("Conta Ativa");
  if (n & 0x0010) flags.push("Bloqueada (Lockout)");
  if (n & 0x0020) flags.push("Senha não requerida");
  if (n & 0x10000) flags.push("Senha nunca expira");
  if (n & 0x800000) flags.push("Senha expirada");
  if (n & 0x1000) flags.push("Estação/Workstation");
  if (n & 0x2000) flags.push("Controlador de Domínio");
  return `${n} (${flags.join(" • ")})`;
}

function daysSince(isoStr) {
  if (!isoStr) return Infinity;
  const d = new Date(isoStr);
  if (Number.isNaN(d.getTime())) return Infinity;
  return (Date.now() - d.getTime()) / (1000 * 60 * 60 * 24);
}

function isServerOs(osStr) {
  return String(osStr || "").toLowerCase().includes("server");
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

export async function renderActiveDirectory(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Active Directory (AD)...</div>`;

  let users = [];
  let computers = [];
  let groups = [];
  let ous = [];
  let syncMeta = {};
  let fromCache = false;
  let savedAt = null;

  async function fetchData() {
    const [adRes, metaRes] = await Promise.allSettled([
      apiFetch("/api/v1/ad?limit=20000"),
      apiFetch("/api/v1/ad/meta"),
    ]);
    if (adRes.status === "fulfilled") {
      const d = adRes.value.data || {};
      users = Array.isArray(d.users) ? d.users : [];
      computers = Array.isArray(d.computers) ? d.computers : [];
      groups = Array.isArray(d.groups) ? d.groups : [];
      ous = Array.isArray(d.ous) ? d.ous : [];
      fromCache = adRes.value.fromCache;
      savedAt = adRes.value.savedAt;
    }
    if (metaRes.status === "fulfilled") {
      syncMeta = metaRes.value.data?.meta || {};
    }
  }

  await fetchData();

  const state = {
    activeTab: "arvore", // "arvore" | "organograma" | "usuarios" | "computadores" | "grupos" | "sync"
    treeSearch: "",
    orgSearch: "",
    // Usuários
    uStatus: "Todos",
    uDept: "Todos",
    uOffice: "Todos",
    uSearch: "",
    // Computadores
    cStatus: "Todos",
    cType: "Todos",
    cOs: "Todos",
    cStale: "Todos",
    cSearch: "",
    // Grupos
    gSearch: "",
  };

  container.innerHTML = `
    <div id="ad-sync-log-mount"></div>
    <div id="ad-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-adtab="arvore">🌳 Árvore de OUs</button>
        <button class="btn" data-adtab="organograma">👥 Organograma</button>
        <button class="btn" data-adtab="usuarios">👤 Usuários &amp; Contas</button>
        <button class="btn" data-adtab="computadores">💻 Computadores &amp; Servidores</button>
        <button class="btn" data-adtab="grupos">🛡️ Grupos de Segurança</button>
        <button class="btn" data-adtab="sync">⚙️ Sincronização &amp; Diagnóstico</button>
      </div>
    </section>

    <section class="card" id="ad-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#ad-sync-log-mount"), {
    title: "🔄 Sincronização do Active Directory (LDAPv3)",
  });
  const kpiMount = container.querySelector("#ad-kpi-mount");
  const bodyEl = container.querySelector("#ad-body");
  const tabBtns = container.querySelectorAll("button[data-adtab]");

  function runAdSync() {
    syncAcc.runStream("/api/v1/ad/sync/stream", {
      startMessage: "Consultando Domain Controller via LDAPv3 (OUs, Usuários, Computadores e Grupos)...",
      autoHideMs: 1800,
      onDone: async () => {
        await fetchData();
        renderSidebar();
        renderAll();
      },
    });
  }

  function openDmpReportModal() {
    if (!ctx.openModal) return;
    const modalBody = ctx.openModal({
      title: "📋 Localizar Patrimônios (DMP — AD / SCCM)",
      html: `
        <p class="muted" style="margin:0;font-size:0.82rem;">Cole números de patrimônio (um por linha, vírgula ou espaço) para cruzar com dados do AD e SCCM.</p>
        <textarea id="ad-dmp-input" class="input mono" rows="4" placeholder="69501&#10;69502, 69503"></textarea>
        <div style="display:flex;gap:8px;align-items:center;">
          <button type="button" id="ad-dmp-run" class="btn btn-primary">🔍 Consultar</button>
          <span id="ad-dmp-msg" class="muted" style="font-size:0.8rem;"></span>
        </div>
        <div id="ad-dmp-out"></div>
      `,
    });
    const outEl = modalBody.querySelector("#ad-dmp-out");
    const msgEl = modalBody.querySelector("#ad-dmp-msg");
    modalBody.querySelector("#ad-dmp-run").addEventListener("click", async () => {
      const raw = modalBody.querySelector("#ad-dmp-input").value.trim();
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

  function openUserModal(u) {
    if (!ctx.openModal) return;
    const active = Number(u.is_active) === 1;
    ctx.openModal({
      title: `👤 ${u.display_name || u.sam_account_name}`,
      html: `
        <div style="display:flex;gap:8px;align-items:center;">
          <span class="nav-badge" style="color:${active ? "var(--accent-ok)" : "var(--danger-color)"};">${active ? "🟢 Ativo" : "🔴 Desativado"}</span>
          <span class="mono muted" style="font-size:0.8rem;">${escapeHtml(u.sam_account_name || "—")}</span>
        </div>
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">E-mail:</span><br/>${escapeHtml(u.mail || "—")}</div>
          <div><span class="muted">Cargo:</span><br/>${escapeHtml(u.title || "—")}</div>
          <div><span class="muted">Departamento:</span><br/>${escapeHtml(u.department || "—")}</div>
          <div><span class="muted">Escritório / Prédio:</span><br/>${escapeHtml(u.office || "—")}</div>
          <div><span class="muted">Empresa:</span><br/>${escapeHtml(u.company || "—")}</div>
          <div><span class="muted">Telefone / Ramal:</span><br/><span class="mono">${escapeHtml(u.telephone_number || u.pager || "—")}</span></div>
          <div><span class="muted">Celular:</span><br/><span class="mono">${escapeHtml(u.mobile || "—")}</span></div>
          <div><span class="muted">Gestor (Manager):</span><br/>${escapeHtml(u.manager || "—")}</div>
          <div><span class="muted">Criado em:</span><br/>${escapeHtml(u.when_created ? formatDateTimeBr(u.when_created) : "—")}</div>
          <div><span class="muted">Último Logon:</span><br/>${escapeHtml(u.last_logon ? formatDateTimeBr(u.last_logon) : "—")}</div>
          <div style="grid-column:1 / -1;"><span class="muted">UserAccountControl:</span><br/><span class="mono" style="font-size:0.78rem;">${escapeHtml(explainUac(u.user_account_control))}</span></div>
          <div style="grid-column:1 / -1;"><span class="muted">Distinguished Name (DN):</span><br/><code class="mono" style="font-size:0.75rem;word-break:break-all;">${escapeHtml(u.dn || "—")}</code></div>
          ${u.description ? `<div style="grid-column:1 / -1;"><span class="muted">Descrição:</span><br/>${escapeHtml(u.description)}</div>` : ""}
        </div>
      `,
    });
  }

  function openComputerModal(c) {
    if (!ctx.openModal) return;
    const active = Number(c.is_active) === 1;
    ctx.openModal({
      title: `💻 ${c.name || "Computador"}`,
      html: `
        <div style="display:flex;gap:8px;align-items:center;">
          <span class="nav-badge" style="color:${active ? "var(--accent-ok)" : "var(--danger-color)"};">${active ? "🟢 Ativo" : "🔴 Desativado"}</span>
          <span class="nav-badge">${isServerOs(c.operating_system) ? "🖥️ Servidor" : "💻 Estação"}</span>
        </div>
        <div class="card" style="padding:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;font-size:0.84rem;">
          <div><span class="muted">DNS Hostname:</span><br/><span class="mono">${escapeHtml(c.dns_hostname || "—")}</span></div>
          <div><span class="muted">Sistema Operacional:</span><br/>${escapeHtml(c.operating_system || "—")}</div>
          <div><span class="muted">Versão SO:</span><br/><span class="mono">${escapeHtml(c.os_version || "—")}</span></div>
          <div><span class="muted">Gerenciado por:</span><br/>${escapeHtml(c.managed_by || "—")}</div>
          <div><span class="muted">Criado em:</span><br/>${escapeHtml(c.when_created ? formatDateTimeBr(c.when_created) : "—")}</div>
          <div><span class="muted">Último Logon:</span><br/>${escapeHtml(c.last_logon ? formatDateTimeBr(c.last_logon) : "—")}</div>
          <div style="grid-column:1 / -1;"><span class="muted">UserAccountControl:</span><br/><span class="mono" style="font-size:0.78rem;">${escapeHtml(explainUac(c.user_account_control))}</span></div>
          <div style="grid-column:1 / -1;"><span class="muted">Distinguished Name (DN):</span><br/><code class="mono" style="font-size:0.75rem;word-break:break-all;">${escapeHtml(c.dn || "—")}</code></div>
          ${c.description ? `<div style="grid-column:1 / -1;"><span class="muted">Descrição:</span><br/>${escapeHtml(c.description)}</div>` : ""}
        </div>
      `,
    });
  }

  async function openGroupMembersModal(g) {
    if (!ctx.openModal) return;
    const modalBody = ctx.openModal({
      title: `🛡️ Membros — ${g.display_name || g.sam_account_name}`,
      html: `<div class="muted">Carregando membros do grupo...</div>`,
    });
    try {
      const res = await apiFetch(`/api/v1/ad/group-members?dn=${encodeURIComponent(g.dn || "")}`, {
        requireOnline: true,
        offlineCache: false,
      });
      const rows = Array.isArray(res.data?.items) ? res.data.items : [];
      modalBody.innerHTML = `
        <div class="muted" style="font-size:0.8rem;">${escapeHtml(g.description || "")} • <strong>${rows.length}</strong> membro(s) encontrado(s).</div>
        <div id="ad-grp-members-tbl"></div>
      `;
      mountPaginatedTable(modalBody.querySelector("#ad-grp-members-tbl"), {
        rows,
        emptyMessage: "Nenhum membro registrado em cache para este grupo.",
        pageSize: 25,
      });
    } catch (err) {
      modalBody.innerHTML = `<p class="auth-error">Erro ao carregar membros: ${escapeHtml(err.message)}</p>`;
    }
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const uniq = (list, fn, first = "Todos") => [first, ...new Set(list.map(fn).filter(Boolean))].sort((a, b) => (a === first ? -1 : b === first ? 1 : a.localeCompare(b, "pt-BR")));

    const topHtml = `
      <div style="font-weight:700;font-size:0.9rem;">🏢 Relatórios Especiais</div>
      <button id="sb-ad-dmp" class="btn" type="button">📋 Localizar Patrimônios (DMP)</button>
      <button id="sb-ad-sync-btn" class="btn btn-primary" type="button">🔄 Sincronizar AD (LDAP)</button>
    `;

    let filtersHtml = "";
    if (state.activeTab === "arvore") {
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🌳 Busca na Árvore</div>
        <input id="sb-ad-tree-q" class="input" type="search" value="${escapeHtml(state.treeSearch)}" placeholder="Filtrar OU por nome ou DN..." />
      `;
    } else if (state.activeTab === "organograma") {
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">👥 Busca no Organograma</div>
        <input id="sb-ad-org-q" class="input" type="search" value="${escapeHtml(state.orgSearch)}" placeholder="Nome, cargo ou departamento..." />
      `;
    } else if (state.activeTab === "usuarios") {
      const depts = uniq(users, (u) => u.department);
      const offices = uniq(users, (u) => u.office);
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Usuários</div>
        <div><label class="field-label">Status</label><select id="sb-ad-u-status" class="input">
          <option value="Todos" ${state.uStatus === "Todos" ? "selected" : ""}>Todos</option>
          <option value="Ativos" ${state.uStatus === "Ativos" ? "selected" : ""}>Ativos</option>
          <option value="Desativados" ${state.uStatus === "Desativados" ? "selected" : ""}>Desativados</option>
        </select></div>
        <div><label class="field-label">Departamento</label><select id="sb-ad-u-dept" class="input">${depts.map((v) => `<option value="${escapeHtml(v)}" ${v === state.uDept ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Escritório / Prédio</label><select id="sb-ad-u-off" class="input">${offices.map((v) => `<option value="${escapeHtml(v)}" ${v === state.uOffice ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">🔎 Buscar</label><input id="sb-ad-u-q" class="input" type="search" value="${escapeHtml(state.uSearch)}" placeholder="Nome, login, e-mail..." /></div>
      `;
    } else if (state.activeTab === "computadores") {
      const osList = uniq(computers, (c) => c.operating_system);
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Filtros de Computadores</div>
        <div><label class="field-label">Status</label><select id="sb-ad-c-status" class="input">
          <option value="Todos" ${state.cStatus === "Todos" ? "selected" : ""}>Todos</option>
          <option value="Ativos" ${state.cStatus === "Ativos" ? "selected" : ""}>Ativos</option>
          <option value="Desativados" ${state.cStatus === "Desativados" ? "selected" : ""}>Desativados</option>
        </select></div>
        <div><label class="field-label">Tipo</label><select id="sb-ad-c-type" class="input">
          <option value="Todos" ${state.cType === "Todos" ? "selected" : ""}>Todos</option>
          <option value="Estações" ${state.cType === "Estações" ? "selected" : ""}>Estações de Trabalho</option>
          <option value="Servidores" ${state.cType === "Servidores" ? "selected" : ""}>Servidores</option>
        </select></div>
        <div><label class="field-label">Sistema Operacional</label><select id="sb-ad-c-os" class="input">${osList.map((v) => `<option value="${escapeHtml(v)}" ${v === state.cOs ? "selected" : ""}>${escapeHtml(v)}</option>`).join("")}</select></div>
        <div><label class="field-label">Inatividade</label><select id="sb-ad-c-stale" class="input">
          <option value="Todos" ${state.cStale === "Todos" ? "selected" : ""}>Todos</option>
          <option value="30" ${state.cStale === "30" ? "selected" : ""}>&gt; 30 dias sem logon</option>
          <option value="60" ${state.cStale === "60" ? "selected" : ""}>&gt; 60 dias sem logon</option>
          <option value="90" ${state.cStale === "90" ? "selected" : ""}>&gt; 90 dias sem logon</option>
          <option value="180" ${state.cStale === "180" ? "selected" : ""}>&gt; 180 dias sem logon</option>
        </select></div>
        <div><label class="field-label">🔎 Buscar</label><input id="sb-ad-c-q" class="input" type="search" value="${escapeHtml(state.cSearch)}" placeholder="Hostname, DNS, descrição..." /></div>
      `;
    } else if (state.activeTab === "grupos") {
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🔍 Busca de Grupos</div>
        <input id="sb-ad-g-q" class="input" type="search" value="${escapeHtml(state.gSearch)}" placeholder="Nome ou descrição do grupo..." />
      `;
    }

    const sb = ctx.setSidebarHtml(`${topHtml}${filtersHtml}`);
    sb.querySelector("#sb-ad-dmp")?.addEventListener("click", openDmpReportModal);
    sb.querySelector("#sb-ad-sync-btn")?.addEventListener("click", runAdSync);
    sb.querySelector("#sb-ad-tree-q")?.addEventListener("input", (e) => { state.treeSearch = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-org-q")?.addEventListener("input", (e) => { state.orgSearch = e.target.value; renderAll(); });

    sb.querySelector("#sb-ad-u-status")?.addEventListener("change", (e) => { state.uStatus = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-u-dept")?.addEventListener("change", (e) => { state.uDept = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-u-off")?.addEventListener("change", (e) => { state.uOffice = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-u-q")?.addEventListener("input", (e) => { state.uSearch = e.target.value; renderAll(); });

    sb.querySelector("#sb-ad-c-status")?.addEventListener("change", (e) => { state.cStatus = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-c-type")?.addEventListener("change", (e) => { state.cType = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-c-os")?.addEventListener("change", (e) => { state.cOs = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-c-stale")?.addEventListener("change", (e) => { state.cStale = e.target.value; renderAll(); });
    sb.querySelector("#sb-ad-c-q")?.addEventListener("input", (e) => { state.cSearch = e.target.value; renderAll(); });

    sb.querySelector("#sb-ad-g-q")?.addEventListener("input", (e) => { state.gSearch = e.target.value; renderAll(); });
  }

  function renderTreeHtml(list, parentKey, labelFn, metaFn, rootCheck) {
    const childrenMap = new Map();
    const byKey = new Map(list.map((it) => [it.dn, it]));
    for (const it of list) {
      const p = it[parentKey] || "";
      const bucketKey = byKey.has(p) ? p : "__ROOT__";
      if (!childrenMap.has(bucketKey)) childrenMap.set(bucketKey, []);
      childrenMap.get(bucketKey).push(it);
    }

    const renderNode = (node, depth = 0) => {
      const kids = (childrenMap.get(node.dn) || []).sort((a, b) => labelFn(a).localeCompare(labelFn(b), "pt-BR"));
      const meta = metaFn(node);
      if (!kids.length) {
        return `<div style="padding:4px 8px 4px ${12 + depth * 18}px;font-size:0.82rem;border-left:1px solid var(--card-border);margin-left:${depth ? 10 : 0}px;">${escapeHtml(labelFn(node))} ${meta}</div>`;
      }
      return `
        <details ${depth < 1 ? "open" : ""} style="margin-left:${depth ? 12 : 0}px;border-left:1px solid var(--card-border);padding-left:6px;">
          <summary style="cursor:pointer;padding:4px 6px;font-size:0.83rem;font-weight:600;">${escapeHtml(labelFn(node))} ${meta}</summary>
          ${kids.map((k) => renderNode(k, depth + 1)).join("")}
        </details>
      `;
    };

    const roots = (childrenMap.get("__ROOT__") || []).filter(rootCheck).sort((a, b) => labelFn(a).localeCompare(labelFn(b), "pt-BR"));
    return roots.length ? roots.map((r) => renderNode(r, 0)).join("") : `<p class="muted" style="margin:0;">Nenhum nó encontrado.</p>`;
  }

  function renderAll() {
    tabBtns.forEach((b) => b.classList.toggle("btn-primary", b.dataset.adtab === state.activeTab));

    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "OUs", value: ous.length, color: "#3b82f6", sub: fromCache ? `Cache (${formatRelativeTime(savedAt)})` : "Unidades Organizacionais" },
      { label: "Usuários AD", value: users.length, color: "#10b981", sub: `${users.filter((u) => Number(u.is_active) === 1).length} ativos` },
      { label: "Computadores", value: computers.length, color: "#8b5cf6", sub: `${computers.filter((c) => isServerOs(c.operating_system)).length} servidores` },
      { label: "Grupos", value: groups.length, color: "#f59e0b", sub: "Grupos de segurança" },
    ]);

    if (state.activeTab === "arvore") {
      if (!ous.length) {
        bodyEl.innerHTML = `<div class="card" style="padding:14px;border-color:rgba(255,183,77,0.45);background:rgba(255,183,77,0.08);">⚠️ Nenhuma Unidade Organizacional (OU) encontrada no cache local. Acesse <strong>⚙️ Sincronização &amp; Diagnóstico</strong> e execute a primeira sincronização com o Domain Controller.</div>`;
        return;
      }
      bodyEl.innerHTML = `
        <h2 class="section-title" style="margin:0 0 10px;">🌳 Árvore Hierárquica de OUs (GoJS)</h2>
        <div id="ad-gojs-ou-mount"><div class="muted">Carregando diagrama GoJS...</div></div>
      `;
      const ouMount = bodyEl.querySelector("#ad-gojs-ou-mount");
      renderGoJsOuTree(ouMount, {
        ous,
        users,
        computers,
        search: state.treeSearch,
        onNodeClick: (ou) => {
          const ouUsers = users.filter((u) => u.parent_ou_dn === ou.dn);
          const ouComps = computers.filter((c) => c.parent_ou_dn === ou.dn);
          ctx.openModal?.({
            title: `📁 ${ou.name || ou.dn}`,
            html: `
              <div class="mono muted" style="font-size:0.75rem;word-break:break-all;margin-bottom:10px;">${escapeHtml(ou.dn || "")}</div>
              <div class="card" style="padding:10px;margin-bottom:10px;">
                <div style="font-weight:700;font-size:0.84rem;margin-bottom:6px;">👤 Usuários (${ouUsers.length})</div>
                <div style="max-height:180px;overflow-y:auto;font-size:0.8rem;">
                  ${ouUsers.length ? ouUsers.map((u) => `<div>• <strong>${escapeHtml(u.display_name || u.sam_account_name)}</strong> <span class="mono muted">(${escapeHtml(u.sam_account_name)})</span></div>`).join("") : `<span class="muted">Nenhum usuário diretamente nesta OU.</span>`}
                </div>
              </div>
              <div class="card" style="padding:10px;">
                <div style="font-weight:700;font-size:0.84rem;margin-bottom:6px;">💻 Computadores (${ouComps.length})</div>
                <div style="max-height:180px;overflow-y:auto;font-size:0.8rem;">
                  ${ouComps.length ? ouComps.map((c) => `<div class="mono">• <strong>${escapeHtml(c.name)}</strong> — ${escapeHtml(c.operating_system || "—")}</div>`).join("") : `<span class="muted">Nenhum computador diretamente nesta OU.</span>`}
                </div>
              </div>
            `,
          });
        },
      }).then((usedGoJs) => {
        if (!usedGoJs && ouMount.isConnected) {
          ouMount.innerHTML = renderTreeHtml(ous, "parent_dn", (o) => `📁 ${o.name || o.dn}`, () => "", () => true);
        }
      });
    } else if (state.activeTab === "organograma") {
      if (!users.length) {
        bodyEl.innerHTML = `<p class="muted" style="margin:0;">Nenhum usuário em cache para montar o organograma. Execute a sincronização AD.</p>`;
        return;
      }
      bodyEl.innerHTML = `
        <h2 class="section-title" style="margin:0 0 10px;">👥 Organograma de Pessoas (GoJS)</h2>
        <div id="ad-gojs-org-mount"><div class="muted">Carregando organograma GoJS...</div></div>
      `;
      const orgMount = bodyEl.querySelector("#ad-gojs-org-mount");
      renderGoJsOrgChart(orgMount, {
        users,
        search: state.orgSearch,
        onNodeClick: (u) => openUserModal(u),
      }).then((usedGoJs) => {
        if (!usedGoJs && orgMount.isConnected) {
          orgMount.innerHTML = renderTreeHtml(users, "manager", (u) => `👤 ${u.display_name || u.sam_account_name}`, () => "", () => true);
        }
      });
    } else if (state.activeTab === "usuarios") {
      const q = state.uSearch.trim().toLowerCase();
      const filtered = users.filter((u) => {
        const active = Number(u.is_active) === 1;
        if (state.uStatus === "Ativos" && !active) return false;
        if (state.uStatus === "Desativados" && active) return false;
        if (state.uDept !== "Todos" && u.department !== state.uDept) return false;
        if (state.uOffice !== "Todos" && u.office !== state.uOffice) return false;
        if (!q) return true;
        return [u.sam_account_name, u.display_name, u.mail, u.department, u.title, u.office].join(" ").toLowerCase().includes(q);
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">👤 Usuários &amp; Contas (${filtered.length})</h2>
          <button id="ad-csv-u" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="ad-u-tbl"></div>
      `;
      bodyEl.querySelector("#ad-csv-u").addEventListener("click", () => {
        downloadCsv(
          `ad_usuarios_${Date.now()}.csv`,
          ["Login", "Nome", "E-mail", "Departamento", "Cargo", "Escritório", "Ativo"],
          filtered.map((u) => [u.sam_account_name, u.display_name, u.mail, u.department, u.title, u.office, Number(u.is_active) === 1 ? "Sim" : "Não"])
        );
      });
      const tbl = bodyEl.querySelector("#ad-u-tbl");
      mountPaginatedTable(tbl, {
        rows: filtered,
        emptyMessage: "Nenhum usuário encontrado.",
        pageSize: 50,
        columns: [
          { label: "Ação", render: (u) => `<td><button type="button" class="btn btn-sm" data-u-sam="${escapeHtml(u.sam_account_name)}">👁️ Ver</button></td>` },
          { label: "Login", render: (u) => `<td class="mono"><strong>${escapeHtml(u.sam_account_name || "—")}</strong></td>` },
          { label: "Nome", render: (u) => `<td>${escapeHtml(u.display_name || "—")}</td>` },
          { label: "E-mail", render: (u) => `<td>${escapeHtml(u.mail || "—")}</td>` },
          { label: "Departamento", render: (u) => `<td>${escapeHtml(u.department || "—")}</td>` },
          { label: "Escritório", render: (u) => `<td>${escapeHtml(u.office || "—")}</td>` },
          { label: "Status", render: (u) => `<td><span class="nav-badge" style="color:${Number(u.is_active) === 1 ? "var(--accent-ok)" : "var(--danger-color)"};">${Number(u.is_active) === 1 ? "Ativo" : "Desativado"}</span></td>` },
        ],
      });
      tbl.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-u-sam]") || e.target.closest("tbody tr")?.querySelector("button[data-u-sam]");
        if (!btn) return;
        const found = filtered.find((x) => x.sam_account_name === btn.dataset.uSam);
        if (found) openUserModal(found);
      });
    } else if (state.activeTab === "computadores") {
      const q = state.cSearch.trim().toLowerCase();
      const filtered = computers.filter((c) => {
        const active = Number(c.is_active) === 1;
        if (state.cStatus === "Ativos" && !active) return false;
        if (state.cStatus === "Desativados" && active) return false;
        if (state.cType === "Servidores" && !isServerOs(c.operating_system)) return false;
        if (state.cType === "Estações" && isServerOs(c.operating_system)) return false;
        if (state.cOs !== "Todos" && c.operating_system !== state.cOs) return false;
        if (state.cStale !== "Todos" && daysSince(c.last_logon) < Number(state.cStale)) return false;
        if (!q) return true;
        return [c.name, c.dns_hostname, c.operating_system, c.description].join(" ").toLowerCase().includes(q);
      });

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">💻 Computadores &amp; Servidores (${filtered.length})</h2>
          <button id="ad-csv-c" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="ad-c-tbl"></div>
      `;
      bodyEl.querySelector("#ad-csv-c").addEventListener("click", () => {
        downloadCsv(
          `ad_computadores_${Date.now()}.csv`,
          ["Nome", "DNS", "SO", "Versão", "Último Logon", "Ativo"],
          filtered.map((c) => [c.name, c.dns_hostname, c.operating_system, c.os_version, c.last_logon, Number(c.is_active) === 1 ? "Sim" : "Não"])
        );
      });
      const tbl = bodyEl.querySelector("#ad-c-tbl");
      mountPaginatedTable(tbl, {
        rows: filtered,
        emptyMessage: "Nenhum computador encontrado.",
        pageSize: 50,
        columns: [
          { label: "Ação", render: (c) => `<td><button type="button" class="btn btn-sm" data-c-name="${escapeHtml(c.name)}">👁️ Ver</button></td>` },
          { label: "Hostname", render: (c) => `<td class="mono"><strong>${escapeHtml(c.name || "—")}</strong></td>` },
          { label: "DNS", render: (c) => `<td class="mono" style="font-size:0.78rem;">${escapeHtml(c.dns_hostname || "—")}</td>` },
          { label: "Sistema Operacional", render: (c) => `<td>${escapeHtml(c.operating_system || "—")}</td>` },
          { label: "Último Logon", render: (c) => `<td class="mono">${escapeHtml(c.last_logon ? formatDateTimeBr(c.last_logon) : "—")}</td>` },
          { label: "Status", render: (c) => `<td><span class="nav-badge" style="color:${Number(c.is_active) === 1 ? "var(--accent-ok)" : "var(--danger-color)"};">${Number(c.is_active) === 1 ? "Ativo" : "Desativado"}</span></td>` },
        ],
      });
      tbl.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-c-name]") || e.target.closest("tbody tr")?.querySelector("button[data-c-name]");
        if (!btn) return;
        const found = filtered.find((x) => x.name === btn.dataset.cName);
        if (found) openComputerModal(found);
      });
    } else if (state.activeTab === "grupos") {
      const q = state.gSearch.trim().toLowerCase();
      const filtered = groups.filter((g) => !q || `${g.sam_account_name || ""} ${g.display_name || ""} ${g.description || ""}`.toLowerCase().includes(q));

      bodyEl.innerHTML = `
        <div class="section-header">
          <h2 class="section-title">🛡️ Grupos de Segurança (${filtered.length})</h2>
          <button id="ad-csv-g" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="ad-g-tbl"></div>
      `;
      bodyEl.querySelector("#ad-csv-g").addEventListener("click", () => {
        downloadCsv(
          `ad_grupos_${Date.now()}.csv`,
          ["Nome", "Exibição", "Tipo", "Membros", "Descrição"],
          filtered.map((g) => [g.sam_account_name, g.display_name, g.group_type, g.member_count, g.description])
        );
      });
      const tbl = bodyEl.querySelector("#ad-g-tbl");
      mountPaginatedTable(tbl, {
        rows: filtered,
        emptyMessage: "Nenhum grupo encontrado.",
        pageSize: 50,
        columns: [
          { label: "Ação", render: (g) => `<td><button type="button" class="btn btn-sm" data-g-dn="${escapeHtml(g.dn)}">👥 Membros</button></td>` },
          { label: "Grupo", render: (g) => `<td class="mono"><strong>${escapeHtml(g.display_name || g.sam_account_name || "—")}</strong></td>` },
          { label: "Tipo", render: (g) => `<td><span class="nav-badge">${escapeHtml(g.group_type || "—")}</span></td>` },
          { label: "Membros", render: (g) => `<td class="mono">${escapeHtml(g.member_count ?? 0)}</td>` },
          { label: "Descrição", render: (g) => `<td class="muted" style="font-size:0.78rem;">${escapeHtml(g.description || "—")}</td>` },
        ],
      });
      tbl.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-g-dn]") || e.target.closest("tbody tr")?.querySelector("button[data-g-dn]");
        if (!btn) return;
        const found = filtered.find((x) => x.dn === btn.dataset.gDn);
        if (found) openGroupMembersModal(found);
      });
    } else {
      bodyEl.innerHTML = `
        <h2 class="section-title" style="margin-top:0;">⚙️ Sincronização &amp; Diagnóstico (LDAPv3)</h2>
        <div class="card" style="background:var(--bg-dark);padding:14px;display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:10px;font-size:0.84rem;margin-bottom:14px;">
          <div><span class="muted">Última sincronização:</span><br/><strong>${escapeHtml(syncMeta.last_sync_at ? formatDateTimeBr(syncMeta.last_sync_at) : "Nunca sincronizado")}</strong></div>
          <div><span class="muted">Status:</span><br/><span class="nav-badge">${escapeHtml(syncMeta.status || "—")}</span></div>
          <div><span class="muted">Totais registrados:</span><br/>OUs: ${syncMeta.total_ous || 0} • Usuários: ${syncMeta.total_users || 0} • PCs: ${syncMeta.total_computers || 0} • Grupos: ${syncMeta.total_groups || 0}</div>
          ${syncMeta.error_message ? `<div style="grid-column:1 / -1;color:var(--danger-color);">Último erro: ${escapeHtml(syncMeta.error_message)}</div>` : ""}
        </div>
        <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;">
          <button type="button" id="ad-diag-test" class="btn">🔌 Testar Conexão LDAP</button>
          <button type="button" id="ad-diag-sync" class="btn btn-primary">🔄 Sincronizar Agora (LDAPv3)</button>
          <span id="ad-diag-msg" class="muted" style="font-size:0.82rem;"></span>
        </div>
      `;
      const msgEl = bodyEl.querySelector("#ad-diag-msg");
      bodyEl.querySelector("#ad-diag-test").addEventListener("click", async () => {
        msgEl.textContent = "Testando conexão com Domain Controller...";
        try {
          const res = await apiFetch("/api/v1/ad/test", { method: "POST", requireOnline: true, offlineCache: false });
          msgEl.style.color = res.data?.success ? "var(--accent-ok)" : "var(--danger-color)";
          msgEl.textContent = res.data?.message || (res.data?.success ? "Conexão OK!" : "Falha na conexão.");
        } catch (err) {
          msgEl.style.color = "var(--danger-color)";
          msgEl.textContent = `Erro: ${err.message}`;
        }
      });
      bodyEl.querySelector("#ad-diag-sync").addEventListener("click", runAdSync);
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.adtab;
      renderSidebar();
      renderAll();
    });
  });

  renderSidebar();
  renderAll();
}
