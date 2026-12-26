/**
 * View dedicada: Scripts de Automação PowerShell — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/scripts_automacao.py:
 * - Seletor de interpretador PowerShell (Auto / pwsh / Windows PowerShell 5.1)
 * - Accordion de instalador do Disparador Local Windows (`bancada://`) com download .cmd / .reg / .ps1
 * - Accordion reutilizável de Log em Tempo Real (`createLiveLogAccordion`) registrando validações e disparos
 * - 4 subabas:
 *   1) 📊 Analisador de Dispositivos
 *   2) 🧹 Manutenção e Limpeza Remota
 *   3) 👥 Remoção de Perfis de Usuário
 *   4) 🗑️ Limpeza de Máquina (AD & SCCM)
 * - Sidebar contextual com status dos scripts, atalhos de instaladores e histórico recente da sessão
 */

import { apiFetch, getApiKey } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { escapeHtml } from "../format.js";

function buildAuthHeaders() {
  const key = getApiKey();
  return key ? { "X-API-Key": key } : {};
}

function triggerBancadaProtocol(url) {
  const a = document.createElement("a");
  a.href = url;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  setTimeout(() => a.remove(), 300);
}

async function downloadInstaller(kind, filename, logAcc, onError) {
  try {
    logAcc.show();
    logAcc.append(`Baixando instalador ${filename}...`);
    const resp = await fetch(`/api/v1/scripts/installer/${encodeURIComponent(kind)}`, {
      credentials: "same-origin",
      headers: buildAuthHeaders(),
    });
    if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    logAcc.append(`Download concluído: ${filename}`);
  } catch (err) {
    logAcc.append(`ERRO ao baixar ${filename}: ${err.message}`);
    onError?.(`Erro ao baixar ${filename}: ${err.message}`);
  }
}

export async function renderScriptsAutomacao(container, ctx = {}) {
  const { setSidebarHtml, sidebar } = ctx;
  container.innerHTML = `<div class="card muted">Carregando módulo Scripts de Automação...</div>`;

  let info = { installers: {}, scripts: {}, has_ad_admin_env: false };
  try {
    const res = await apiFetch("/api/v1/scripts/info");
    info = res.data || info;
  } catch {
    // segue com fallback visual se offline
  }

  const state = {
    activeTab: "analisador", // analisador | manutencao | perfis | remover_ad_sccm
    psEngine: "auto", // auto | pwsh | powershell
    history: [],
    lastDispatch: null,
    // Analisador
    analisadorHost: "",
    analisadorOut: "%USERPROFILE%\\DeviceReports",
    analisadorTimeout: 30,
    analisadorSkipMajor: false,
    // Manutenção
    manutencaoHost: "",
    cleanWinOld: false,
    cleanDo: false,
    cleanDumps: false,
    verboseMode: true,
    // Perfis
    perfisHost: "",
    perfisUsers: "",
    // Remover AD/SCCM
    removerHost: "",
    removerForce: false,
  };

  container.innerHTML = `
    <section class="card" style="padding:14px 18px;border-left:5px solid #3b82f6;">
      <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:12px;">
        <div>
          <h2 style="margin:0;font-size:1.2rem;">⚡ Scripts de Automação PowerShell</h2>
          <p class="muted" style="margin:4px 0 0;font-size:0.84rem;">
            Disparo remoto com 1 clique via <code>bancada://</code> direto no Windows cliente, com relatórios locais e limpeza automática.
          </p>
        </div>
        <label class="field-label" style="min-width:250px;margin:0;">⚙️ Interpretador PowerShell
          <select id="sc-ps-engine" class="input">
            <option value="auto">Detectar Automaticamente (Padrão)</option>
            <option value="pwsh">PowerShell 7+ (pwsh.exe)</option>
            <option value="powershell">Windows PowerShell 5.1 (powershell.exe)</option>
          </select>
        </label>
      </div>
    </section>

    <div id="sc-kpi-mount"></div>
    <div id="sc-feedback" class="hidden"></div>
    <div id="sc-log-mount"></div>

    <details class="card" style="padding:12px 16px;">
      <summary style="cursor:pointer;font-weight:600;font-size:0.9rem;">
        🛠️ Disparador Local Windows (<code>bancada://</code>) — Necessário Instalar 1ª Vez
      </summary>
      <div style="margin-top:10px;">
        <p class="muted" style="font-size:0.83rem;margin:0 0 10px;">
          Para que os disparos com 1 clique funcionem no Windows (RDP, C$, Ping e scripts PowerShell), registre o disparador local na sua estação uma única vez.
        </p>
        <div style="display:flex;flex-wrap:wrap;gap:8px;">
          <button type="button" class="btn btn-primary" id="sc-dl-cmd" ${info.installers?.cmd === false ? "disabled" : ""}>📥 Instalador Automático (.cmd)</button>
          <button type="button" class="btn" id="sc-dl-reg" ${info.installers?.reg === false ? "disabled" : ""}>📥 Registro Windows (.reg)</button>
          <button type="button" class="btn" id="sc-dl-ps1" ${info.installers?.ps1 === false ? "disabled" : ""}>📥 Launcher (.ps1)</button>
        </div>
      </div>
    </details>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-scripttab="analisador">📊 Analisador de Dispositivos</button>
        <button class="btn" data-scripttab="manutencao">🧹 Manutenção e Limpeza</button>
        <button class="btn" data-scripttab="perfis">👥 Remoção de Perfis</button>
        <button class="btn" data-scripttab="remover_ad_sccm">🗑️ Limpeza AD &amp; SCCM</button>
      </div>
    </section>

    <section class="card" id="sc-body"></section>
    <div id="sc-dispatch-result"></div>
  `;

  const kpiMount = container.querySelector("#sc-kpi-mount");
  const feedbackEl = container.querySelector("#sc-feedback");
  const logMount = container.querySelector("#sc-log-mount");
  const bodyEl = container.querySelector("#sc-body");
  const dispatchResultEl = container.querySelector("#sc-dispatch-result");
  const engineSel = container.querySelector("#sc-ps-engine");
  const tabBtns = container.querySelectorAll("button[data-scripttab]");

  const logAcc = createLiveLogAccordion(logMount, {
    title: "🖥️ Console de Execução / Disparo PowerShell (bancada://)",
  });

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

  function renderKpis() {
    const scripts = info.scripts || {};
    const avail = Object.values(scripts).filter((s) => s?.exists).length;
    const engineLabel =
      state.psEngine === "pwsh" ? "PS 7+" : state.psEngine === "powershell" ? "PS 5.1" : "Auto";
    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "Scripts Prontos", value: avail || 4, sub: "Rotinas PowerShell validadas", accent: "#60a5fa" },
      { label: "Engine Ativa", value: engineLabel, sub: "Executado no Windows cliente" },
      { label: "Disparos na Sessão", value: state.history.length, sub: "Via protocolo bancada://", accent: "var(--accent-ok)" },
      { label: "Admin AD (.env)", value: info.has_ad_admin_env ? "OK" : "Padrão", sub: "Para limpeza AD & SCCM", accent: "#fbbf24" },
    ]);
  }

  function updateTabButtons() {
    tabBtns.forEach((b) => {
      b.classList.toggle("btn-primary", b.dataset.scripttab === state.activeTab);
    });
  }

  function renderSidebar() {
    if (!setSidebarHtml) return;
    sidebar?.setSubtitle("Automação PowerShell");
    const histHtml = state.history.length
      ? state.history
          .slice(0, 6)
          .map(
            (h) => `
          <div style="font-size:0.74rem;padding:6px 8px;border:1px solid var(--border-color);border-radius:6px;margin-bottom:6px;">
            <div><strong>${escapeHtml(h.tool)}</strong> → <code>${escapeHtml(h.host)}</code></div>
            <div class="muted">${escapeHtml(h.time)} • ${escapeHtml(h.ps_engine)}</div>
          </div>`
          )
          .join("")
      : `<div class="muted" style="font-size:0.76rem;">Nenhum disparo nesta sessão.</div>`;

    setSidebarHtml(`
      <div class="sb-section">
        <div class="sb-title">🛠️ Instalador Cliente</div>
        <button id="sb-dl-cmd" class="btn btn-primary" style="width:100%;">📥 Baixar .cmd</button>
        <button id="sb-dl-reg" class="btn" style="width:100%;margin-top:6px;">📥 Baixar .reg</button>
      </div>
      <div class="sb-section">
        <div class="sb-title">📜 Histórico da Sessão</div>
        ${histHtml}
      </div>
    `);
    document.getElementById("sb-dl-cmd")?.addEventListener("click", () =>
      downloadInstaller("cmd", "instalar_disparador_windows.cmd", logAcc, (m) => showFeedback(m, true))
    );
    document.getElementById("sb-dl-reg")?.addEventListener("click", () =>
      downloadInstaller("reg", "instalar_protocolo_bancada.reg", logAcc, (m) => showFeedback(m, true))
    );
  }

  async function dispatchCommand(payload, summaryLabel, extraNote = "") {
    showFeedback("");
    dispatchResultEl.innerHTML = "";
    logAcc.clear();
    logAcc.show();
    logAcc.append(`Validando parâmetros para ${summaryLabel}...`);
    logAcc.append(`Destino: ${payload.host || "(vazio)"} | Engine: ${state.psEngine}`);

    try {
      const resp = await fetch("/api/v1/scripts/dispatch", {
        method: "POST",
        credentials: "same-origin",
        headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
        body: JSON.stringify({ ...payload, ps_engine: state.psEngine }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);

      logAcc.append("Parâmetros validados com sucesso.");
      logAcc.append(`URI gerada: ${data.bancada_url}`);
      logAcc.append("Acionando Protocol Handler bancada:// no Windows do cliente...");

      triggerBancadaProtocol(data.bancada_url);

      state.history.unshift({
        tool: data.tool,
        host: data.host,
        ps_engine: state.psEngine,
        time: new Date().toLocaleTimeString("pt-BR"),
      });
      state.lastDispatch = data;
      renderKpis();
      renderSidebar();
      showFeedback(`Comando "${summaryLabel}" enviado para o seu Windows (${data.host})!`);

      dispatchResultEl.innerHTML = `
        <section class="card" style="padding:14px 16px;border-color:rgba(56,189,248,0.45);background:rgba(56,189,248,0.08);">
          <div style="font-size:0.9rem;margin-bottom:6px;">
            🚀 <strong>Disparo enviado!</strong> Estação alvo: <code>${escapeHtml(data.host)}</code>
          </div>
          ${extraNote ? `<div class="muted" style="font-size:0.82rem;margin-bottom:8px;">${extraNote}</div>` : ""}
          <div style="font-size:0.84rem;">
            Se a janela do PowerShell não abriu automaticamente, o navegador pode ter bloqueado o protocolo:
            <div style="margin-top:8px;display:flex;flex-wrap:wrap;gap:8px;align-items:center;">
              <a class="btn btn-primary btn-sm" href="${escapeHtml(data.bancada_url)}" style="text-decoration:none;">▶️ Abrir manualmente no Windows (bancada://)</a>
              <button type="button" class="btn btn-sm" id="sc-copy-uri">📋 Copiar URI</button>
            </div>
          </div>
        </section>
      `;
      dispatchResultEl.querySelector("#sc-copy-uri")?.addEventListener("click", async () => {
        try {
          await navigator.clipboard.writeText(data.bancada_url);
          logAcc.append("URI copiada para a área de transferência.");
        } catch {
          logAcc.append("Não foi possível copiar automaticamente.");
        }
      });
    } catch (err) {
      logAcc.append(`ERRO: ${err.message}`);
      showFeedback(err.message, true);
    }
  }

  function renderBody() {
    if (state.activeTab === "analisador") {
      bodyEl.innerHTML = `
        <h3 style="margin:0 0 4px;">📊 Analisador de Dispositivos de Máquina Remota</h3>
        <p class="muted" style="margin:0 0 14px;font-size:0.84rem;">
          Coleta inventário completo de hardware, drivers e serviços e gera relatórios HTML, PDF e Excel diretamente no seu Windows.
        </p>
        <form id="sc-form-analisador" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:12px;">
          <label class="field-label">💻 Nome ou IP da Máquina Remota
            <input class="input" name="host" value="${escapeHtml(state.analisadorHost)}" placeholder="Ex: PJCHA-54491 ou 10.x.x.x" required />
          </label>
          <label class="field-label">📁 Pasta de Saída (referência cliente)
            <input class="input" name="out" value="${escapeHtml(state.analisadorOut)}" />
          </label>
          <label class="field-label">⏱️ Timeout CIM (segundos)
            <input class="input" type="number" name="timeout" min="10" max="300" step="5" value="${state.analisadorTimeout}" />
          </label>
          <label style="display:flex;align-items:center;gap:8px;font-size:0.84rem;cursor:pointer;padding-top:18px;">
            <input type="checkbox" name="skip_major" ${state.analisadorSkipMajor ? "checked" : ""} />
            ⚡ Coleta Rápida (ignorar Drivers, Programas e Serviços)
          </label>
          <div style="grid-column:1 / -1;padding-top:6px;">
            <button type="submit" class="btn btn-primary" style="width:100%;">🚀 Executar Análise de Dispositivo</button>
          </div>
        </form>
      `;
      bodyEl.querySelector("#sc-form-analisador")?.addEventListener("submit", (e) => {
        e.preventDefault();
        const fd = new FormData(e.currentTarget);
        state.analisadorHost = String(fd.get("host") || "").trim();
        state.analisadorOut = String(fd.get("out") || "").trim();
        state.analisadorTimeout = Number(fd.get("timeout") || 30);
        state.analisadorSkipMajor = fd.get("skip_major") === "on";
        dispatchCommand(
          {
            tool: "analisador",
            host: state.analisadorHost,
            timeout: state.analisadorTimeout,
            skip_major: state.analisadorSkipMajor,
          },
          "Analisador de Dispositivos",
          "📂 O relatório final será gravado diretamente no seu Windows em <code>C:\\Users\\&lt;Seu_Usuario&gt;\\DeviceReports</code>."
        );
      });
      return;
    }

    if (state.activeTab === "manutencao") {
      bodyEl.innerHTML = `
        <h3 style="margin:0 0 4px;">🧹 Manutenção e Limpeza Remota de Estação</h3>
        <p class="muted" style="margin:0 0 14px;font-size:0.84rem;">
          Limpa arquivos temporários, caches, otimização de disco e reparo de volumes via WinRM.
        </p>
        <form id="sc-form-manutencao" style="display:flex;flex-direction:column;gap:12px;">
          <label class="field-label">💻 Nome ou IP da Máquina Remota
            <input class="input" name="host" value="${escapeHtml(state.manutencaoHost)}" placeholder="Ex: MPE-58063 ou 10.x.x.x" required />
          </label>
          <div>
            <div class="field-label" style="margin-bottom:6px;">⚙️ Opções de Limpeza Profunda</div>
            <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;font-size:0.84rem;">
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
                <input type="checkbox" name="clean_win_old" ${state.cleanWinOld ? "checked" : ""} /> 🗑️ Windows.old
              </label>
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
                <input type="checkbox" name="clean_do" ${state.cleanDo ? "checked" : ""} /> 📦 Cache Delivery Opt.
              </label>
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
                <input type="checkbox" name="clean_dumps" ${state.cleanDumps ? "checked" : ""} /> 💥 Crash Dumps &amp; WER
              </label>
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
                <input type="checkbox" name="verbose" ${state.verboseMode ? "checked" : ""} /> 🔍 Modo Verbose
              </label>
            </div>
          </div>
          <button type="submit" class="btn btn-primary" style="width:100%;">🚀 Executar Manutenção e Limpeza</button>
        </form>
      `;
      bodyEl.querySelector("#sc-form-manutencao")?.addEventListener("submit", (e) => {
        e.preventDefault();
        const fd = new FormData(e.currentTarget);
        state.manutencaoHost = String(fd.get("host") || "").trim();
        state.cleanWinOld = fd.get("clean_win_old") === "on";
        state.cleanDo = fd.get("clean_do") === "on";
        state.cleanDumps = fd.get("clean_dumps") === "on";
        state.verboseMode = fd.get("verbose") === "on";
        dispatchCommand(
          {
            tool: "manutencao",
            host: state.manutencaoHost,
            clean_win_old: state.cleanWinOld,
            clean_do: state.cleanDo,
            clean_dumps: state.cleanDumps,
            verbose: state.verboseMode,
          },
          "Manutenção e Limpeza Remota"
        );
      });
      return;
    }

    if (state.activeTab === "perfis") {
      bodyEl.innerHTML = `
        <h3 style="margin:0 0 4px;">👥 Remoção Remota de Perfis de Usuários</h3>
        <p class="muted" style="margin:0 0 14px;font-size:0.84rem;">
          Remove contas locais e pastas de perfis inativos (<code>C:\\Users</code>) via <code>Win32_UserProfile</code> e <code>StdRegProv</code>.
        </p>
        <form id="sc-form-perfis" style="display:flex;flex-direction:column;gap:12px;">
          <label class="field-label">💻 Nome ou IP da Máquina Remota
            <input class="input" name="host" value="${escapeHtml(state.perfisHost)}" placeholder="Ex: PGJ-58099 ou 10.x.x.x" required />
          </label>
          <label class="field-label">👤 Logins dos Usuários a Remover (vírgula ou quebra de linha)
            <textarea class="input" name="users" rows="4" placeholder="Ex: usuario1, usuario2&#10;usuario3" required>${escapeHtml(state.perfisUsers)}</textarea>
          </label>
          <button type="submit" class="btn btn-primary" style="width:100%;">🚀 Remover Perfis</button>
        </form>
      `;
      bodyEl.querySelector("#sc-form-perfis")?.addEventListener("submit", (e) => {
        e.preventDefault();
        const fd = new FormData(e.currentTarget);
        state.perfisHost = String(fd.get("host") || "").trim();
        state.perfisUsers = String(fd.get("users") || "").trim();
        dispatchCommand(
          { tool: "perfis", host: state.perfisHost, users: state.perfisUsers },
          "Remoção de Perfis de Usuário"
        );
      });
      return;
    }

    // remover_ad_sccm
    bodyEl.innerHTML = `
      <h3 style="margin:0 0 4px;">🗑️ Remoção e Limpeza de Máquina (Active Directory &amp; SCCM)</h3>
      <p class="muted" style="margin:0 0 12px;font-size:0.84rem;">
        Exclui o registro do computador do Active Directory e do SCCM/MECM para formatação limpa via PXE sem conflitos.
      </p>
      <div class="card" style="padding:10px 14px;margin-bottom:14px;border-color:rgba(251,191,36,0.4);background:rgba(251,191,36,0.08);font-size:0.82rem;">
        💡 <strong>Uso típico:</strong> antes de formatar uma estação via PXE, o script desativa a proteção contra exclusão acidental e remove o objeto no AD e no Configuration Manager.
      </div>
      <form id="sc-form-remover" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:12px;">
        <label class="field-label">💻 Nome do Computador
          <input class="input" name="host" value="${escapeHtml(state.removerHost)}" placeholder="Ex: MPE-80600 ou PGJ-58099" required />
        </label>
        <label style="display:flex;align-items:center;gap:8px;font-size:0.84rem;cursor:pointer;padding-top:18px;">
          <input type="checkbox" name="force" ${state.removerForce ? "checked" : ""} />
          ⚡ Modo Não-Interativo (-Force)
        </label>
        <div style="grid-column:1 / -1;padding-top:6px;">
          <button type="submit" class="btn btn-primary" style="width:100%;">🚀 Executar Limpeza no AD e SCCM</button>
        </div>
      </form>
    `;
    bodyEl.querySelector("#sc-form-remover")?.addEventListener("submit", (e) => {
      e.preventDefault();
      const fd = new FormData(e.currentTarget);
      state.removerHost = String(fd.get("host") || "").trim();
      state.removerForce = fd.get("force") === "on";
      dispatchCommand(
        { tool: "remover_ad_sccm", host: state.removerHost, force: state.removerForce },
        "Limpeza no AD e SCCM"
      );
    });
  }

  engineSel?.addEventListener("change", (e) => {
    state.psEngine = e.target.value;
    renderKpis();
  });
  container.querySelector("#sc-dl-cmd")?.addEventListener("click", () =>
    downloadInstaller("cmd", "instalar_disparador_windows.cmd", logAcc, (m) => showFeedback(m, true))
  );
  container.querySelector("#sc-dl-reg")?.addEventListener("click", () =>
    downloadInstaller("reg", "instalar_protocolo_bancada.reg", logAcc, (m) => showFeedback(m, true))
  );
  container.querySelector("#sc-dl-ps1")?.addEventListener("click", () =>
    downloadInstaller("ps1", "bancada-launcher.ps1", logAcc, (m) => showFeedback(m, true))
  );

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.scripttab;
      updateTabButtons();
      renderBody();
    });
  });

  renderKpis();
  updateTabButtons();
  renderSidebar();
  renderBody();
}
