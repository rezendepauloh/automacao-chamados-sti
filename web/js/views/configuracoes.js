/**
 * View dedicada: Configurações & Credenciais do Sistema — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/configuracoes.py + integração da aba PWA / Cache:
 * - 11 subabas:
 *   1) 🔑 Rede & AD
 *   2) 💻 SCCM
 *   3) 🖨️ PaperCut
 *   4) 📞 OXE
 *   5) 🌐 Portais & Links
 *   6) 📂 SharePoint & Planilhas
 *   7) 🤖 IA & ML (+ SSE de retreinamento)
 *   8) 📱 WhatsApp (Evolution API + destinatários + logs paginados)
 *   9) ⏰ Agendamentos & Cron Jobs (18 rotinas, trigger e edição)
 *  10) ⚡ Disparador Local (bancada://)
 *  11) 📲 PWA / Cache (antiga Visão Geral incorporada aqui)
 */

import { apiFetch, getApiKey } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { enableTableSort, mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatDateTimeBr } from "../format.js";
import { renderVisaoGeral } from "./visao_geral.js";

const SUBTABS = [
  { slug: "rede", label: "🔑 Rede & AD" },
  { slug: "sccm", label: "💻 SCCM" },
  { slug: "papercut", label: "🖨️ PaperCut" },
  { slug: "oxe", label: "📞 OXE" },
  { slug: "urls", label: "🌐 Portais & Links" },
  { slug: "sharepoint", label: "📂 SharePoint" },
  { slug: "ia", label: "🤖 IA & ML" },
  { slug: "whatsapp", label: "📱 WhatsApp" },
  { slug: "schedules", label: "⏰ Cron Jobs" },
  { slug: "protocol_handler", label: "⚡ Disparador" },
  { slug: "pwa", label: "📲 PWA / Cache" },
];

const SIMPLE_FORMS = {
  rede: {
    title: "🔑 Rede & Active Directory (OTRS / CitSmart)",
    fields: [
      { key: "AD_USER", label: "Usuário da Rede / AD" },
      { key: "AD_PASSWORD", label: "Senha da Rede / AD", secret: true },
      { key: "AD_DOMAIN", label: "Domínio FQDN" },
      { key: "AD_SHORT", label: "Nome NetBIOS Curto" },
      { key: "AD_MMC", label: "Base DN / MMC" },
      { key: "AD_EMAIL", label: "Sufixo de E-mail Institucional" },
    ],
  },
  sccm: {
    title: "💻 Administrador SCCM / MECM",
    fields: [
      { key: "SCCM_ADMIN_USER", label: "Usuário Administrador" },
      { key: "SCCM_ADMIN_PASSWORD", label: "Senha Administradora", secret: true },
      { key: "SCCM_SERVER", label: "Servidor SCCM (FQDN)" },
      { key: "SCCM_SITE_CODE", label: "Código do Site" },
    ],
  },
  papercut: {
    title: "🖨️ PaperCut (Impressoras)",
    fields: [
      { key: "PAPERCUT_USER", label: "Usuário do PaperCut" },
      { key: "PAPERCUT_PASS", label: "Senha do PaperCut", secret: true },
      { key: "PAPERCUT_URL", label: "URL Principal do PaperCut" },
      { key: "PAPERCUT_PRINTER_LIST_URL", label: "URL da Lista de Impressoras" },
      { key: "PAPERCUT_DEVICE_LIST_URL", label: "URL da Lista de Dispositivos" },
    ],
  },
  oxe: {
    title: "📞 Central Telefônica (OXE)",
    fields: [
      { key: "OXE_USER", label: "Usuário do OXE" },
      { key: "OXE_PASS", label: "Senha do OXE", secret: true },
      { key: "OXE_URL", label: "URL da Central Telefônica" },
    ],
  },
  urls: {
    title: "🌐 Portais & Links Web",
    fields: [
      { key: "CITSMART_LINK", label: "URL do CitSmart" },
      { key: "CITSMART_LINK_NOVO", label: "URL Formulário Novo CitSmart" },
      { key: "OTRS_LINK", label: "URL do OTRS" },
      { key: "ATOS_NORMAS_API_URL", label: "API de Atos e Normas" },
      { key: "ATOS_NORMAS_DOWNLOAD_URL", label: "URL Download de Atos e Normas" },
    ],
  },
  sharepoint: {
    title: "📂 SharePoint & Planilhas",
    fields: [
      { key: "SHAREPOINT_RELATIVE_PATH", label: "Planilha de Chamados Unificados" },
      { key: "SHAREPOINT_DONATIONS_URL", label: "Planilha Doações e Baixas" },
      { key: "FISCAL_EXCEL_RELATIVE_PATH", label: "Planilha Fiscalização de Contratos" },
      { key: "SHAREPOINT_FERIAS_URL", label: "Planilha Previsão de Férias" },
      { key: "SHAREPOINT_WARRANTY_URL", label: "Planilha Controle de Garantia" },
      { key: "SHAREPOINT_VIAGENS_URL", label: "Planilha de Viagens" },
      { key: "SHAREPOINT_MATUTINO_URL", label: "Planilha Escala Matutina" },
      { key: "MARKDOWN_FAQ_PATH", label: "Pasta local ou URL SharePoint — Manuais Markdown (.md)" },
      { key: "VIDEO_FAQ_PATH", label: "URL SharePoint — Vídeos FAQ" },
      { key: "IMAGE_FAQ_PATH", label: "URL SharePoint — Imagens FAQ" },
    ],
  },
};

function buildAuthHeaders() {
  const key = getApiKey();
  return key ? { "X-API-Key": key } : {};
}

async function downloadInstaller(kind, filename, onFeedback) {
  try {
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
    onFeedback(`Download concluído: ${filename}`, false);
  } catch (err) {
    onFeedback(`Erro ao baixar ${filename}: ${err.message}`, true);
  }
}

export async function renderConfiguracoes(container, ctx = {}) {
  const { setSidebarHtml, sidebar, openModal, closeModal, onSyncComplete } = ctx;
  const urlSub = new URL(window.location.href).searchParams.get("subtab") || "";
  const validSlugs = new Set(SUBTABS.map((t) => t.slug));
  let activeTab = validSlugs.has(urlSub) ? urlSub : "rede";

  container.innerHTML = `<div class="card muted">Carregando Configurações do sistema...</div>`;

  let settingsData = { db_type: "postgres", settings: {} };
  try {
    const res = await apiFetch("/api/v1/config/settings");
    settingsData = res.data || settingsData;
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar configurações: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  container.innerHTML = `
    <section class="card" style="padding:14px 18px;border-left:5px solid #3b82f6;">
      <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;">
        <div>
          <h2 style="margin:0;font-size:1.18rem;">⚙️ Configurações &amp; Credenciais do Sistema</h2>
          <p class="muted" style="margin:4px 0 0;font-size:0.82rem;">
            Armazenamento: <strong>${escapeHtml(settingsData.db_type)}</strong> • 🔒 Cofre criptografado (AES-Fernet) — segredos nunca são exibidos em texto claro.
          </p>
        </div>
        <button id="cfg-reimport-btn" class="btn btn-sm">🔄 Reimportar do .env</button>
      </div>
    </section>

    <div id="cfg-feedback" class="hidden"></div>
    <div id="cfg-log-mount"></div>

    <section class="card" style="padding:10px 14px;">
      <div id="cfg-subtabs" style="display:flex;flex-wrap:wrap;gap:6px;">
        ${SUBTABS.map(
          (t) => `<button class="btn btn-sm ${t.slug === activeTab ? "btn-primary" : ""}" data-cfgtab="${t.slug}">${t.label}</button>`
        ).join("")}
      </div>
    </section>

    <section id="cfg-body"></section>
  `;

  const feedbackEl = container.querySelector("#cfg-feedback");
  const logMount = container.querySelector("#cfg-log-mount");
  const bodyEl = container.querySelector("#cfg-body");
  const tabBtns = container.querySelectorAll("button[data-cfgtab]");
  const logAcc = createLiveLogAccordion(logMount, { title: "🤖 Execução em Tempo Real" });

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

  async function reloadSettings() {
    const res = await apiFetch("/api/v1/config/settings");
    settingsData = res.data || settingsData;
  }

  async function saveSettings(values) {
    const resp = await fetch("/api/v1/config/settings", {
      method: "PUT",
      credentials: "same-origin",
      headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
      body: JSON.stringify({ settings: values }),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
    await reloadSettings();
    return data;
  }

  function setSubtab(slug) {
    activeTab = slug;
    const url = new URL(window.location.href);
    url.searchParams.set("tab", "configuracoes");
    url.searchParams.set("subtab", slug);
    window.history.replaceState({}, "", url);
    tabBtns.forEach((b) => b.classList.toggle("btn-primary", b.dataset.cfgtab === slug));
    renderSidebar();
    renderBody();
  }

  function renderSidebar() {
    if (!setSidebarHtml) return;
    sidebar?.setSubtitle("Configurações do Sistema");
    setSidebarHtml(`
      <div class="sb-section">
        <div class="sb-title">🧭 Seções</div>
        <div style="display:flex;flex-direction:column;gap:4px;">
          ${SUBTABS.map(
            (t) => `<button class="btn btn-sm ${t.slug === activeTab ? "btn-primary" : ""}" data-sb-cfgtab="${t.slug}" style="text-align:left;justify-content:flex-start;">${t.label}</button>`
          ).join("")}
        </div>
      </div>
      <div class="sb-section">
        <div class="sb-title">🗄️ Banco de Dados</div>
        <div class="muted" style="font-size:0.78rem;margin-bottom:8px;">Tipo ativo: <strong>${escapeHtml(settingsData.db_type)}</strong></div>
        <button id="sb-cfg-reimport" class="btn btn-sm" style="width:100%;">🔄 Reimportar do .env</button>
      </div>
    `);
    document.querySelectorAll("button[data-sb-cfgtab]").forEach((b) => {
      b.addEventListener("click", () => setSubtab(b.dataset.sbCfgtab));
    });
    document.getElementById("sb-cfg-reimport")?.addEventListener("click", doReimport);
  }

  async function doReimport() {
    try {
      const resp = await fetch("/api/v1/config/reimport-env", {
        method: "POST",
        credentials: "same-origin",
        headers: buildAuthHeaders(),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
      await reloadSettings();
      showFeedback(data.message || "Configurações reimportadas do .env!");
      renderBody();
    } catch (err) {
      showFeedback(`Erro ao reimportar .env: ${err.message}`, true);
    }
  }

  function renderSimpleForm(def) {
    const s = settingsData.settings || {};
    bodyEl.innerHTML = `
      <section class="card">
        <h3 style="margin:0 0 14px;">${def.title}</h3>
        <form id="cfg-simple-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px;">
          ${def.fields
            .map((f) => {
              const ent = s[f.key] || {};
              const placeholder = f.secret
                ? ent.has_value
                  ? "•••••• (salva no cofre — deixe em branco p/ manter)"
                  : "Digite a senha/chave..."
                : "";
              return `
                <label class="field-label">${escapeHtml(f.label)}
                  <input class="input" type="${f.secret ? "password" : "text"}" name="${f.key}" value="${f.secret ? "" : escapeHtml(ent.value || "")}" placeholder="${escapeHtml(placeholder)}" autocomplete="off" />
                  ${
                    f.secret && ent.has_value
                      ? `<span class="muted" style="font-size:0.72rem;">🔒 Segredo já protegido no cofre.</span>`
                      : ""
                  }
                </label>`;
            })
            .join("")}
          <div style="grid-column:1 / -1;display:flex;justify-content:flex-end;margin-top:6px;">
            <button type="submit" class="btn btn-primary" id="cfg-save-btn">💾 Salvar Configurações</button>
          </div>
        </form>
      </section>
    `;
    bodyEl.querySelector("#cfg-simple-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const btn = bodyEl.querySelector("#cfg-save-btn");
      btn.disabled = true;
      try {
        const fd = new FormData(e.currentTarget);
        const vals = {};
        def.fields.forEach((f) => {
          vals[f.key] = String(fd.get(f.key) || "");
        });
        const res = await saveSettings(vals);
        showFeedback(`Salvo com sucesso (${res.saved.length} campo(s) atualizado(s)).`);
        renderSimpleForm(def);
      } catch (err) {
        showFeedback(`Erro ao salvar: ${err.message}`, true);
        btn.disabled = false;
      }
    });
  }

  function renderIaTab() {
    const s = settingsData.settings || {};
    const gem = s.GEMINI_API_KEY || {};
    const nJobs = s.ML_GRIDSEARCH_N_JOBS?.value || "1";
    bodyEl.innerHTML = `
      <section class="card">
        <h3 style="margin:0 0 12px;">🤖 Inteligência Artificial &amp; Machine Learning</h3>
        <form id="cfg-ia-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:12px;">
          <label class="field-label">Chave API Google Gemini
            <input class="input" type="password" name="GEMINI_API_KEY" value="" placeholder="${gem.has_value ? "•••••• (salva — deixe vazio p/ manter)" : "Cole a chave Gemini..."}" autocomplete="off" />
          </label>
          <label class="field-label">Workers GridSearchCV (ML_GRIDSEARCH_N_JOBS)
            <input class="input" type="text" name="ML_GRIDSEARCH_N_JOBS" value="${escapeHtml(nJobs)}" placeholder="1, 2, -1..." />
          </label>
          <div style="grid-column:1 / -1;display:flex;flex-wrap:wrap;justify-content:space-between;gap:8px;margin-top:6px;">
            <button type="button" class="btn" id="cfg-ia-tune-btn">🚀 Recalibrar Classificador IA (tag_classifier.py)</button>
            <button type="submit" class="btn btn-primary">💾 Salvar Parâmetros</button>
          </div>
        </form>
      </section>
    `;
    bodyEl.querySelector("#cfg-ia-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        const fd = new FormData(e.currentTarget);
        await saveSettings({
          GEMINI_API_KEY: String(fd.get("GEMINI_API_KEY") || ""),
          ML_GRIDSEARCH_N_JOBS: String(fd.get("ML_GRIDSEARCH_N_JOBS") || "1"),
        });
        showFeedback("Configurações de IA salvas com sucesso!");
        renderIaTab();
      } catch (err) {
        showFeedback(`Erro ao salvar: ${err.message}`, true);
      }
    });
    bodyEl.querySelector("#cfg-ia-tune-btn")?.addEventListener("click", () => {
      logAcc.runStream("/api/v1/config/ia/tune/stream", {
        startMessage: "Iniciando recalibração do classificador LinearSVC...",
        autoHideMs: 4000,
        onDone: (code) => {
          showFeedback(
            String(code) === "0"
              ? "Classificador IA recalibrado com sucesso!"
              : `Recalibração finalizada com código ${code}.`,
            String(code) !== "0"
          );
        },
      });
    });
  }

  async function renderWhatsappTab() {
    bodyEl.innerHTML = `<section class="card muted">Carregando Evolution API &amp; destinatários...</section>`;
    let wa = { status: {}, recipients: [], logs: [] };
    try {
      const res = await apiFetch("/api/v1/config/whatsapp");
      wa = res.data || wa;
    } catch (err) {
      showFeedback(`Erro ao consultar Evolution API: ${err.message}`, true);
    }
    const s = settingsData.settings || {};
    const evoKey = s.EVOLUTION_API_KEY || {};
    const isConnected = wa.status?.state === "open" || wa.status?.connected === true;

    bodyEl.innerHTML = `
      ${buildKpiGridHtml([
        { label: "Evolution API", value: isConnected ? "Conectada" : wa.status?.state || "Offline", color: isConnected ? "var(--accent-ok)" : "var(--warning-color)", sub: wa.status?.error || "Status da instância" },
        { label: "Destinatários", value: wa.recipients.length, sub: `${wa.recipients.filter((r) => r.ativo).length} ativos` },
        { label: "Logs de Disparo", value: wa.logs.length, sub: "Últimos 200 registros" },
      ])}

      <section class="card">
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:12px;">
          <h3 style="margin:0;">📱 Conexão Evolution API</h3>
          <div style="display:flex;gap:8px;">
            <button type="button" class="btn btn-sm" id="wa-qr-btn">📷 Ver QR Code</button>
            <button type="button" class="btn btn-sm btn-danger" id="wa-disc-btn">🔌 Desconectar</button>
          </div>
        </div>
        <form id="cfg-wa-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:12px;">
          <label class="field-label">URL Base Evolution API
            <input class="input" name="EVOLUTION_API_URL" value="${escapeHtml(s.EVOLUTION_API_URL?.value || "")}" placeholder="http://evolution-api:8080" />
          </label>
          <label class="field-label">Nome da Instância
            <input class="input" name="EVOLUTION_INSTANCE_NAME" value="${escapeHtml(s.EVOLUTION_INSTANCE_NAME?.value || "")}" placeholder="bancada_sti" />
          </label>
          <label class="field-label">API Key
            <input class="input" type="password" name="EVOLUTION_API_KEY" value="" placeholder="${evoKey.has_value ? "•••••• (salva — vazio p/ manter)" : "Token..."}" autocomplete="off" />
          </label>
          <label class="field-label">Telefone Institucional
            <input class="input" name="WHATSAPP_INSTITUCIONAL_NUMERO" value="${escapeHtml(s.WHATSAPP_INSTITUCIONAL_NUMERO?.value || "")}" placeholder="+55 67 ..." />
          </label>
          <div style="grid-column:1 / -1;display:flex;justify-content:flex-end;">
            <button type="submit" class="btn btn-primary">💾 Salvar Evolution API</button>
          </div>
        </form>
      </section>

      <section class="card">
        <h3 style="margin:0 0 10px;">👥 Destinatários de Alertas</h3>
        <form id="wa-add-form" style="display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px;">
          <input class="input" name="nome" placeholder="Nome / Grupo" style="flex:1;min-width:180px;" required />
          <input class="input" name="telefone" placeholder="Ex: 5567999999999" style="flex:1;min-width:180px;" required />
          <button type="submit" class="btn btn-primary">➕ Adicionar</button>
        </form>
        <div class="table-wrap">
          <table class="data-table">
            <thead><tr><th>Nome</th><th>Telefone</th><th>Ativo</th><th>Ações</th></tr></thead>
            <tbody>
              ${
                wa.recipients.length
                  ? wa.recipients
                      .map(
                        (r) => `
                  <tr>
                    <td>${escapeHtml(r.nome)}</td>
                    <td class="mono">${escapeHtml(r.telefone)}</td>
                    <td><input type="checkbox" data-wa-toggle="${r.id}" ${r.ativo ? "checked" : ""} /></td>
                    <td style="display:flex;gap:6px;">
                      <button class="btn btn-sm" data-wa-test="${r.id}">📨 Testar</button>
                      <button class="btn btn-sm btn-danger" data-wa-del="${r.id}">🗑️</button>
                    </td>
                  </tr>`
                      )
                      .join("")
                  : `<tr><td colspan="4" class="muted">Nenhum destinatário cadastrado.</td></tr>`
              }
            </tbody>
          </table>
        </div>
      </section>

      <section class="card">
        <h3 style="margin:0 0 10px;">📜 Logs de Disparo WhatsApp</h3>
        <div id="wa-logs-table"></div>
      </section>
    `;

    bodyEl.querySelector("#cfg-wa-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        const fd = new FormData(e.currentTarget);
        await saveSettings({
          EVOLUTION_API_URL: String(fd.get("EVOLUTION_API_URL") || ""),
          EVOLUTION_INSTANCE_NAME: String(fd.get("EVOLUTION_INSTANCE_NAME") || ""),
          EVOLUTION_API_KEY: String(fd.get("EVOLUTION_API_KEY") || ""),
          WHATSAPP_INSTITUCIONAL_NUMERO: String(fd.get("WHATSAPP_INSTITUCIONAL_NUMERO") || ""),
        });
        showFeedback("Configurações da Evolution API salvas!");
        renderWhatsappTab();
      } catch (err) {
        showFeedback(`Erro: ${err.message}`, true);
      }
    });

    bodyEl.querySelector("#wa-add-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(e.currentTarget);
      try {
        const resp = await fetch("/api/v1/config/whatsapp/recipients", {
          method: "POST",
          credentials: "same-origin",
          headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
          body: JSON.stringify({ nome: fd.get("nome"), telefone: fd.get("telefone") }),
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        showFeedback("Destinatário adicionado!");
        renderWhatsappTab();
      } catch (err) {
        showFeedback(`Erro: ${err.message}`, true);
      }
    });

    bodyEl.querySelectorAll("input[data-wa-toggle]").forEach((cb) => {
      cb.addEventListener("change", async () => {
        await fetch(`/api/v1/config/whatsapp/recipients/${cb.dataset.waToggle}`, {
          method: "PATCH",
          credentials: "same-origin",
          headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
          body: JSON.stringify({ ativo: cb.checked }),
        });
      });
    });

    bodyEl.querySelectorAll("button[data-wa-del]").forEach((b) => {
      b.addEventListener("click", async () => {
        await fetch(`/api/v1/config/whatsapp/recipients/${b.dataset.waDel}`, {
          method: "DELETE",
          credentials: "same-origin",
          headers: buildAuthHeaders(),
        });
        renderWhatsappTab();
      });
    });

    bodyEl.querySelectorAll("button[data-wa-test]").forEach((b) => {
      b.addEventListener("click", async () => {
        b.disabled = true;
        try {
          const resp = await fetch(`/api/v1/config/whatsapp/recipients/${b.dataset.waTest}/test`, {
            method: "POST",
            credentials: "same-origin",
            headers: buildAuthHeaders(),
          });
          const data = await resp.json().catch(() => ({}));
          showFeedback(data.success ? "Mensagem de teste enviada!" : `Falha: ${data.error || "verifique a conexão"}`, !data.success);
        } finally {
          b.disabled = false;
        }
      });
    });

    bodyEl.querySelector("#wa-qr-btn")?.addEventListener("click", async () => {
      const resp = await fetch("/api/v1/config/whatsapp/qr", { credentials: "same-origin", headers: buildAuthHeaders() });
      const data = await resp.json().catch(() => ({}));
      const b64 = data.base64 || data.qrcode?.base64 || "";
      openModal?.({
        title: "📷 QR Code — Evolution API",
        html: b64
          ? `<div style="text-align:center;"><img src="${b64.startsWith("data:") ? b64 : `data:image/png;base64,${b64}`}" style="max-width:300px;border-radius:8px;background:#fff;padding:8px;" /></div>`
          : `<p class="muted">Instância já conectada ou QR Code indisponível (${escapeHtml(data.error || data.state || "sem imagem")}).</p>`,
      });
    });

    bodyEl.querySelector("#wa-disc-btn")?.addEventListener("click", async () => {
      await fetch("/api/v1/config/whatsapp/disconnect", { method: "POST", credentials: "same-origin", headers: buildAuthHeaders() });
      showFeedback("Desconexão solicitada.");
      renderWhatsappTab();
    });

    enableTableSort(bodyEl.querySelector(".data-table"), { skipIndices: [2, 3] });
    mountPaginatedTable(bodyEl.querySelector("#wa-logs-table"), {
      rows: wa.logs,
      pageSize: 10,
      pageSizes: [10, 25, 50],
      emptyMessage: "Nenhum disparo registrado.",
      columns: [
        { key: "created_at", label: "Data", render: (r) => `<td>${escapeHtml(formatDateTimeBr(r.created_at))}</td>` },
        { key: "tipo_evento", label: "Evento", render: (r) => `<td>${escapeHtml(r.tipo_evento || "—")}</td>` },
        { key: "destinatario", label: "Destinatário", render: (r) => `<td>${escapeHtml(r.destinatario || "—")}</td>` },
        { key: "status", label: "Status", render: (r) => `<td>${escapeHtml(r.status || "—")}</td>` },
        { key: "mensagem", label: "Mensagem", render: (r) => `<td>${escapeHtml(r.mensagem || "—")}</td>` },
      ],
    });
  }

  async function renderCronTab() {
    bodyEl.innerHTML = `<section class="card muted">Carregando agendamentos do Cron Daemon...</section>`;
    let cron = { schedules: [], logs: [], summary: {} };
    try {
      const res = await apiFetch("/api/v1/cron");
      cron = res.data || cron;
    } catch (err) {
      bodyEl.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar Cron: ${escapeHtml(err.message)}</p></section>`;
      return;
    }

    const sum = cron.summary || {};
    bodyEl.innerHTML = `
      ${buildKpiGridHtml([
        { label: "Total de Rotinas", value: sum.total ?? cron.schedules.length, sub: "Agendamentos padrão" },
        { label: "Ativas", value: sum.ativas ?? 0, color: "var(--accent-ok)" },
        { label: "Executando", value: sum.executando ?? 0, color: "#60a5fa" },
        { label: "Com Erro", value: sum.com_erro ?? 0, color: (sum.com_erro || 0) > 0 ? "var(--danger-color)" : "var(--text-muted)" },
      ])}

      <section class="card">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;">
          <h3 style="margin:0;">⏰ Agendamentos &amp; Cron Jobs</h3>
          <button class="btn btn-sm" id="cron-refresh-btn">↻ Atualizar</button>
        </div>
        <div style="display:flex;flex-direction:column;gap:10px;">
          ${cron.schedules
            .map(
              (t) => `
            <details class="card" style="margin:0;padding:10px 14px;background:rgba(255,255,255,0.02);">
              <summary style="cursor:pointer;display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;font-weight:600;font-size:0.88rem;">
                <span>${escapeHtml(t.nome)} <span class="muted" style="font-weight:400;font-size:0.76rem;">(${escapeHtml(t.categoria)})</span></span>
                <span style="display:flex;gap:6px;align-items:center;font-size:0.74rem;">
                  <span class="badge">${t.ativo ? "✅ Ativa" : "⏸️ Pausada"}</span>
                  <span class="badge">${escapeHtml(t.ultimo_status || "—")}</span>
                  <span class="muted">${escapeHtml(formatDateTimeBr(t.ultima_execucao))}</span>
                </span>
              </summary>
              <form data-cron-form="${escapeHtml(t.task_id)}" style="margin-top:12px;display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;border-top:1px solid var(--border-color);padding-top:10px;">
                <p class="muted" style="grid-column:1 / -1;margin:0;font-size:0.8rem;">${escapeHtml(t.descricao || "")}</p>
                <label style="display:flex;align-items:center;gap:8px;font-size:0.82rem;"><input type="checkbox" name="ativo" ${t.ativo ? "checked" : ""} /> Habilitada</label>
                <label class="field-label">Modo
                  <select class="input" name="tipo_agendamento">
                    <option value="intervalo" ${t.tipo_agendamento === "intervalo" ? "selected" : ""}>Intervalo</option>
                    <option value="horario_fixo" ${t.tipo_agendamento !== "intervalo" ? "selected" : ""}>Horário Fixo</option>
                  </select>
                </label>
                <label class="field-label">Valor
                  <input class="input" type="number" min="1" max="365" name="intervalo_valor" value="${escapeHtml(t.intervalo_valor ?? 1)}" />
                </label>
                <label class="field-label">Unidade
                  <select class="input" name="intervalo_unidade">
                    <option value="minutos" ${t.intervalo_unidade === "minutos" ? "selected" : ""}>minutos</option>
                    <option value="horas" ${t.intervalo_unidade === "horas" ? "selected" : ""}>horas</option>
                    <option value="dias" ${t.intervalo_unidade === "dias" ? "selected" : ""}>dias</option>
                  </select>
                </label>
                <label class="field-label">Horário Fixo (HH:MM)
                  <input class="input" type="text" maxlength="5" name="horario_fixo" value="${escapeHtml(t.horario_fixo || "07:30")}" />
                </label>
                <label style="display:flex;align-items:center;gap:8px;font-size:0.82rem;"><input type="checkbox" name="apenas_dias_uteis" ${t.apenas_dias_uteis ? "checked" : ""} /> Apenas dias úteis</label>
                <div style="grid-column:1 / -1;display:flex;flex-wrap:wrap;justify-content:space-between;gap:8px;">
                  <button type="button" class="btn btn-sm" data-cron-run="${escapeHtml(t.task_id)}">🚀 Executar Agora</button>
                  <button type="submit" class="btn btn-sm btn-primary">💾 Salvar Agendamento</button>
                </div>
                ${t.ultimo_log ? `<div class="muted mono" style="grid-column:1 / -1;font-size:0.74rem;white-space:pre-wrap;">Último log: ${escapeHtml(t.ultimo_log)}</div>` : ""}
              </form>
            </details>`
            )
            .join("")}
        </div>
      </section>

      <section class="card">
        <h3 style="margin:0 0 10px;">📜 Histórico de Execuções do Cron</h3>
        <div id="cron-logs-table"></div>
      </section>
    `;

    bodyEl.querySelector("#cron-refresh-btn")?.addEventListener("click", renderCronTab);
    bodyEl.querySelectorAll("button[data-cron-run]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        btn.disabled = true;
        try {
          const resp = await fetch(`/api/v1/cron/${encodeURIComponent(btn.dataset.cronRun)}/trigger`, {
            method: "POST",
            credentials: "same-origin",
            headers: buildAuthHeaders(),
          });
          const data = await resp.json().catch(() => ({}));
          showFeedback(data.message || data.detail || "Execução disparada!", !resp.ok);
          renderCronTab();
        } finally {
          btn.disabled = false;
        }
      });
    });

    bodyEl.querySelectorAll("form[data-cron-form]").forEach((form) => {
      form.addEventListener("submit", async (e) => {
        e.preventDefault();
        const taskId = form.dataset.cronForm;
        const fd = new FormData(form);
        try {
          const resp = await fetch(`/api/v1/cron/${encodeURIComponent(taskId)}`, {
            method: "PUT",
            credentials: "same-origin",
            headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
            body: JSON.stringify({
              ativo: fd.get("ativo") === "on",
              tipo_agendamento: String(fd.get("tipo_agendamento") || "intervalo"),
              intervalo_valor: Number(fd.get("intervalo_valor") || 1),
              intervalo_unidade: String(fd.get("intervalo_unidade") || "horas"),
              horario_fixo: String(fd.get("horario_fixo") || "07:30"),
              apenas_dias_uteis: fd.get("apenas_dias_uteis") === "on",
            }),
          });
          const data = await resp.json().catch(() => ({}));
          if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
          showFeedback(`Agendamento "${taskId}" atualizado!`);
          renderCronTab();
        } catch (err) {
          showFeedback(`Erro ao salvar agendamento: ${err.message}`, true);
        }
      });
    });

    mountPaginatedTable(bodyEl.querySelector("#cron-logs-table"), {
      rows: cron.logs,
      pageSize: 15,
      pageSizes: [15, 30, 50],
      emptyMessage: "Nenhum log recente.",
      columns: [
        { key: "inicio", label: "Início", render: (r) => `<td>${escapeHtml(formatDateTimeBr(r.inicio))}</td>` },
        { key: "rotina", label: "Rotina", render: (r) => `<td>${escapeHtml(r.rotina || "—")}</td>` },
        { key: "duracao_segundos", label: "Duração (s)", render: (r) => `<td>${escapeHtml(r.duracao_segundos ?? "—")}</td>` },
        { key: "status", label: "Status", render: (r) => `<td>${escapeHtml(r.status || "—")}</td>` },
        { key: "mensagem", label: "Mensagem", render: (r) => `<td>${escapeHtml(r.mensagem || "—")}</td>` },
      ],
    });
  }

  function renderProtocolTab() {
    bodyEl.innerHTML = `
      <section class="card">
        <h3 style="margin:0 0 8px;">⚡ Disparador Local Windows (<code>bancada://</code>)</h3>
        <p class="muted" style="margin:0 0 14px;font-size:0.86rem;">
          Instale o handler uma única vez na estação Windows do técnico para habilitar abertura direta de RDP, Explorer C$, Ping, VLC e scripts PowerShell com 1 clique.
        </p>
        <div style="display:flex;flex-wrap:wrap;gap:10px;">
          <button class="btn btn-primary" id="cfg-dl-cmd">📥 Instalador Automático (.cmd)</button>
          <button class="btn" id="cfg-dl-reg">📥 Registro do Windows (.reg)</button>
          <button class="btn" id="cfg-dl-ps1">📥 Launcher PowerShell (.ps1)</button>
        </div>
      </section>
    `;
    bodyEl.querySelector("#cfg-dl-cmd")?.addEventListener("click", () => downloadInstaller("cmd", "instalar_disparador_windows.cmd", showFeedback));
    bodyEl.querySelector("#cfg-dl-reg")?.addEventListener("click", () => downloadInstaller("reg", "instalar_protocolo_bancada.reg", showFeedback));
    bodyEl.querySelector("#cfg-dl-ps1")?.addEventListener("click", () => downloadInstaller("ps1", "bancada-launcher.ps1", showFeedback));
  }

  async function renderBody() {
    if (SIMPLE_FORMS[activeTab]) {
      renderSimpleForm(SIMPLE_FORMS[activeTab]);
      return;
    }
    if (activeTab === "ia") {
      renderIaTab();
      return;
    }
    if (activeTab === "whatsapp") {
      await renderWhatsappTab();
      return;
    }
    if (activeTab === "schedules") {
      await renderCronTab();
      return;
    }
    if (activeTab === "protocol_handler") {
      renderProtocolTab();
      return;
    }
    // pwa
    await renderVisaoGeral(bodyEl, { onSyncComplete });
  }

  container.querySelector("#cfg-reimport-btn")?.addEventListener("click", doReimport);
  tabBtns.forEach((btn) => btn.addEventListener("click", () => setSubtab(btn.dataset.cfgtab)));

  renderSidebar();
  await renderBody();
}
