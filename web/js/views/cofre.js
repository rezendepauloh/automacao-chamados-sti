/**
 * View dedicada: Cofre de Senhas (Paridade com src/tabs/senhas.py + Cofre Offline AES-GCM).
 * - Servidor (PostgreSQL):
 *   - KPIs (Total, Categorias, Com URL, Status do Cofre com timer MM:SS)
 *   - Sidebar contextual (Nova Credencial, Desbloquear/Trancar Agora, Busca e Categoria)
 *   - CRUD completo (POST / PATCH / DELETE /api/v1/senhas)
 *   - Gerador criptográfico de senhas fortes (crypto.getRandomValues)
 *   - Revelar com auto-hide (30s) e Copiar senha direto p/ clipboard
 * - Cofre Offline (IndexedDB + AES-GCM 256-bit) mantido como bônus do PWA.
 * - Subaba duplicada de Cron removida (agora em ⚙️ Configurações → ⏰ Cron Jobs).
 */

import { apiFetch, getApiKey } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { enableTableSort, renderPagination } from "../components/pagination.js";
import { decryptSecret, encryptSecret } from "../crypto-vault.js";
import { escapeHtml, formatDateTimeBr } from "../format.js";
import { listEncryptedVaultItems, saveEncryptedVaultItem } from "../offline-db.js";

const AUTO_HIDE_MS = 30000;
const DEFAULT_UNLOCK_MS = 5 * 60 * 1000;

function generateStrongPassword(length = 16) {
  const lower = "abcdefghijkmnopqrstuvwxyz";
  const upper = "ABCDEFGHJKLMNPQRSTUVWXYZ";
  const digits = "23456789";
  const symbols = "!@#$%&*-_+=";
  const all = lower + upper + digits + symbols;
  const pick = (pool) => {
    const arr = new Uint32Array(1);
    crypto.getRandomValues(arr);
    return pool[arr[0] % pool.length];
  };
  const chars = [pick(lower), pick(upper), pick(digits), pick(symbols)];
  while (chars.length < length) chars.push(pick(all));
  for (let i = chars.length - 1; i > 0; i -= 1) {
    const arr = new Uint32Array(1);
    crypto.getRandomValues(arr);
    const j = arr[0] % (i + 1);
    [chars[i], chars[j]] = [chars[j], chars[i]];
  }
  return chars.join("");
}

function buildAuthHeaders() {
  const key = getApiKey();
  return key ? { "X-API-Key": key } : {};
}

function formatMmSs(ms) {
  const secs = Math.max(0, Math.ceil(ms / 1000));
  const m = String(Math.floor(secs / 60)).padStart(2, "0");
  const s = String(secs % 60).padStart(2, "0");
  return `${m}:${s}`;
}

export async function renderCofre(container, ctx = {}) {
  const { openModal, closeModal, setSidebarHtml, sidebar } = ctx;

  let activeTab = "server_vault"; // server_vault | local_vault
  let search = "";
  let selectedCat = "Todas";
  let srvPage = 1;
  let srvPageSize = 12;
  let categories = [
    "Sistemas Web",
    "Rede & Switches",
    "Servidores",
    "Bancos de Dados",
    "Ferramentas Internas",
    "Outros",
  ];
  let serverMeta = [];
  let serverErr = "";
  let localItems = [];
  let feedback = "";
  let feedbackIsError = false;
  let unlockUntilMs = 0;
  let countdownTimer = null;
  const hideTimers = new Map();

  function isUnlocked() {
    return Date.now() < unlockUntilMs;
  }

  function clearTimers() {
    hideTimers.forEach((id) => clearTimeout(id));
    hideTimers.clear();
  }

  function stopCountdown() {
    if (countdownTimer) {
      clearInterval(countdownTimer);
      countdownTimer = null;
    }
  }

  function startCountdown() {
    stopCountdown();
    countdownTimer = setInterval(() => {
      if (!container.isConnected) {
        stopCountdown();
        return;
      }
      if (!isUnlocked()) {
        stopCountdown();
        unlockUntilMs = 0;
        clearTimers();
        renderKpis();
        renderSidebar();
        renderBody();
        return;
      }
      const rem = formatMmSs(unlockUntilMs - Date.now());
      const kpiVals = container.querySelectorAll("#cofre-kpi-mount .kpi-value");
      if (kpiVals[3]) kpiVals[3].textContent = `🔓 ${rem}`;
      const sbLock = document.getElementById("sb-cofre-lock");
      if (sbLock) sbLock.textContent = `🔒 Trancar Agora (${rem})`;
    }, 1000);
  }

  function setFeedback(msg, isError = false) {
    feedback = msg;
    feedbackIsError = isError;
    const el = container.querySelector("#cofre-feedback");
    if (!el) return;
    if (!msg) {
      el.classList.add("hidden");
      return;
    }
    el.className = "card";
    el.style.cssText = isError
      ? "padding:10px 14px;border-color:rgba(255,82,82,0.45);background:rgba(255,82,82,0.1);color:var(--danger-color);font-size:0.82rem;"
      : "padding:10px 14px;border-color:rgba(0,230,118,0.45);background:rgba(0,230,118,0.1);color:var(--accent-ok);font-size:0.82rem;";
    el.textContent = msg;
    el.classList.remove("hidden");
  }

  function scheduleAutoHide(targetEl, btnEl, maskedText = "••••••••") {
    const prev = hideTimers.get(targetEl);
    if (prev) clearTimeout(prev);
    const tid = setTimeout(() => {
      targetEl.textContent = maskedText;
      targetEl.dataset.revealed = "false";
      if (btnEl) btnEl.textContent = "👁️";
      hideTimers.delete(targetEl);
    }, AUTO_HIDE_MS);
    hideTimers.set(targetEl, tid);
  }

  async function fetchServerData() {
    serverErr = "";
    try {
      const [listRes, catRes] = await Promise.all([
        apiFetch("/api/v1/senhas?limit=1000", { offlineCache: false, requireOnline: true }),
        apiFetch("/api/v1/senhas/categories", { offlineCache: false, requireOnline: true }).catch(() => ({ data: {} })),
      ]);
      serverMeta = Array.isArray(listRes.data?.items) ? listRes.data.items : [];
      if (Array.isArray(catRes.data?.categories) && catRes.data.categories.length) {
        categories = catRes.data.categories;
      }
    } catch (err) {
      serverErr = err.message;
      serverMeta = [];
    }
  }

  async function fetchLocalData() {
    localItems = await listEncryptedVaultItems();
  }

  async function revealPassword(itemId) {
    const res = await apiFetch(`/api/v1/senhas/${encodeURIComponent(itemId)}/reveal`, {
      method: "POST",
      offlineCache: false,
      requireOnline: true,
    });
    const secret = res.data?.secret || res.data?.senha || res.data?.password || res.data?.value || "";
    if (!secret) throw new Error("Senha não retornada pelo servidor.");
    return secret;
  }

  function openUnlockModal(onUnlocked) {
    if (!openModal) return;
    openModal({
      title: "🔒 Confirmação de Segurança do Cofre",
      html: `
        <form id="cofre-unlock-form" style="display:flex;flex-direction:column;gap:12px;">
          <p class="muted" style="margin:0;font-size:0.84rem;">
            Confirme sua senha de rede para desbloquear a visualização e cópia de senhas por <strong>5 minutos</strong>.
          </p>
          <label class="field-label">🔑 Sua senha de rede
            <input class="input" type="password" name="password" autocomplete="current-password" required autofocus />
          </label>
          <div id="cofre-unlock-err" class="auth-error hidden"></div>
          <div style="display:flex;justify-content:flex-end;gap:8px;">
            <button type="button" class="btn" id="cofre-unlock-cancel">Cancelar</button>
            <button type="submit" class="btn btn-primary" id="cofre-unlock-submit">🔓 Desbloquear</button>
          </div>
        </form>
      `,
    });
    document.getElementById("cofre-unlock-cancel")?.addEventListener("click", () => closeModal?.());
    document.getElementById("cofre-unlock-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const errEl = document.getElementById("cofre-unlock-err");
      const btn = document.getElementById("cofre-unlock-submit");
      const fd = new FormData(e.currentTarget);
      btn.disabled = true;
      errEl.classList.add("hidden");
      try {
        const resp = await fetch("/api/v1/senhas/unlock", {
          method: "POST",
          credentials: "same-origin",
          headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
          body: JSON.stringify({ password: String(fd.get("password") || "") }),
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
        unlockUntilMs = Date.now() + Number(data.unlock_seconds || 300) * 1000;
        startCountdown();
        closeModal?.();
        setFeedback("Cofre desbloqueado por 5 minutos.");
        renderKpis();
        renderSidebar();
        if (typeof onUnlocked === "function") onUnlocked();
      } catch (err) {
        errEl.textContent = err.message;
        errEl.classList.remove("hidden");
        btn.disabled = false;
      }
    });
  }

  function openCredentialModal(existing = null) {
    if (!openModal) return;
    const isEdit = Boolean(existing);
    const catOptions = [...new Set([...categories, ...(existing?.categoria ? [existing.categoria] : [])])]
      .map((c) => `<option value="${escapeHtml(c)}" ${c === (existing?.categoria || categories[0]) ? "selected" : ""}>${escapeHtml(c)}</option>`)
      .join("");

    openModal({
      title: isEdit ? `✏️ Editar Credencial — ${existing.titulo}` : "➕ Nova Credencial no Cofre",
      html: `
        <form id="cofre-cred-form" style="display:flex;flex-direction:column;gap:10px;">
          <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:10px;">
            <label class="field-label">Título / Serviço *
              <input class="input" name="titulo" value="${escapeHtml(existing?.titulo || "")}" placeholder="Ex: Switch Core PGJ" required />
            </label>
            <label class="field-label">Categoria
              <select class="input" name="categoria">${catOptions}</select>
            </label>
          </div>
          <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:10px;">
            <label class="field-label">Usuário / Login *
              <input class="input" name="usuario" value="${escapeHtml(existing?.usuario || "")}" required />
            </label>
            <label class="field-label">URL do Sistema
              <input class="input" name="url_sistema" value="${escapeHtml(existing?.url_sistema || "")}" placeholder="https://..." />
            </label>
          </div>
          <label class="field-label">Senha ${isEdit ? "(deixe em branco p/ manter a atual)" : "*"}
            <div style="display:flex;gap:6px;">
              <input class="input mono" id="cofre-pwd-input" type="text" name="senha" autocomplete="new-password" placeholder="${isEdit ? "••••••••" : "Digite ou gere uma senha forte"}" ${isEdit ? "" : "required"} />
              <button type="button" class="btn" id="cofre-gen-pwd" title="Gerar senha forte (16 chars)">🎲 Gerar</button>
            </div>
          </label>
          <label class="field-label">Observações
            <textarea class="input" name="observacoes" rows="3" placeholder="Detalhes adicionais...">${escapeHtml(existing?.observacoes || "")}</textarea>
          </label>
          <div id="cofre-cred-err" class="auth-error hidden"></div>
          <div style="display:flex;flex-wrap:wrap;justify-content:space-between;gap:8px;margin-top:4px;">
            ${isEdit ? `<button type="button" class="btn btn-danger" id="cofre-cred-del">🗑️ Excluir</button>` : `<span></span>`}
            <div style="display:flex;gap:8px;">
              <button type="button" class="btn" id="cofre-cred-cancel">Cancelar</button>
              <button type="submit" class="btn btn-primary" id="cofre-cred-save">${isEdit ? "💾 Salvar Alterações" : "💾 Salvar Credencial"}</button>
            </div>
          </div>
        </form>
      `,
    });

    document.getElementById("cofre-gen-pwd")?.addEventListener("click", () => {
      const inp = document.getElementById("cofre-pwd-input");
      if (inp) inp.value = generateStrongPassword(16);
    });
    document.getElementById("cofre-cred-cancel")?.addEventListener("click", () => closeModal?.());

    document.getElementById("cofre-cred-del")?.addEventListener("click", async () => {
      if (!confirm(`Excluir permanentemente "${existing.titulo}"?`)) return;
      try {
        const resp = await fetch(`/api/v1/senhas/${encodeURIComponent(existing.id)}`, {
          method: "DELETE",
          credentials: "same-origin",
          headers: buildAuthHeaders(),
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
        closeModal?.();
        setFeedback(`Credencial "${existing.titulo}" excluída.`);
        await fetchServerData();
        renderKpis();
        renderSidebar();
        renderBody();
      } catch (err) {
        const errEl = document.getElementById("cofre-cred-err");
        if (errEl) {
          errEl.textContent = err.message;
          errEl.classList.remove("hidden");
        }
      }
    });

    document.getElementById("cofre-cred-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const btn = document.getElementById("cofre-cred-save");
      const errEl = document.getElementById("cofre-cred-err");
      const fd = new FormData(e.currentTarget);
      btn.disabled = true;
      errEl.classList.add("hidden");
      try {
        const body = {
          titulo: String(fd.get("titulo") || "").trim(),
          categoria: String(fd.get("categoria") || "Outros"),
          usuario: String(fd.get("usuario") || "").trim(),
          url_sistema: String(fd.get("url_sistema") || "").trim(),
          senha: String(fd.get("senha") || ""),
          observacoes: String(fd.get("observacoes") || "").trim(),
        };
        const resp = await fetch(
          isEdit ? `/api/v1/senhas/${encodeURIComponent(existing.id)}` : "/api/v1/senhas",
          {
            method: isEdit ? "PATCH" : "POST",
            credentials: "same-origin",
            headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
            body: JSON.stringify(body),
          }
        );
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
        closeModal?.();
        setFeedback(isEdit ? `Credencial "${body.titulo}" atualizada!` : `Credencial "${body.titulo}" salva no cofre!`);
        await fetchServerData();
        renderKpis();
        renderSidebar();
        renderBody();
      } catch (err) {
        errEl.textContent = err.message;
        errEl.classList.remove("hidden");
        btn.disabled = false;
      }
    });
  }

  container.innerHTML = `
    <div id="cofre-feedback" class="hidden"></div>
    <div id="cofre-kpi-mount"></div>
    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-ctab="server_vault">☁️ Cofre do Servidor (PostgreSQL)</button>
        <button class="btn" data-ctab="local_vault">🔐 Cofre Offline (AES-GCM)</button>
      </div>
    </section>
    <section id="cofre-body"></section>
  `;

  const kpiMount = container.querySelector("#cofre-kpi-mount");
  const bodyEl = container.querySelector("#cofre-body");
  const tabBtns = container.querySelectorAll("button[data-ctab]");

  function renderKpis() {
    const distinctCats = new Set(serverMeta.map((i) => i.categoria).filter(Boolean)).size;
    const withUrl = serverMeta.filter((i) => i.url_sistema).length;
    const unlocked = isUnlocked();
    const statusText = unlocked ? `🔓 ${formatMmSs(unlockUntilMs - Date.now())}` : "🔒 Trancado";
    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "Credenciais (Servidor)", value: serverMeta.length, sub: "Cifradas em repouso (Fernet)" },
      { label: "Categorias", value: distinctCats, sub: "Organização por serviço", accent: "#60a5fa" },
      { label: "Com URL", value: withUrl, sub: "Atalho direto ao sistema", accent: "#fbbf24" },
      {
        label: "Status do Cofre",
        value: statusText,
        sub: unlocked ? "Revelação liberada" : "Exige senha p/ revelar",
        accent: unlocked ? "var(--accent-ok)" : "var(--warning-color)",
      },
    ]);
  }

  function renderSidebar() {
    if (!setSidebarHtml) return;
    sidebar?.setSubtitle("Cofre de Senhas");
    const unlocked = isUnlocked();
    const allCats = ["Todas", ...new Set([...categories, ...serverMeta.map((i) => i.categoria).filter(Boolean)])];

    if (activeTab === "server_vault") {
      setSidebarHtml(`
        <div class="sb-section">
          <div class="sb-title">⚙️ Ações do Cofre</div>
          <button id="sb-cofre-new" class="btn btn-primary" style="width:100%;">➕ Nova Credencial</button>
          <button id="sb-cofre-lock" class="btn" style="width:100%;margin-top:6px;">
            ${unlocked ? `🔒 Trancar Agora (${formatMmSs(unlockUntilMs - Date.now())})` : "🔓 Desbloquear Cofre"}
          </button>
        </div>
        <div class="sb-section">
          <div class="sb-title">🔍 Filtros</div>
          <label class="field-label">Buscar palavra-chave
            <input id="sb-cofre-q" class="input" type="search" value="${escapeHtml(search)}" placeholder="Título, usuário ou URL..." />
          </label>
          <label class="field-label">🏷️ Categoria
            <select id="sb-cofre-cat" class="input">
              ${allCats.map((c) => `<option value="${escapeHtml(c)}" ${c === selectedCat ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
            </select>
          </label>
        </div>
      `);
      document.getElementById("sb-cofre-new")?.addEventListener("click", () => openCredentialModal(null));
      document.getElementById("sb-cofre-lock")?.addEventListener("click", () => {
        if (isUnlocked()) {
          unlockUntilMs = 0;
          stopCountdown();
          clearTimers();
          setFeedback("Cofre trancado imediatamente.");
          renderKpis();
          renderSidebar();
          renderBody();
        } else {
          openUnlockModal(() => renderBody());
        }
      });
      document.getElementById("sb-cofre-q")?.addEventListener("input", (e) => {
        search = e.target.value;
        srvPage = 1;
        renderBody();
      });
      document.getElementById("sb-cofre-cat")?.addEventListener("change", (e) => {
        selectedCat = e.target.value;
        srvPage = 1;
        renderBody();
      });
      return;
    }

    setSidebarHtml(`
      <div class="sb-section">
        <div class="sb-title">🔐 Cofre Offline</div>
        <p class="muted" style="font-size:0.78rem;margin:0;">
          Armazenamento zero-knowledge local (IndexedDB + AES-GCM 256-bit). A senha mestra nunca é salva.
        </p>
      </div>
    `);
  }

  function renderServerVault() {
    const q = search.trim().toLowerCase();
    const filtered = serverMeta.filter((i) => {
      if (selectedCat !== "Todas" && i.categoria !== selectedCat) return false;
      if (!q) return true;
      return [i.titulo, i.categoria, i.usuario, i.url_sistema, i.observacoes].join(" ").toLowerCase().includes(q);
    });
    const totalPages = Math.max(1, Math.ceil(filtered.length / srvPageSize));
    srvPage = Math.min(srvPage, totalPages);
    const start = (srvPage - 1) * srvPageSize;
    const slice = filtered.slice(start, start + srvPageSize);

    bodyEl.innerHTML = `
      <section class="card">
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:12px;">
          <strong>Exibindo ${filtered.length} de ${serverMeta.length} credencial(is)</strong>
          <button class="btn btn-sm" id="srv-refresh-btn">↻ Atualizar</button>
        </div>
        ${serverErr ? `<p class="auth-error">${escapeHtml(serverErr)}</p>` : ""}
        ${
          !slice.length
            ? `<div class="muted">Nenhuma credencial encontrada para os filtros selecionados.</div>`
            : `<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(310px,1fr));gap:12px;">
                ${slice
                  .map(
                    (it) => `
                  <article class="card" style="margin:0;padding:14px;display:flex;flex-direction:column;justify-content:space-between;gap:10px;background:rgba(255,255,255,0.025);">
                    <div>
                      <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:4px;">
                        <span class="badge" style="font-size:0.7rem;">🏷️ ${escapeHtml(it.categoria || "Outros")}</span>
                        ${it.url_sistema ? `<a href="${escapeHtml(it.url_sistema)}" target="_blank" rel="noopener noreferrer" style="font-size:0.74rem;color:#60a5fa;text-decoration:none;">Abrir ↗</a>` : ""}
                      </div>
                      <h4 style="margin:0 0 6px;font-size:0.98rem;">${escapeHtml(it.titulo)}</h4>
                      <div class="muted" style="font-size:0.8rem;">👤 <code>${escapeHtml(it.usuario)}</code></div>
                      <div style="margin-top:6px;font-size:0.84rem;display:flex;align-items:center;gap:6px;">
                        <span>🔑</span>
                        <span class="mono" data-srv-slot="${escapeHtml(it.id)}" data-revealed="false" style="word-break:break-all;">••••••••</span>
                      </div>
                      ${it.observacoes ? `<div class="muted" style="font-size:0.75rem;margin-top:6px;">${escapeHtml(it.observacoes)}</div>` : ""}
                    </div>
                    <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px;">
                      <button class="btn btn-sm" data-srv-reveal="${escapeHtml(it.id)}" title="Revelar/Ocultar senha">👁️</button>
                      <button class="btn btn-sm" data-srv-copy="${escapeHtml(it.id)}" title="Copiar senha">📋</button>
                      <button class="btn btn-sm" data-srv-edit="${escapeHtml(it.id)}" title="Editar credencial">✏️</button>
                    </div>
                  </article>`
                  )
                  .join("")}
              </div>`
        }
        <div id="srv-pg-mount" style="margin-top:14px;"></div>
      </section>
    `;

    bodyEl.querySelector("#srv-refresh-btn")?.addEventListener("click", async () => {
      await fetchServerData();
      renderKpis();
      renderSidebar();
      renderBody();
    });

    bodyEl.querySelectorAll("button[data-srv-reveal]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const id = btn.dataset.srvReveal;
        const slot = bodyEl.querySelector(`[data-srv-slot="${CSS.escape(id)}"]`);
        if (!slot) return;
        if (slot.dataset.revealed === "true") {
          slot.textContent = "••••••••";
          slot.dataset.revealed = "false";
          btn.textContent = "👁️";
          return;
        }
        const doReveal = async () => {
          btn.disabled = true;
          try {
            const secret = await revealPassword(id);
            slot.textContent = secret;
            slot.dataset.revealed = "true";
            btn.textContent = "🙈";
            scheduleAutoHide(slot, btn);
          } catch (err) {
            setFeedback(`Erro ao revelar senha: ${err.message}`, true);
          } finally {
            btn.disabled = false;
          }
        };
        if (!isUnlocked()) {
          openUnlockModal(doReveal);
        } else {
          await doReveal();
        }
      });
    });

    bodyEl.querySelectorAll("button[data-srv-copy]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const id = btn.dataset.srvCopy;
        const doCopy = async () => {
          btn.disabled = true;
          try {
            const secret = await revealPassword(id);
            await navigator.clipboard.writeText(secret);
            setFeedback("Senha copiada para a área de transferência!");
          } catch (err) {
            setFeedback(`Erro ao copiar senha: ${err.message}`, true);
          } finally {
            btn.disabled = false;
          }
        };
        if (!isUnlocked()) {
          openUnlockModal(doCopy);
        } else {
          await doCopy();
        }
      });
    });

    bodyEl.querySelectorAll("button[data-srv-edit]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = Number(btn.dataset.srvEdit);
        const item = serverMeta.find((x) => Number(x.id) === id);
        if (item) openCredentialModal(item);
      });
    });

    renderPagination(bodyEl.querySelector("#srv-pg-mount"), {
      totalItems: filtered.length,
      page: srvPage,
      pageSize: srvPageSize,
      pageSizes: [6, 12, 24, 48],
      onPageChange: (p) => {
        srvPage = p;
        renderBody();
      },
      onPageSizeChange: (sz) => {
        srvPageSize = sz;
        srvPage = 1;
        renderBody();
      },
    });
  }

  function renderLocalVault() {
    bodyEl.innerHTML = `
      <section class="card" style="margin-bottom:14px;">
        <h3 style="margin:0 0 8px;">Adicionar Entrada Criptografada (IndexedDB)</h3>
        <p class="muted" style="font-size:0.84rem;margin:0 0 12px;">
          Criptografado localmente com <strong>AES-GCM 256-bit + PBKDF2 (250k)</strong>.
          A senha mestra nunca é salva no navegador.
        </p>
        <form id="lv-form" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:10px;">
          <input id="lv-label" class="input" placeholder="Rótulo (ex: Switch Core)" required />
          <input id="lv-secret" class="input" type="password" autocomplete="new-password" placeholder="Senha a proteger" required />
          <input id="lv-pass" class="input" type="password" autocomplete="off" placeholder="Senha mestra (mín. 8 chars)" required />
          <button type="submit" class="btn btn-primary">🔒 Criptografar &amp; Salvar</button>
        </form>
      </section>

      <section class="card">
        <div class="section-header">
          <h3 class="section-title">Entradas no IndexedDB (${localItems.length})</h3>
          <input id="lv-unlock-pass" class="input" type="password" autocomplete="off" style="max-width:260px;" placeholder="Senha mestra p/ revelar" />
        </div>
        <div class="table-wrap">
          <table class="data-table">
            <thead><tr><th>Rótulo</th><th>Valor</th><th>Atualizado</th><th>Ação</th></tr></thead>
            <tbody>
              ${
                localItems.length
                  ? localItems
                      .map(
                        (item) => `
                  <tr>
                    <td><strong>${escapeHtml(item.label)}</strong></td>
                    <td class="mono" data-secret-slot="${escapeHtml(item.id)}">••••••••</td>
                    <td class="muted">${escapeHtml(formatDateTimeBr(item.updatedAt))}</td>
                    <td><button class="btn btn-sm" data-decrypt-id="${escapeHtml(item.id)}">👁️ Ver senha</button></td>
                  </tr>`
                      )
                      .join("")
                  : `<tr><td colspan="4" class="muted">Nenhuma entrada criptografada salva ainda.</td></tr>`
              }
            </tbody>
          </table>
        </div>
      </section>
    `;

    enableTableSort(bodyEl.querySelector(".data-table"));
    bodyEl.querySelector("#lv-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        const encrypted = await encryptSecret({
          label: bodyEl.querySelector("#lv-label").value,
          plaintext: bodyEl.querySelector("#lv-secret").value,
          passphrase: bodyEl.querySelector("#lv-pass").value,
        });
        await saveEncryptedVaultItem(encrypted);
        setFeedback(`Entrada "${encrypted.label}" criptografada e salva no IndexedDB.`);
        await fetchLocalData();
        renderLocalVault();
      } catch (err) {
        setFeedback(err.message, true);
      }
    });

    bodyEl.querySelectorAll("button[data-decrypt-id]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const id = btn.dataset.decryptId;
        const record = localItems.find((i) => i.id === id);
        const slot = bodyEl.querySelector(`[data-secret-slot="${CSS.escape(id)}"]`);
        const passphrase = bodyEl.querySelector("#lv-unlock-pass")?.value || "";
        if (!record || !slot) return;
        if (slot.dataset.revealed === "true") {
          slot.textContent = "••••••••";
          slot.dataset.revealed = "false";
          btn.textContent = "👁️ Ver senha";
          return;
        }
        try {
          const plain = await decryptSecret(record, passphrase);
          slot.textContent = plain;
          slot.dataset.revealed = "true";
          btn.textContent = "🙈 Ocultar";
          scheduleAutoHide(slot, btn);
        } catch (err) {
          setFeedback(err.message, true);
        }
      });
    });
  }

  function renderBody() {
    clearTimers();
    if (activeTab === "server_vault") {
      renderServerVault();
    } else {
      renderLocalVault();
    }
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", async () => {
      activeTab = btn.dataset.ctab;
      tabBtns.forEach((b) => b.classList.toggle("btn-primary", b.dataset.ctab === activeTab));
      setFeedback("");
      if (activeTab === "local_vault") {
        await fetchLocalData();
      }
      renderSidebar();
      renderBody();
    });
  });

  await Promise.all([fetchServerData(), fetchLocalData()]);
  renderKpis();
  renderSidebar();
  renderBody();
}
