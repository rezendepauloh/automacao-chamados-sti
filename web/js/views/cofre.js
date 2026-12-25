/**
 * View Fase 4: Cofre de Senhas (Criptografado AES-GCM), Cron & Ações Online.
 *
 * Segurança:
 * - No IndexedDB (`vault_encrypted`) entram SOMENTE ciphertext + iv + salt.
 * - Passphrase fica exclusivamente em memória durante a visualização.
 * - Valores revelados são ocultados automaticamente após 30 segundos.
 * - Rotas do servidor (`/api/v1/senhas` e `/reveal`) nunca vão para cache.
 */

import { apiFetch } from "../api.js";
import { renderPagination } from "../components/pagination.js";
import { decryptSecret, encryptSecret } from "../crypto-vault.js";
import { escapeHtml, formatDateTimeBr } from "../format.js";
import { listEncryptedVaultItems, saveEncryptedVaultItem } from "../offline-db.js";

const AUTO_HIDE_MS = 30000;

export async function renderCofre(container) {
  let activeTab = "local_vault";
  let feedback = "";
  let feedbackIsError = false;
  let hideTimers = new Map();

  function clearHideTimers() {
    hideTimers.forEach((id) => clearTimeout(id));
    hideTimers.clear();
  }

  function scheduleAutoHide(targetEl, maskedText = "••••••••") {
    const prev = hideTimers.get(targetEl);
    if (prev) clearTimeout(prev);
    const tid = setTimeout(() => {
      targetEl.textContent = maskedText;
      targetEl.dataset.revealed = "false";
      hideTimers.delete(targetEl);
    }, AUTO_HIDE_MS);
    hideTimers.set(targetEl, tid);
  }

  function setFeedback(msg, isError = false) {
    feedback = msg;
    feedbackIsError = isError;
  }

  async function render() {
    clearHideTimers();
    const localItems = await listEncryptedVaultItems();

    let serverMeta = [];
    let serverErr = "";
    let cronSchedules = [];
    let cronErr = "";

    if (activeTab === "server_vault") {
      try {
        const res = await apiFetch("/api/v1/senhas?limit=200", {
          offlineCache: false,
          requireOnline: true,
        });
        serverMeta = Array.isArray(res.data?.items) ? res.data.items : [];
      } catch (err) {
        serverErr = err.message;
      }
    } else if (activeTab === "cron") {
      try {
        const res = await apiFetch("/api/v1/cron", { requireOnline: true });
        cronSchedules = Array.isArray(res.data?.schedules) ? res.data.schedules : [];
      } catch (err) {
        cronErr = err.message;
      }
    }

    container.innerHTML = `
      <section class="card">
        <div style="display:flex;flex-wrap:wrap;gap:8px;">
          <button class="btn ${activeTab === "local_vault" ? "btn-primary" : ""}" data-ctab="local_vault">🔐 Cofre Offline (AES-GCM)</button>
          <button class="btn ${activeTab === "server_vault" ? "btn-primary" : ""}" data-ctab="server_vault">☁️ Cofre do Servidor (Online)</button>
          <button class="btn ${activeTab === "cron" ? "btn-primary" : ""}" data-ctab="cron">⏱️ Cron &amp; Ações Online</button>
        </div>
        ${feedback ? `<p class="${feedbackIsError ? "auth-error" : "muted"}" style="margin:12px 0 0;font-size:0.85rem;">${escapeHtml(feedback)}</p>` : ""}
      </section>
      <section id="cofre-body" class="content" style="padding:0;"></section>
    `;

    container.querySelectorAll("button[data-ctab]").forEach((btn) => {
      btn.addEventListener("click", () => {
        activeTab = btn.dataset.ctab;
        setFeedback("");
        render();
      });
    });

    const body = container.querySelector("#cofre-body");

    if (activeTab === "local_vault") {
      body.innerHTML = `
        <section class="card">
          <h2 class="section-title" style="margin-top:0;">Adicionar Entrada Criptografada (IndexedDB)</h2>
          <p class="muted" style="font-size:0.84rem;margin:0 0 12px;">
            Criptografado localmente com <strong>AES-GCM 256-bit + PBKDF2 (250k)</strong>.
            A senha mestra nunca é salva no navegador — apenas o texto cifrado vai para o IndexedDB.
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
            <h2 class="section-title">Entradas no IndexedDB (${localItems.length})</h2>
            <input id="lv-unlock-pass" class="input" type="password" autocomplete="off" style="max-width:260px;" placeholder="Senha mestra p/ revelar" />
          </div>
          <div class="table-wrap">
            <table class="data-table">
              <thead><tr><th>Rótulo</th><th>Valor</th><th>Atualizado</th><th>Ação</th></tr></thead>
              <tbody>
                ${localItems.length
                  ? localItems
                      .map(
                        (item) => `
                        <tr>
                          <td><strong>${escapeHtml(item.label)}</strong></td>
                          <td class="mono" data-secret-slot="${escapeHtml(item.id)}">••••••••</td>
                          <td class="muted">${escapeHtml(formatDateTimeBr(item.updatedAt))}</td>
                          <td><button class="btn" data-decrypt-id="${escapeHtml(item.id)}">👁️ Ver senha</button></td>
                        </tr>`
                      )
                      .join("")
                  : `<tr><td colspan="4" class="muted">Nenhuma entrada criptografada salva ainda.</td></tr>`}
              </tbody>
            </table>
          </div>
        </section>
      `;

      body.querySelector("#lv-form").addEventListener("submit", async (e) => {
        e.preventDefault();
        const label = body.querySelector("#lv-label").value;
        const plaintext = body.querySelector("#lv-secret").value;
        const passphrase = body.querySelector("#lv-pass").value;
        try {
          const encrypted = await encryptSecret({ label, plaintext, passphrase });
          await saveEncryptedVaultItem(encrypted);
          setFeedback(`Entrada "${encrypted.label}" criptografada e salva no IndexedDB.`);
          await render();
        } catch (err) {
          setFeedback(err.message, true);
          await render();
        }
      });

      body.querySelectorAll("button[data-decrypt-id]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          const id = btn.dataset.decryptId;
          const record = localItems.find((i) => i.id === id);
          const slot = body.querySelector(`[data-secret-slot="${CSS.escape(id)}"]`);
          const passInput = body.querySelector("#lv-unlock-pass");
          const passphrase = passInput ? passInput.value : "";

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
            scheduleAutoHide(slot);
          } catch (err) {
            setFeedback(err.message, true);
            await render();
          }
        });
      });
    } else if (activeTab === "server_vault") {
      let srvPage = 1;
      let srvPageSize = 25;

      body.innerHTML = `
        <section class="card">
          <h2 class="section-title" style="margin-top:0;">Cofre do Servidor (PostgreSQL • Fail-Closed)</h2>
          <p class="muted" style="font-size:0.84rem;margin:0 0 12px;">
            Exibe apenas metadados via <code>GET /api/v1/senhas</code>. Ao clicar em <strong>Ver senha</strong>,
            o backend descriptografa sob demanda via <code>POST /reveal</code> com <code>Cache-Control: no-store</code>.
          </p>
          ${serverErr ? `<p class="auth-error">${escapeHtml(serverErr)}</p>` : ""}
          <div class="table-wrap">
            <table class="data-table">
              <thead><tr><th>Título</th><th>Categoria</th><th>Usuário</th><th>Senha</th><th>Ação</th></tr></thead>
              <tbody id="srv-vault-tbody"></tbody>
            </table>
          </div>
          <div id="srv-vault-pagination"></div>
        </section>
      `;

      const srvTbody = body.querySelector("#srv-vault-tbody");
      const srvPgEl = body.querySelector("#srv-vault-pagination");

      function drawServerVault() {
        const totalPages = Math.max(1, Math.ceil(serverMeta.length / srvPageSize));
        if (srvPage > totalPages) srvPage = totalPages;
        const start = (srvPage - 1) * srvPageSize;
        const pageItems = serverMeta.slice(start, start + srvPageSize);

        srvTbody.innerHTML = pageItems.length
          ? pageItems
              .map(
                (item) => `
                <tr>
                  <td><strong>${escapeHtml(item.titulo)}</strong></td>
                  <td><span class="nav-badge">${escapeHtml(item.categoria || "—")}</span></td>
                  <td class="mono">${escapeHtml(item.usuario || "—")}</td>
                  <td class="mono" data-srv-slot="${escapeHtml(item.id)}">••••••••</td>
                  <td><button class="btn" data-srv-reveal="${escapeHtml(item.id)}">👁️ Ver senha</button></td>
                </tr>`
              )
              .join("")
          : `<tr><td colspan="5" class="muted">${serverErr ? "Exige backend online autenticado." : "Nenhum registro no cofre do servidor."}</td></tr>`;

        srvTbody.querySelectorAll("button[data-srv-reveal]").forEach((btn) => {
          btn.addEventListener("click", async () => {
            const itemId = btn.dataset.srvReveal;
            const slot = srvTbody.querySelector(`[data-srv-slot="${CSS.escape(itemId)}"]`);
            if (!slot) return;
            if (slot.dataset.revealed === "true") {
              slot.textContent = "••••••••";
              slot.dataset.revealed = "false";
              btn.textContent = "👁️ Ver senha";
              return;
            }
            btn.disabled = true;
            try {
              const res = await apiFetch(`/api/v1/senhas/${encodeURIComponent(itemId)}/reveal`, {
                method: "POST",
                requireOnline: true,
                offlineCache: false,
              });
              slot.textContent = res.data?.secret || "—";
              slot.dataset.revealed = "true";
              btn.textContent = "🙈 Ocultar";
              scheduleAutoHide(slot);
            } catch (err) {
              setFeedback(err.message, true);
              await render();
            } finally {
              btn.disabled = false;
            }
          });
        });

        renderPagination(srvPgEl, {
          totalItems: serverMeta.length,
          page: srvPage,
          pageSize: srvPageSize,
          onPageChange: (next) => {
            srvPage = next;
            drawServerVault();
          },
          onPageSizeChange: (nextSize) => {
            srvPageSize = nextSize;
            srvPage = 1;
            drawServerVault();
          },
        });
      }

      drawServerVault();
    } else {
      body.innerHTML = `
        <section class="card">
          <h2 class="section-title" style="margin-top:0;">Agendamentos do Cron Daemon (Ações Online)</h2>
          <p class="muted" style="font-size:0.84rem;margin:0 0 12px;">
            Disparos de scrapers, syncs AD/SCCM e scripts PowerShell exigem o backend online.
          </p>
          ${cronErr ? `<p class="auth-error">${escapeHtml(cronErr)}</p>` : ""}
          <div class="table-wrap">
            <table class="data-table">
              <thead><tr><th>Task ID</th><th>Descrição</th><th>Status</th><th>Ações</th></tr></thead>
              <tbody>
                ${cronSchedules.length
                  ? cronSchedules
                      .map(
                        (s) => `
                        <tr>
                          <td class="mono"><strong>${escapeHtml(s.task_id)}</strong></td>
                          <td>${escapeHtml(s.nome || s.descricao || s.task_id)}</td>
                          <td><span class="nav-badge">${s.ativo ? "Ativo" : "Pausado"}</span></td>
                          <td style="display:flex;gap:6px;">
                            <button class="btn btn-primary" data-cron-trigger="${escapeHtml(s.task_id)}">▶ Disparar</button>
                            <button class="btn" data-cron-toggle="${escapeHtml(s.task_id)}" data-next-ativo="${s.ativo ? "0" : "1"}">${s.ativo ? "Pausar" : "Ativar"}</button>
                          </td>
                        </tr>`
                      )
                      .join("")
                  : `<tr><td colspan="4" class="muted">${cronErr ? "Exige backend online autenticado." : "Nenhuma rotina cadastrada."}</td></tr>`}
              </tbody>
            </table>
          </div>
        </section>
      `;

      body.querySelectorAll("button[data-cron-trigger]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          const taskId = btn.dataset.cronTrigger;
          btn.disabled = true;
          try {
            const res = await apiFetch(`/api/v1/cron/${encodeURIComponent(taskId)}/trigger`, {
              method: "POST",
              requireOnline: true,
              offlineCache: false,
            });
            setFeedback(res.data?.message || `Tarefa "${taskId}" disparada.`);
          } catch (err) {
            setFeedback(err.message, true);
          }
          await render();
        });
      });

      body.querySelectorAll("button[data-cron-toggle]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          const taskId = btn.dataset.cronToggle;
          const nextAtivo = btn.dataset.nextAtivo === "1";
          btn.disabled = true;
          try {
            const res = await apiFetch(`/api/v1/cron/${encodeURIComponent(taskId)}`, {
              method: "PATCH",
              requireOnline: true,
              offlineCache: false,
              body: { ativo: nextAtivo },
            });
            setFeedback(res.data?.message || `Tarefa "${taskId}" atualizada.`);
          } catch (err) {
            setFeedback(err.message, true);
          }
          await render();
        });
      });
    }
  }

  await render();
}
