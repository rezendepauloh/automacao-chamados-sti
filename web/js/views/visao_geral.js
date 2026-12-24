/**
 * View inicial (Visão Geral) — Shell PWA Fase 1.
 * Valida conectividade FastAPI, status do IndexedDB e permite disparar
 * sincronização em lote dos snapshots Tier 1.
 */

import { apiFetch, checkHealth, syncAllTier1Snapshots } from "../api.js";
import { escapeHtml, formatRelativeTime } from "../format.js";
import { getOfflineSnapshotCount, getSyncMeta, listSnapshotKeys } from "../offline-db.js";

export async function renderVisaoGeral(container, { onSyncComplete }) {
  container.innerHTML = `<div class="card muted">Carregando diagnóstico do ambiente...</div>`;

  const [health, snapshotCount, lastFullSync, keys] = await Promise.all([
    checkHealth(),
    getOfflineSnapshotCount(),
    getSyncMeta("lastFullSyncAt"),
    listSnapshotKeys(),
  ]);

  let apiInfo = null;
  let apiError = "";
  let infoFromCache = false;
  try {
    const res = await apiFetch("/api/v1/info");
    apiInfo = res.data;
    infoFromCache = res.fromCache;
  } catch (err) {
    apiError = err.message;
  }

  const keysRows = keys.length
    ? keys
        .map(
          (k) => `<tr><td class="mono">${escapeHtml(k)}</td><td><span class="nav-badge">IndexedDB</span></td></tr>`
        )
        .join("")
    : `<tr><td colspan="2" class="muted">Nenhum snapshot salvo ainda. Clique em <strong>Sincronizar Cache</strong>.</td></tr>`;

  container.innerHTML = `
    <section class="kpi-grid">
      <div class="card">
        <div class="kpi-label">Backend FastAPI</div>
        <div class="kpi-value" style="color:${health.online ? "var(--primary-color)" : "var(--warning-color)"};">
          ${health.online ? "Online" : "Offline"}
        </div>
        <div class="kpi-sub">${health.online ? `Banco: ${escapeHtml(health.data?.db_type || "ok")}` : "Operando via cache local"}</div>
      </div>

      <div class="card">
        <div class="kpi-label">Snapshots no IndexedDB</div>
        <div class="kpi-value">${snapshotCount}</div>
        <div class="kpi-sub">Último sync: ${escapeHtml(formatRelativeTime(lastFullSync))}</div>
      </div>

      <div class="card">
        <div class="kpi-label">Versão da API</div>
        <div class="kpi-value mono">${escapeHtml(apiInfo?.version || "—")}</div>
        <div class="kpi-sub">${infoFromCache ? "Lido do cache offline" : apiError ? escapeHtml(apiError) : "FastAPI + Uvicorn"}</div>
      </div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Sincronização Offline-First (Tier 1)</h2>
        <button id="vg-sync-btn" class="btn btn-primary">↻ Baixar Snapshots</button>
      </div>
      <p class="muted" style="margin:0 0 12px;font-size:0.88rem;">
        O <strong>PostgreSQL</strong> permanece como fonte da verdade quando online. Os dados de
        chamados, ramais, unidades, OXE, impressoras, cache SCCM e cron são baixados para o
        <strong>IndexedDB</strong> para consulta instantânea e disponibilidade offline.
      </p>
      <div id="vg-sync-log" class="muted mono" style="font-size:0.8rem;"></div>
    </section>

    <section class="card">
      <div class="section-header">
        <h2 class="section-title">Endpoints em Cache Local</h2>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Endpoint</th>
              <th>Origem</th>
            </tr>
          </thead>
          <tbody>${keysRows}</tbody>
        </table>
      </div>
    </section>
  `;

  const syncBtn = container.querySelector("#vg-sync-btn");
  const syncLog = container.querySelector("#vg-sync-log");
  if (syncBtn) {
    syncBtn.addEventListener("click", async () => {
      syncBtn.disabled = true;
      syncLog.textContent = "Iniciando sincronização...";
      const results = await syncAllTier1Snapshots((done, total, item) => {
        syncLog.textContent = `Sincronizando (${done}/${total}): ${item.label}...`;
      });
      const okCount = results.filter((r) => r.ok).length;
      const cacheCount = results.filter((r) => r.fromCache).length;
      syncLog.textContent = `Concluído: ${okCount} atualizados online, ${cacheCount} mantidos do cache.`;
      if (typeof onSyncComplete === "function") await onSyncComplete();
      await renderVisaoGeral(container, { onSyncComplete });
    });
  }
}

export function renderPlaceholder(container, title, description) {
  container.innerHTML = `
    <section class="card">
      <h2 class="section-title" style="margin-top:0;">${escapeHtml(title)}</h2>
      <p class="muted" style="margin-bottom:0;">${escapeHtml(description)}</p>
    </section>
  `;
}
