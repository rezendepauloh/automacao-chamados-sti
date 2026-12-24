/**
 * Cliente HTTP da API FastAPI — Sistema Bancada STI.
 * - Mantém a API Key apenas em memória / sessionStorage (nunca em IndexedDB/localStorage)
 * - Suporta cache-first / stale-while-revalidate com snapshots no IndexedDB
 * - Cai automaticamente para o snapshot offline quando o backend estiver inacessível
 * - Permite exigir backend ativo (`requireOnline: true`) para ações de escrita/sync
 */

import { readSnapshot, saveSnapshot, setSyncMeta } from "./offline-db.js";

const SESSION_KEY_NAME = "bancada_api_key_session";

let _apiKeyMemory = "";
let _unauthorizedHandler = null;
let _offlineBannerHandler = null;

export function getApiKey() {
  if (_apiKeyMemory) return _apiKeyMemory;
  try {
    const saved = sessionStorage.getItem(SESSION_KEY_NAME) || "";
    if (saved) _apiKeyMemory = saved;
    return saved;
  } catch {
    return "";
  }
}

export function setApiKey(key) {
  const clean = String(key || "").trim();
  _apiKeyMemory = clean;
  try {
    if (clean) {
      sessionStorage.setItem(SESSION_KEY_NAME, clean);
    } else {
      sessionStorage.removeItem(SESSION_KEY_NAME);
    }
  } catch {
    // Modo restrito
  }
}

export function clearApiKey() {
  setApiKey("");
}

export function onUnauthorized(callback) {
  _unauthorizedHandler = callback;
}

export function onOfflineSnapshot(callback) {
  _offlineBannerHandler = callback;
}

export async function getCachedSnapshot(path) {
  return readSnapshot(path);
}

export async function checkHealth() {
  try {
    const resp = await fetch("/health", { cache: "no-store" });
    const data = await resp.json();
    return { online: resp.ok && Boolean(data.db_ok), data };
  } catch {
    return { online: false, data: null };
  }
}

export async function apiFetch(path, options = {}) {
  const method = (options.method || "GET").toUpperCase();
  const isGet = method === "GET";
  const requireOnline = Boolean(options.requireOnline);
  const cacheable =
    isGet &&
    !requireOnline &&
    !path.startsWith("/api/auth/") &&
    !path.startsWith("/api/v1/senhas") &&
    !path.includes("/reveal") &&
    options.offlineCache !== false;

  const headers = new Headers(options.headers || {});
  const apiKey = getApiKey();
  if (apiKey && !headers.has("X-API-Key") && !headers.has("Authorization")) {
    headers.set("X-API-Key", apiKey);
  }

  let body = options.body;
  if (body && !(body instanceof FormData) && typeof body === "object") {
    headers.set("Content-Type", "application/json");
    body = JSON.stringify(body);
  }

  try {
    const resp = await fetch(path, {
      ...options,
      method,
      headers,
      body,
      credentials: "same-origin",
    });

    if (resp.status === 401 || resp.status === 403) {
      if (typeof _unauthorizedHandler === "function") {
        _unauthorizedHandler(resp.status);
      }
      const err = new Error(
        resp.status === 401
          ? "Chave da API ausente. Informe uma API Key válida."
          : "Chave da API inválida."
      );
      err.status = resp.status;
      throw err;
    }

    const contentType = resp.headers.get("content-type") || "";
    const payload = contentType.includes("application/json")
      ? await resp.json()
      : await resp.text();

    if (!resp.ok) {
      const detail =
        (payload && typeof payload === "object" && payload.detail) ||
        `Erro HTTP ${resp.status}`;
      const err = new Error(typeof detail === "string" ? detail : JSON.stringify(detail));
      err.status = resp.status;
      throw err;
    }

    if (cacheable && payload && typeof payload === "object") {
      await saveSnapshot(path, payload);
      if (typeof _offlineBannerHandler === "function") {
        _offlineBannerHandler(false, null);
      }
    }

    return { data: payload, fromCache: false, savedAt: Date.now() };
  } catch (err) {
    // Erros HTTP explícitos (4xx/5xx exceto falha de rede) não devem mascarar credenciais inválidas
    if (err && typeof err.status === "number" && err.status >= 400 && err.status < 500) {
      throw err;
    }

    if (cacheable) {
      const snap = await readSnapshot(path);
      if (snap && snap.data) {
        if (typeof _offlineBannerHandler === "function") {
          _offlineBannerHandler(true, snap.savedAt);
        }
        return { data: snap.data, fromCache: true, savedAt: snap.savedAt };
      }
    }

    throw err;
  }
}

export const TIER1_SYNC_ENDPOINTS = [
  { label: "Chamados", path: "/api/v1/chamados?status=Aberto&limit=200" },
  { label: "Ramais", path: "/api/v1/ramais?limit=500" },
  { label: "Unidades", path: "/api/v1/unidades?limit=500" },
  { label: "OXE", path: "/api/v1/oxe?limit=2000" },
  { label: "Impressoras", path: "/api/v1/impressoras" },
  { label: "SCCM (Cache)", path: "/api/v1/sccm?limit=200" },
  { label: "Cron", path: "/api/v1/cron" },
  { label: "Plantões", path: "/api/v1/plantoes?limit=500" },
  { label: "Férias", path: "/api/v1/ferias?limit=500" },
  { label: "Viagens", path: "/api/v1/viagens?limit=500" },
  { label: "Eventos", path: "/api/v1/eventos?limit=500" },
  { label: "FAQs & Manuais", path: "/api/v1/faqs?limit=200" },
  { label: "Doações & DMP", path: "/api/v1/doacoes?limit=500" },
  { label: "Garantia", path: "/api/v1/garantia?limit=500" },
  { label: "Notificações", path: "/api/v1/notificacoes?limit=200" },
];

export async function syncAllTier1Snapshots(onProgress) {
  const results = [];
  for (const item of TIER1_SYNC_ENDPOINTS) {
    try {
      const res = await apiFetch(item.path, { requireOnline: false });
      results.push({ ...item, ok: !res.fromCache, fromCache: res.fromCache });
    } catch (err) {
      results.push({ ...item, ok: false, error: err.message });
    }
    if (typeof onProgress === "function") {
      onProgress(results.length, TIER1_SYNC_ENDPOINTS.length, item);
    }
  }
  const anyFresh = results.some((r) => r.ok);
  if (anyFresh) {
    await setSyncMeta("lastFullSyncAt", Date.now());
  }
  return results;
}
