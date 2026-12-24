/**
 * Roteador e Shell Principal — Bancada STI PWA.
 */

import {
  checkHealth,
  clearApiKey,
  getApiKey,
  onOfflineSnapshot,
  onUnauthorized,
  setApiKey,
  syncAllTier1Snapshots,
} from "./api.js";
import { formatRelativeTime } from "./format.js";
import { clearAllOfflineData } from "./offline-db.js";
import { renderChamados } from "./views/chamados.js";
import { renderCofre } from "./views/cofre.js";
import { renderEscalas } from "./views/escalas.js";
import { renderFaqs } from "./views/faqs.js";
import { renderInfraCache } from "./views/infra_cache.js";
import { renderOperacoes } from "./views/operacoes.js";
import { renderRamais } from "./views/ramais.js";
import { renderVisaoGeral } from "./views/visao_geral.js";

const VIEW_TITLES = {
  visao_geral: "Visão Geral",
  chamados: "Chamados",
  ramais: "Ramais & Unidades",
  faqs: "FAQs & Manuais",
  escalas: "Calendário & Escalas",
  infra_cache: "OXE / SCCM / Impressoras",
  operacoes: "Doações, Garantia & Notificações",
  cofre: "Cofre de Senhas (Criptografado)",
};

let currentView = "visao_geral";
let offlineMode = false;

const authGate = document.getElementById("auth-gate");
const authForm = document.getElementById("auth-form");
const authInput = document.getElementById("auth-key-input");
const authError = document.getElementById("auth-error");
const authOfflineBtn = document.getElementById("auth-offline-btn");
const sidebar = document.getElementById("sidebar");
const menuToggle = document.getElementById("menu-toggle");
const pageTitle = document.getElementById("page-title");
const statusPill = document.getElementById("status-pill");
const statusText = document.getElementById("status-text");
const offlineBanner = document.getElementById("offline-banner");
const viewContainer = document.getElementById("view-container");
const btnSyncAll = document.getElementById("btn-sync-all");
const btnLogout = document.getElementById("btn-logout");

function updateStatusPill(online) {
  statusPill.classList.remove("online", "offline");
  statusPill.classList.add(online ? "online" : "offline");
  statusText.textContent = online ? "Online • FastAPI" : "Offline • IndexedDB";
}

function showOfflineBanner(isOffline, savedAt) {
  if (isOffline) {
    offlineBanner.textContent = `Modo offline: exibindo snapshot local (${formatRelativeTime(savedAt)}).`;
    offlineBanner.classList.remove("hidden");
  } else {
    offlineBanner.classList.add("hidden");
  }
}

function showAuthGate(message = "") {
  authError.textContent = message;
  authError.classList.toggle("hidden", !message);
  authGate.classList.remove("hidden");
}

function hideAuthGate() {
  authGate.classList.add("hidden");
}

async function refreshHealth() {
  const { online } = await checkHealth();
  updateStatusPill(online && navigator.onLine);
  return online;
}

async function navigate(viewName) {
  currentView = VIEW_TITLES[viewName] ? viewName : "visao_geral";
  pageTitle.textContent = VIEW_TITLES[currentView];

  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === currentView);
  });
  sidebar.classList.remove("open");

  const url = new URL(window.location.href);
  url.searchParams.set("tab", currentView);
  window.history.replaceState({}, "", url);

  if (currentView === "visao_geral") {
    await renderVisaoGeral(viewContainer, { onSyncComplete: refreshHealth });
  } else if (currentView === "chamados") {
    await renderChamados(viewContainer);
  } else if (currentView === "ramais") {
    await renderRamais(viewContainer);
  } else if (currentView === "faqs") {
    await renderFaqs(viewContainer);
  } else if (currentView === "escalas") {
    await renderEscalas(viewContainer);
  } else if (currentView === "infra_cache") {
    await renderInfraCache(viewContainer);
  } else if (currentView === "operacoes") {
    await renderOperacoes(viewContainer);
  } else if (currentView === "cofre") {
    await renderCofre(viewContainer);
  }
}

async function registerServiceWorker() {
  if (!("serviceWorker" in navigator)) return;
  try {
    await navigator.serviceWorker.register("/sw.js", { scope: "/" });
  } catch (err) {
    console.warn("Service Worker não registrado:", err);
  }
}

function bindEvents() {
  document.querySelectorAll(".nav-item[data-view]").forEach((btn) => {
    btn.addEventListener("click", () => navigate(btn.dataset.view));
  });

  menuToggle.addEventListener("click", () => sidebar.classList.toggle("open"));

  authForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const key = authInput.value.trim();
    if (key.length < 16) {
      showAuthGate("A API Key deve ter pelo menos 16 caracteres.");
      return;
    }
    offlineMode = false;
    setApiKey(key);
    hideAuthGate();
    await refreshHealth();
    await navigate(currentView);
  });

  authOfflineBtn.addEventListener("click", async () => {
    offlineMode = true;
    hideAuthGate();
    updateStatusPill(false);
    await navigate(currentView);
  });

  btnSyncAll.addEventListener("click", async () => {
    btnSyncAll.disabled = true;
    await syncAllTier1Snapshots();
    btnSyncAll.disabled = false;
    await refreshHealth();
    if (currentView === "visao_geral") {
      await renderVisaoGeral(viewContainer, { onSyncComplete: refreshHealth });
    }
  });

  btnLogout.addEventListener("click", async () => {
    offlineMode = false;
    clearApiKey();
    await clearAllOfflineData();
    showAuthGate("Cache offline e chave de sessão removidos.");
  });

  window.addEventListener("online", () => {
    if (!offlineMode) refreshHealth();
  });
  window.addEventListener("offline", () => updateStatusPill(false));

  onUnauthorized(() => {
    if (offlineMode) return;
    showAuthGate("Chave ausente ou inválida (401/403).");
  });
  onOfflineSnapshot((isOff, savedAt) => showOfflineBanner(isOff, savedAt));
}

async function bootstrap() {
  await registerServiceWorker();
  bindEvents();

  const initialTab = new URL(window.location.href).searchParams.get("tab") || "visao_geral";
  currentView = VIEW_TITLES[initialTab] ? initialTab : "visao_geral";

  await refreshHealth();
  if (!getApiKey()) {
    showAuthGate();
    return;
  }
  await navigate(currentView);
}

bootstrap();
