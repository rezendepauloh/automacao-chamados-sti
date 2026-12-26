/**
 * Roteador e Shell Principal — Painel de Chamados - STI (PWA).
 * Reproduz a estrutura exata de dashboard.py / src/components/header.py:
 * - Popover "☰ Menu" no canto superior direito com os 20 slugs oficiais (?tab=...)
 * - Barra lateral esquerda retrátil para filtros contextuais da aba ativa
 * - Modal reutilizável (#ff4b4b) substituindo st.dialog sem limitações de checkbox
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
import { createSidebar } from "./components/sidebar.js";
import { escapeHtml, formatRelativeTime } from "./format.js";
import { clearAllOfflineData } from "./offline-db.js";
import { renderActiveDirectory } from "./views/active_directory.js";
import { renderCalendarioGeral } from "./views/calendario_geral.js";
import { renderChamados } from "./views/chamados.js";
import { renderCofre } from "./views/cofre.js";
import { renderConfiguracoes } from "./views/configuracoes.js";
import { renderDoacoes } from "./views/doacoes.js";
import { renderFaqs } from "./views/faqs.js";
import { renderFerias } from "./views/ferias.js";
import { renderFiscalizacao } from "./views/fiscalizacao.js";
import { renderGarantia } from "./views/garantia.js";
import { renderImpressoras } from "./views/impressoras.js";
import { renderMapas } from "./views/mapas.js";
import { renderModulosExtra } from "./views/modulos_extra.js";
import { renderNotificacoes } from "./views/notificacoes.js";
import { renderOxe } from "./views/oxe.js";
import { renderPlantoes } from "./views/plantoes.js";
import { renderPortarias } from "./views/portarias.js";
import { renderRamais } from "./views/ramais.js";
import { renderSccm } from "./views/sccm.js";
import { renderScriptsAutomacao } from "./views/scripts_automacao.js";
import { renderViagens } from "./views/viagens.js";
import { renderVisaoGeral } from "./views/visao_geral.js";

// Mesmos rótulos e slugs de src/components/header.py
const MENU_ITEMS = [
  { slug: "chamados", label: "📋 Painel de Chamados" },
  { slug: "unidades", label: "🏢 Catálogo de Unidades" },
  { slug: "central-telefonica", label: "📞 Central Telefônica (OXE)" },
  { slug: "plantoes", label: "📅 Plantões da Bancada" },
  { slug: "ferias", label: "🏖️ Férias da Bancada" },
  { slug: "calendario-geral", label: "📅 Calendário Geral" },
  { slug: "portarias", label: "📜 Portarias da Bancada" },
  { slug: "mapa", label: "📍 Mapa & Localização" },
  { slug: "redistribuicao", label: "🖥️ Doação & Redistribuição" },
  { slug: "fiscalizacao", label: "📜 Fiscalização de Contratos" },
  { slug: "viagens", label: "✈️ Viagens da Bancada" },
  { slug: "garantia", label: "🛡️ Controle de Garantia" },
  { slug: "impressoras", label: "🖨️ Impressoras (PaperCut)" },
  { slug: "active-directory", label: "🌳 Active Directory (AD)" },
  { slug: "sccm", label: "💻 Inventário SCCM" },
  { slug: "faq", label: "📚 FAQ & Tutoriais" },
  { slug: "scripts-automacao", label: "⚡ Scripts de Automação" },
  { slug: "senhas", label: "🔐 Cofre de Senhas" },
];

const FOOTER_ITEMS = [
  { slug: "configuracoes", label: "⚙️ Configurações" },
  { slug: "notificacoes", label: "🔔 Central de Notificações" },
];

const ALL_ITEMS = [...MENU_ITEMS, ...FOOTER_ITEMS];
const TITLE_BY_SLUG = Object.fromEntries(ALL_ITEMS.map((i) => [i.slug, i.label]));

let currentSlug = "chamados";
let offlineMode = false;
let currentUser = null;

const appShell = document.getElementById("app-shell");
const sidebarMount = document.getElementById("sidebar");
const sidebarToggle = document.getElementById("sidebar-toggle");
const menuPopoverBtn = document.getElementById("menu-popover-btn");
const menuPopover = document.getElementById("menu-popover");
const menuPopoverUser = document.getElementById("menu-popover-user");
const menuPopoverItems = document.getElementById("menu-popover-items");
const menuPopoverFooter = document.getElementById("menu-popover-footer");
const authGate = document.getElementById("auth-gate");
const authForm = document.getElementById("auth-form");
const authUserInput = document.getElementById("auth-user-input");
const authPassInput = document.getElementById("auth-pass-input");
const authSubmitBtn = document.getElementById("auth-submit-btn");
const authError = document.getElementById("auth-error");
const authOfflineBtn = document.getElementById("auth-offline-btn");
const pageTitle = document.getElementById("page-title");
const statusPill = document.getElementById("status-pill");
const statusText = document.getElementById("status-text");
const offlineBanner = document.getElementById("offline-banner");
const viewContainer = document.getElementById("view-container");
const modalBackdrop = document.getElementById("modal-backdrop");
const modalTitle = document.getElementById("modal-title");
const modalBody = document.getElementById("modal-body");
const modalClose = document.getElementById("modal-close");

const sidebarComponent = createSidebar({
  mountEl: sidebarMount,
  appShell,
  toggleBtn: sidebarToggle,
  onSyncAll: async () => {
    await syncAllTier1Snapshots();
    await refreshHealth();
    if (currentSlug === "configuracoes") {
      await renderConfiguracoes(viewContainer, {
        openModal,
        closeModal,
        navigate,
        sidebar: sidebarComponent,
        setSidebarHtml,
        onSyncComplete: refreshHealth,
      });
    }
  },
  onLogout: async () => {
    offlineMode = false;
    clearApiKey();
    try {
      await fetch("/api/auth/logout", { method: "POST", credentials: "same-origin" });
    } catch {
      // ignora erro de rede no logout
    }
    await clearAllOfflineData();
    showAuthGate("Sessão encerrada e cache offline removido.");
  },
});

export function openModal({ title, html }) {
  modalTitle.textContent = title || "Detalhes";
  modalBody.innerHTML = html || "";
  modalBackdrop.classList.remove("hidden");
  return modalBody;
}

export function closeModal() {
  modalBackdrop.classList.add("hidden");
  modalBody.innerHTML = "";
}

function setSidebarHtml(html) {
  return sidebarComponent.setContent(html, {
    pageTitle: TITLE_BY_SLUG[currentSlug] || "",
  });
}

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

function closeMenuPopover() {
  menuPopover.classList.add("hidden");
  menuPopoverBtn.setAttribute("aria-expanded", "false");
}

async function performLogout() {
  offlineMode = false;
  currentUser = null;
  clearApiKey();
  closeMenuPopover();
  try {
    await fetch("/api/auth/logout", { method: "POST", credentials: "same-origin" });
  } catch {
    // ignora erro de rede no logout
  }
  await clearAllOfflineData();
  renderMenuPopover();
  showAuthGate("Sessão encerrada e cache offline removido.");
}

function renderMenuPopover() {
  if (menuPopoverUser) {
    if (currentUser) {
      const displayName = currentUser.display_name || currentUser.username || "Usuário";
      const username = currentUser.username || "";
      const role = currentUser.role || "viewer";
      menuPopoverUser.innerHTML = `
        <div class="menu-popover-user-info">
          <span class="menu-popover-user-name">👤 ${escapeHtml(displayName)}</span>
          <span class="menu-popover-user-meta">${escapeHtml(username)}${username ? " • " : ""}${escapeHtml(role)}</span>
        </div>
        <button id="menu-logout-btn" class="menu-logout-btn" type="button" title="Encerrar sessão">🚪 Sair</button>
      `;
    } else if (offlineMode) {
      menuPopoverUser.innerHTML = `
        <div class="menu-popover-user-info">
          <span class="menu-popover-user-name">📴 Modo Offline</span>
          <span class="menu-popover-user-meta">Cache local (IndexedDB)</span>
        </div>
        <button id="menu-logout-btn" class="menu-logout-btn" type="button" title="Ir para login">🔑 Entrar</button>
      `;
    } else {
      menuPopoverUser.innerHTML = `
        <div class="menu-popover-user-info">
          <span class="menu-popover-user-name">👤 Sessão ativa</span>
          <span class="menu-popover-user-meta">FastAPI • Bancada STI</span>
        </div>
        <button id="menu-logout-btn" class="menu-logout-btn" type="button" title="Encerrar sessão">🚪 Sair</button>
      `;
    }
    menuPopoverUser.querySelector("#menu-logout-btn")?.addEventListener("click", performLogout);
  }

  const renderBtn = (item) => `
    <div class="menu-item-row">
      <button class="menu-item ${item.slug === currentSlug ? "active" : ""}" data-slug="${escapeHtml(item.slug)}" type="button">
        <span>${escapeHtml(item.label)}</span>
      </button>
      <a class="menu-item-ext" href="/?tab=${encodeURIComponent(item.slug)}" target="_blank" rel="noopener noreferrer" title="Abrir ${escapeHtml(item.label)} em nova aba" aria-label="Abrir ${escapeHtml(item.label)} em nova aba">↗</a>
    </div>
  `;
  menuPopoverItems.innerHTML = MENU_ITEMS.map(renderBtn).join("");
  menuPopoverFooter.innerHTML = FOOTER_ITEMS.map(renderBtn).join("");

  menuPopover.querySelectorAll("button[data-slug]").forEach((btn) => {
    btn.addEventListener("click", () => {
      closeMenuPopover();
      navigate(btn.dataset.slug);
    });
  });
  menuPopover.querySelectorAll("a.menu-item-ext").forEach((link) => {
    link.addEventListener("click", () => closeMenuPopover());
  });
}

async function refreshHealth() {
  const { online } = await checkHealth();
  updateStatusPill(online && navigator.onLine);
  return online;
}

async function navigate(slug) {
  if (slug === "visao_geral") {
    slug = "configuracoes";
    const u = new URL(window.location.href);
    u.searchParams.set("tab", "configuracoes");
    u.searchParams.set("subtab", "pwa");
    window.history.replaceState({}, "", u);
  }
  currentSlug = TITLE_BY_SLUG[slug] ? slug : "chamados";
  pageTitle.textContent = TITLE_BY_SLUG[currentSlug];
  renderMenuPopover();

  const url = new URL(window.location.href);
  url.searchParams.set("tab", currentSlug);
  window.history.replaceState({}, "", url);

  // Reseta sidebar contextual ao trocar de aba (e fecha drawer no mobile)
  sidebarComponent.setSubtitle("MPMS • Filtros & Ações");
  setSidebarHtml("");
  if (window.innerWidth <= 900) {
    sidebarComponent.close();
  }

  const ctx = {
    openModal,
    closeModal,
    navigate,
    sidebar: sidebarComponent,
    setSidebarHtml,
    onSyncComplete: refreshHealth,
  };

  if (currentSlug === "chamados") {
    await renderChamados(viewContainer, ctx);
  } else if (currentSlug === "unidades") {
    await renderRamais(viewContainer, ctx);
  } else if (currentSlug === "faq") {
    await renderFaqs(viewContainer, ctx);
  } else if (currentSlug === "plantoes") {
    await renderPlantoes(viewContainer, ctx);
  } else if (currentSlug === "ferias") {
    await renderFerias(viewContainer, ctx);
  } else if (currentSlug === "viagens") {
    await renderViagens(viewContainer, ctx);
  } else if (currentSlug === "calendario-geral") {
    await renderCalendarioGeral(viewContainer, ctx);
  } else if (currentSlug === "central-telefonica") {
    await renderOxe(viewContainer, ctx);
  } else if (currentSlug === "sccm") {
    await renderSccm(viewContainer, ctx);
  } else if (currentSlug === "impressoras") {
    await renderImpressoras(viewContainer, ctx);
  } else if (currentSlug === "active-directory") {
    await renderActiveDirectory(viewContainer, ctx);
  } else if (currentSlug === "redistribuicao") {
    await renderDoacoes(viewContainer, ctx);
  } else if (currentSlug === "garantia") {
    await renderGarantia(viewContainer, ctx);
  } else if (currentSlug === "notificacoes") {
    await renderNotificacoes(viewContainer, ctx);
  } else if (currentSlug === "portarias") {
    await renderPortarias(viewContainer, ctx);
  } else if (currentSlug === "mapa") {
    await renderMapas(viewContainer, ctx);
  } else if (currentSlug === "fiscalizacao") {
    await renderFiscalizacao(viewContainer, ctx);
  } else if (currentSlug === "scripts-automacao") {
    await renderScriptsAutomacao(viewContainer, ctx);
  } else if (currentSlug === "configuracoes") {
    await renderConfiguracoes(viewContainer, ctx);
  } else if (currentSlug === "senhas") {
    await renderCofre(viewContainer, ctx);
  } else {
    await renderChamados(viewContainer, ctx);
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
  menuPopoverBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    const open = menuPopover.classList.toggle("hidden") === false;
    menuPopoverBtn.setAttribute("aria-expanded", String(open));
  });

  document.addEventListener("click", (e) => {
    if (!menuPopover.contains(e.target) && e.target !== menuPopoverBtn) {
      closeMenuPopover();
    }
  });

  modalClose.addEventListener("click", closeModal);
  modalBackdrop.addEventListener("click", (e) => {
    if (e.target === modalBackdrop) closeModal();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      closeModal();
      closeMenuPopover();
    }
  });

  authForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const username = authUserInput.value.trim();
    const password = authPassInput.value;
    if (!username || !password) {
      showAuthGate("Informe seu usuário e senha.");
      return;
    }
    authSubmitBtn.disabled = true;
    authSubmitBtn.textContent = "Entrando...";
    try {
      const resp = await fetch("/api/auth/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        credentials: "same-origin",
        body: JSON.stringify({ username, password }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        showAuthGate(data.detail || "Usuário ou senha inválidos.");
        return;
      }
      offlineMode = false;
      currentUser = data.user || { username, display_name: username, role: "" };
      clearApiKey();
      authPassInput.value = "";
      hideAuthGate();
      renderMenuPopover();
      await refreshHealth();
      await navigate(currentSlug);
    } catch {
      showAuthGate("Não foi possível conectar ao servidor.");
    } finally {
      authSubmitBtn.disabled = false;
      authSubmitBtn.textContent = "Entrar";
    }
  });

  authOfflineBtn.addEventListener("click", async () => {
    offlineMode = true;
    currentUser = null;
    hideAuthGate();
    updateStatusPill(false);
    renderMenuPopover();
    await navigate(currentSlug);
  });

  window.addEventListener("online", () => {
    if (!offlineMode) refreshHealth();
  });
  window.addEventListener("offline", () => updateStatusPill(false));

  onUnauthorized(() => {
    if (offlineMode) return;
    showAuthGate("Sessão expirada ou não autenticada. Faça login novamente.");
  });
  onOfflineSnapshot((isOff, savedAt) => showOfflineBanner(isOff, savedAt));
}

async function hasActiveSession() {
  if (getApiKey()) return true;
  try {
    const resp = await fetch("/api/auth/me", { credentials: "same-origin", cache: "no-store" });
    if (!resp.ok) return false;
    const data = await resp.json().catch(() => ({}));
    if (data.user) {
      currentUser = data.user;
    }
    return true;
  } catch {
    return false;
  }
}

async function bootstrap() {
  await registerServiceWorker();
  bindEvents();

  const initialTab = new URL(window.location.href).searchParams.get("tab") || "chamados";
  currentSlug = TITLE_BY_SLUG[initialTab] ? initialTab : "chamados";
  renderMenuPopover();

  await refreshHealth();
  const authenticated = await hasActiveSession();
  if (!authenticated) {
    showAuthGate();
    return;
  }
  await navigate(currentSlug);
}

bootstrap();
