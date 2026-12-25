/**
 * Componente reutilizável de Barra Lateral Esquerda (Sidebar) — Sistema Bancada STI PWA.
 * - Funciona em todas as páginas/abas com conteúdo contextual dinâmico
 * - Botão de ocultar/exibir sempre visível no topo (desktop e mobile) + botão fechar interno
 * - Desktop (> 900px): recolhe/expande suavemente com persistência em localStorage
 * - Mobile (<= 900px): drawer deslizante com backdrop clicável e suporte a Escape
 */

import { escapeHtml } from "../format.js";

const STORAGE_KEY = "bancada_sidebar_collapsed_v1";
const MOBILE_BREAKPOINT = 900;

function isMobileViewport() {
  return window.innerWidth <= MOBILE_BREAKPOINT;
}

/**
 * Monta e controla o componente da barra lateral esquerda.
 * @param {object} opts
 * @param {HTMLElement} opts.mountEl Elemento `<aside id="sidebar">` ou container de montagem
 * @param {HTMLElement} opts.appShell Elemento `.app-shell`
 * @param {HTMLElement} opts.toggleBtn Botão sempre visível na topbar para abrir/ocultar
 * @param {() => Promise<void>|void} [opts.onSyncAll] Callback do botão "Sincronizar Cache"
 * @param {() => Promise<void>|void} [opts.onLogout] Callback do botão "Limpar Cache & Sair"
 */
export function createSidebar({ mountEl, appShell, toggleBtn, onSyncAll, onLogout }) {
  if (!mountEl || !appShell || !toggleBtn) {
    throw new Error("Elementos obrigatórios ausentes para createSidebar.");
  }

  mountEl.innerHTML = `
    <div class="sidebar-header">
      <div class="brand" style="border:none;padding:0;flex:1;min-width:0;">
        <img src="/icon.svg" alt="Bancada STI" />
        <div style="min-width:0;">
          <div class="brand-title">Bancada STI</div>
          <div class="brand-sub" data-sb-subtitle>MPMS • Filtros &amp; Ações</div>
        </div>
      </div>
      <button
        type="button"
        class="btn btn-sm sidebar-close-btn"
        data-sb-close
        title="Ocultar menu lateral"
        aria-label="Ocultar menu lateral"
      >✕</button>
    </div>

    <div id="sidebar-content" class="sidebar-content" data-sb-content></div>

    <div class="sidebar-footer">
      <button id="btn-sync-all" data-sb-sync class="btn btn-primary" type="button">↻ Sincronizar Cache</button>
      <button id="btn-logout" data-sb-logout class="btn btn-danger" type="button">Limpar Cache &amp; Sair</button>
    </div>
  `;

  // Backdrop clicável para fechar o drawer em telas móveis
  let backdrop = document.getElementById("sidebar-backdrop");
  if (!backdrop) {
    backdrop = document.createElement("div");
    backdrop.id = "sidebar-backdrop";
    backdrop.className = "sidebar-backdrop hidden";
    backdrop.setAttribute("aria-hidden", "true");
    document.body.appendChild(backdrop);
  }

  const contentEl = mountEl.querySelector("[data-sb-content]");
  const subtitleEl = mountEl.querySelector("[data-sb-subtitle]");
  const closeBtn = mountEl.querySelector("[data-sb-close]");
  const syncBtn = mountEl.querySelector("[data-sb-sync]");
  const logoutBtn = mountEl.querySelector("[data-sb-logout]");

  let desktopCollapsed = false;
  try {
    desktopCollapsed = localStorage.getItem(STORAGE_KEY) === "1";
  } catch {
    desktopCollapsed = false;
  }

  let mobileOpen = false;

  function syncUiState() {
    const mobile = isMobileViewport();
    const isVisible = mobile ? mobileOpen : !desktopCollapsed;

    if (mobile) {
      appShell.classList.remove("sidebar-collapsed");
      mountEl.classList.toggle("open", mobileOpen);
      backdrop.classList.toggle("hidden", !mobileOpen);
    } else {
      mountEl.classList.remove("open");
      backdrop.classList.add("hidden");
      appShell.classList.toggle("sidebar-collapsed", desktopCollapsed);
    }

    toggleBtn.setAttribute("aria-expanded", String(isVisible));
    toggleBtn.setAttribute(
      "title",
      isVisible ? "Ocultar menu lateral" : "Mostrar menu lateral"
    );
    toggleBtn.innerHTML = isVisible
      ? `<span class="sb-toggle-icon" aria-hidden="true">«</span><span class="sb-toggle-label">Ocultar</span>`
      : `<span class="sb-toggle-icon" aria-hidden="true">☰</span><span class="sb-toggle-label">Filtros</span>`;
  }

  function open() {
    if (isMobileViewport()) {
      mobileOpen = true;
    } else {
      desktopCollapsed = false;
      try {
        localStorage.setItem(STORAGE_KEY, "0");
      } catch {
        // ignore
      }
    }
    syncUiState();
  }

  function close() {
    if (isMobileViewport()) {
      mobileOpen = false;
    } else {
      desktopCollapsed = true;
      try {
        localStorage.setItem(STORAGE_KEY, "1");
      } catch {
        // ignore
      }
    }
    syncUiState();
  }

  function toggle() {
    if (isMobileViewport()) {
      mobileOpen = !mobileOpen;
    } else {
      desktopCollapsed = !desktopCollapsed;
      try {
        localStorage.setItem(STORAGE_KEY, desktopCollapsed ? "1" : "0");
      } catch {
        // ignore
      }
    }
    syncUiState();
  }

  function isOpen() {
    return isMobileViewport() ? mobileOpen : !desktopCollapsed;
  }

  function setSubtitle(text) {
    if (subtitleEl) {
      subtitleEl.textContent = text || "MPMS • Filtros & Ações";
    }
  }

  function setContent(html, { pageTitle = "" } = {}) {
    if (html && String(html).trim()) {
      contentEl.innerHTML = html;
    } else {
      const safeTitle = pageTitle ? escapeHtml(pageTitle) : "esta aba";
      contentEl.innerHTML = `
        <div class="sidebar-empty-card">
          <div style="font-weight:600;font-size:0.84rem;margin-bottom:4px;">${safeTitle}</div>
          <p class="muted" style="font-size:0.78rem;margin:0;">
            Sem filtros adicionais nesta página. Use as ações abaixo para sincronizar o cache offline ou encerrar a sessão.
          </p>
        </div>
      `;
    }
    return contentEl;
  }

  function setSection({ title = "", subtitle = "", html = "" } = {}) {
    if (subtitle) setSubtitle(subtitle);
    const header = title
      ? `<div style="font-weight:700;font-size:0.9rem;margin-bottom:4px;">${escapeHtml(title)}</div>`
      : "";
    return setContent(`${header}${html}`);
  }

  function setSyncBusy(busy) {
    if (syncBtn) syncBtn.disabled = Boolean(busy);
  }

  // Eventos
  toggleBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    toggle();
  });

  closeBtn.addEventListener("click", () => close());
  backdrop.addEventListener("click", () => close());

  window.addEventListener("resize", () => {
    if (!isMobileViewport() && mobileOpen) {
      mobileOpen = false;
    }
    syncUiState();
  });

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && isMobileViewport() && mobileOpen) {
      close();
    }
  });

  if (syncBtn && typeof onSyncAll === "function") {
    syncBtn.addEventListener("click", async () => {
      setSyncBusy(true);
      try {
        await onSyncAll();
      } finally {
        setSyncBusy(false);
      }
    });
  }

  if (logoutBtn && typeof onLogout === "function") {
    logoutBtn.addEventListener("click", async () => {
      if (isMobileViewport()) close();
      await onLogout();
    });
  }

  syncUiState();

  return {
    el: mountEl,
    contentEl,
    open,
    close,
    toggle,
    isOpen,
    setSubtitle,
    setContent,
    setSection,
    setSyncBusy,
  };
}
