/**
 * View dedicada: FAQ, Tutoriais & Links Úteis — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/links_faqs.py:
 * - 4 subabas com filtros e ações dedicadas no menu lateral esquerdo:
 *   1) 📚 FAQs & Tutoriais (SharePoint) — leitor modal com zoom A-/100%/A+, marked + DOMPurify (vendored), exportação HTML offline e link SharePoint
 *   2) 🎥 Vídeos FAQ (Tutoriais) — streaming local HTTP Range, upload .mp4/.webm/.mkv, VLC bancada:// e SharePoint
 *   3) 🖼️ Imagens FAQ (Galeria) — pastas agrupadas, carrossel modal (Anterior/Próximo + setas), upload múltiplo e SharePoint
 *   4) 🔗 Links Úteis da Bancada — atalhos rápidos com busca e paginação
 * - Sincronização do catálogo SharePoint via SSE (createLiveLogAccordion)
 */

import { apiFetch, getApiKey } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { renderPagination } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

const _loadedScripts = new Map();
function loadVendorScript(src) {
  if (_loadedScripts.has(src)) return _loadedScripts.get(src);
  const p = new Promise((resolve, reject) => {
    const existing = document.querySelector(`script[src="${src}"]`);
    if (existing) {
      resolve();
      return;
    }
    const el = document.createElement("script");
    el.src = src;
    el.async = true;
    el.onload = () => resolve();
    el.onerror = () => reject(new Error(`Falha ao carregar ${src}`));
    document.head.appendChild(el);
  });
  _loadedScripts.set(src, p);
  return p;
}

async function ensureMarkdownLibs() {
  try {
    await Promise.all([
      loadVendorScript("/vendor/marked/marked.min.js"),
      loadVendorScript("/vendor/dompurify/purify.min.js"),
    ]);
  } catch (err) {
    console.warn("Libs vendored de Markdown/Sanitização indisponíveis:", err);
  }
}

function sanitizeHtml(rawHtml) {
  if (window.DOMPurify && typeof window.DOMPurify.sanitize === "function") {
    return window.DOMPurify.sanitize(String(rawHtml || ""), {
      ADD_TAGS: ["video", "source", "figure", "figcaption"],
      ADD_ATTR: ["target", "rel", "loading", "controls", "preload", "src", "poster", "type"],
      FORBID_TAGS: ["script", "style", "iframe", "object", "embed"],
      ALLOWED_URI_REGEXP: /^(?:(?:https?|mailto|bancada|data|blob):|\/|#)/i,
    });
  }
  return escapeHtml(String(rawHtml || "")).replace(/\n/g, "<br>");
}

function renderFaqContentHtml(item) {
  const raw = String(item?.conteudo || "");
  if (!raw.trim()) {
    return `<div class="muted" style="padding:16px 0;">O conteúdo detalhado deste FAQ ainda não foi sincronizado localmente. Use o botão <strong>SharePoint ↗</strong> acima.</div>`;
  }
  if (!item.is_html && window.marked && typeof window.marked.parse === "function") {
    return sanitizeHtml(window.marked.parse(raw));
  }
  return sanitizeHtml(raw);
}

function buildAuthHeaders() {
  const key = getApiKey();
  return key ? { "X-API-Key": key } : {};
}

export async function renderFaqs(container, ctx = {}) {
  const { openModal, closeModal, setSidebarHtml, sidebar } = ctx;
  const showModal = (title, html) => openModal?.({ title, html });
  container.innerHTML = `<div class="card muted">Carregando FAQs, vídeos, imagens e links...</div>`;

  // Pré-carrega libs vendored sem bloquear a renderização de erro
  const libsPromise = ensureMarkdownLibs();

  let payload = null;
  let fromCache = false;
  let savedAt = null;

  async function fetchPayload() {
    const res = await apiFetch("/api/v1/faqs/full", { offlineCache: true });
    payload = res.data || {};
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await Promise.all([fetchPayload(), libsPromise]);
  } catch (err) {
    container.innerHTML = `
      <section class="card">
        <h2 class="section-title" style="margin-top:0;">📚 FAQ &amp; Tutoriais</h2>
        <p class="auth-error">Não foi possível carregar o catálogo: ${escapeHtml(err.message)}</p>
      </section>
    `;
    return;
  }

  const getFaqs = () => (Array.isArray(payload.faqs) ? payload.faqs : []);
  const getVideos = () => (Array.isArray(payload.videos) ? payload.videos : []);
  const getFolders = () => (Array.isArray(payload.imagens_folders) ? payload.imagens_folders : []);
  const getLinks = () => (Array.isArray(payload.links_uteis) ? payload.links_uteis : []);
  const getCfg = () => payload.config || {};
  const getCounts = () => payload.counts || {};

  const state = {
    activeTab: "sharepoint", // sharepoint | videos | imagens | links
    // FAQs
    faqSearch: "",
    faqCat: "Todos",
    faqPage: 1,
    faqPageSize: 10,
    fontScale: 100,
    // Vídeos
    vidSearch: "",
    vidCat: "Todas",
    vidOnlyLocal: false,
    vidPage: 1,
    vidPageSize: 9,
    // Imagens
    imgSearch: "",
    imgCat: "Todas",
    imgPage: 1,
    imgPageSize: 12,
    // Links
    linkSearch: "",
    linkPage: 1,
    linkPageSize: 12,
  };

  container.innerHTML = `
    <div id="faq-log-mount"></div>
    <div id="faq-feedback" class="hidden"></div>
    <div id="faq-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div id="faq-subtabs" style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-faqtab="sharepoint">📚 FAQs &amp; Tutoriais (${getFaqs().length})</button>
        <button class="btn" data-faqtab="videos">🎥 Vídeos FAQ (${getVideos().length})</button>
        <button class="btn" data-faqtab="imagens">🖼️ Imagens FAQ (${getFolders().length} pastas)</button>
        <button class="btn" data-faqtab="links">🔗 Links Úteis (${getLinks().length})</button>
      </div>
    </section>

    <section class="card" id="faq-body"></section>
  `;

  const logMount = container.querySelector("#faq-log-mount");
  const feedbackEl = container.querySelector("#faq-feedback");
  const kpiMount = container.querySelector("#faq-kpi-mount");
  const bodyEl = container.querySelector("#faq-body");
  const tabBtns = container.querySelectorAll("button[data-faqtab]");

  const logAccordion = createLiveLogAccordion(logMount, {
    title: "🔄 Sincronização do Catálogo SharePoint",
    autoHideOnFinishMs: 3500,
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

  function updateTabLabels() {
    const map = {
      sharepoint: `📚 FAQs & Tutoriais (${getFaqs().length})`,
      videos: `🎥 Vídeos FAQ (${getVideos().length})`,
      imagens: `🖼️ Imagens FAQ (${getFolders().length} pastas)`,
      links: `🔗 Links Úteis (${getLinks().length})`,
    };
    tabBtns.forEach((btn) => {
      const k = btn.dataset.faqtab;
      btn.textContent = map[k];
      btn.classList.toggle("btn-primary", k === state.activeTab);
    });
  }

  function renderKpis() {
    const c = getCounts();
    const cfg = getCfg();
    const mdCount = c.faqs_markdown ?? 0;
    const faqSub = fromCache
      ? `Cache (${formatRelativeTime(savedAt)})`
      : mdCount > 0
      ? `${mdCount} em Markdown (.md)`
      : cfg.markdown_source_kind === "db_fallback"
      ? "Fallback HTML (sem .md)"
      : "Online • FastAPI";
    kpiMount.innerHTML = buildKpiGridHtml([
      {
        label: "FAQs / Tutoriais",
        value: c.faqs ?? getFaqs().length,
        sub: faqSub,
      },
      {
        label: "Vídeos FAQ",
        value: c.videos ?? getVideos().length,
        sub: `${c.videos_local ?? 0} em cache local`,
        accent: "var(--accent-ok)",
      },
      {
        label: "Imagens FAQ",
        value: c.imagens ?? 0,
        sub: `${c.pastas ?? getFolders().length} pastas • ${c.imagens_local ?? 0} locais`,
        accent: "#60a5fa",
      },
      {
        label: "Links Úteis",
        value: c.links ?? getLinks().length,
        sub: "Atalhos rápidos STI",
        accent: "#fbbf24",
      },
    ]);
  }

  function sourceBadgeHtml(item) {
    if (item.source === "markdown_local") {
      return `<span class="badge" style="font-size:0.68rem;border-color:rgba(0,230,118,0.4);color:var(--accent-ok);">📘 .MD Local</span>`;
    }
    if (item.source === "markdown_cache" || !item.is_html) {
      return `<span class="badge" style="font-size:0.68rem;border-color:rgba(96,165,250,0.4);color:#60a5fa;">📘 .MD</span>`;
    }
    return `<span class="badge" style="font-size:0.68rem;">🌐 HTML</span>`;
  }

  function openFaqConfigModal() {
    if (!openModal) return;
    const cfg = getCfg();
    showModal(
      "⚙️ Configurar Fontes do FAQ",
      `
      <form id="faq-cfg-form" style="display:flex;flex-direction:column;gap:12px;">
        <div class="muted" style="font-size:0.8rem;">
          Prioridade de leitura: <strong>1) Pasta local .MD</strong> → <strong>2) Cache local</strong> (<code>uploads/faq/manuais_markdown/</code>) → <strong>3) Banco HTML</strong>.
        </div>
        <label class="field-label">📘 Manuais Markdown (.md) — Pasta local ou URL SharePoint
          <input class="input" name="markdown_faq_path" value="${escapeHtml(cfg.markdown_faq_path || "")}" placeholder="/caminho/para/manuais ou https://...sharepoint.com/..." />
        </label>
        <label class="field-label">🎥 Biblioteca de Vídeos FAQ (URL SharePoint)
          <input class="input" name="video_faq_url" value="${escapeHtml(cfg.video_faq_url || "")}" placeholder="https://...sharepoint.com/..." />
        </label>
        <label class="field-label">🖼️ Biblioteca de Imagens FAQ (URL SharePoint)
          <input class="input" name="image_faq_url" value="${escapeHtml(cfg.image_faq_url || "")}" placeholder="https://...sharepoint.com/..." />
        </label>
        <div id="faq-cfg-status" class="muted" style="font-size:0.8rem;"></div>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn" id="faq-cfg-cancel">Cancelar</button>
          <button type="submit" class="btn btn-primary" id="faq-cfg-save">💾 Salvar Configuração</button>
        </div>
      </form>
      `
    );
    document.getElementById("faq-cfg-cancel")?.addEventListener("click", () => closeModal?.());
    document.getElementById("faq-cfg-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const fd = new FormData(e.currentTarget);
      const statusEl = document.getElementById("faq-cfg-status");
      const btn = document.getElementById("faq-cfg-save");
      btn.disabled = true;
      statusEl.textContent = "Salvando...";
      try {
        const resp = await fetch("/api/v1/faqs/config", {
          method: "PUT",
          credentials: "same-origin",
          headers: { "Content-Type": "application/json", ...buildAuthHeaders() },
          body: JSON.stringify({
            markdown_faq_path: String(fd.get("markdown_faq_path") || "").trim(),
            video_faq_url: String(fd.get("video_faq_url") || "").trim(),
            image_faq_url: String(fd.get("image_faq_url") || "").trim(),
          }),
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
        closeModal?.();
        showFeedback(`Configuração salva! Fonte ativa: ${data.markdown_source_label}`);
        await fetchPayload();
        updateTabLabels();
        renderKpis();
        renderSidebar();
        renderBody();
      } catch (err) {
        statusEl.textContent = `Erro: ${err.message}`;
        btn.disabled = false;
      }
    });
  }

  function openUploadMarkdownModal() {
    if (!openModal) return;
    showModal(
      "📤 Enviar Manuais Markdown (.md)",
      `
      <form id="faq-md-upload-form" style="display:flex;flex-direction:column;gap:10px;">
        <div class="muted" style="font-size:0.8rem;">
          Salva em <code>uploads/faq/manuais_markdown/&lt;categoria&gt;/</code> e passa a ter prioridade imediata sobre o HTML do banco.
        </div>
        <label class="field-label">📂 Categoria / Subpasta
          <input class="input" name="categoria" value="Geral" required />
        </label>
        <label class="field-label">📘 Arquivo(s) Markdown (.md / .markdown)
          <input class="input" type="file" name="files" accept=".md,.markdown" multiple required />
        </label>
        <div id="faq-md-up-status" class="muted" style="font-size:0.8rem;"></div>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn" id="faq-md-up-cancel">Cancelar</button>
          <button type="submit" class="btn btn-primary" id="faq-md-up-submit">⚡ Salvar Manuais</button>
        </div>
      </form>
      `
    );
    document.getElementById("faq-md-up-cancel")?.addEventListener("click", () => closeModal?.());
    document.getElementById("faq-md-upload-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const form = e.currentTarget;
      const statusEl = document.getElementById("faq-md-up-status");
      const btn = document.getElementById("faq-md-up-submit");
      btn.disabled = true;
      statusEl.textContent = "Enviando arquivos .md...";
      try {
        const fd = new FormData(form);
        const resp = await fetch("/api/v1/faqs/media/markdown/upload", {
          method: "POST",
          credentials: "same-origin",
          headers: buildAuthHeaders(),
          body: fd,
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
        closeModal?.();
        showFeedback(`${data.count} arquivo(s) .md salvo(s) em "${data.categoria}"!`);
        await fetchPayload();
        updateTabLabels();
        renderKpis();
        renderSidebar();
        renderBody();
      } catch (err) {
        statusEl.textContent = `Erro: ${err.message}`;
        btn.disabled = false;
      }
    });
  }

  function startCatalogSync() {
    logAccordion.runStream("/api/v1/faqs/sync/stream", {
      startMessage: "Conectando ao stream de sincronização do SharePoint...",
      autoHideMs: 3500,
      onDone: async (code) => {
        if (String(code) === "0") {
          showFeedback("Catálogo do SharePoint sincronizado com sucesso!");
          try {
            await fetchPayload();
            updateTabLabels();
            renderKpis();
            renderSidebar();
            renderBody();
          } catch (err) {
            showFeedback(`Sincronizado, mas falha ao recarregar: ${err.message}`, true);
          }
        } else {
          showFeedback(`Sincronização encerrada com código ${code}. Verifique o log acima.`, true);
        }
      },
    });
  }

  function openFaqReader(item) {
    if (!openModal) return;
    const renderInside = () => {
      const fontRem = (1.0 * (state.fontScale / 100)).toFixed(3);
      const spUrl = item.sp_open_url || item.url || "";
      const bodyHtml = renderFaqContentHtml(item);
      showModal(
        `📖 ${item.titulo}`,
        `
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:12px;">
          <span class="badge" style="font-size:0.78rem;">📂 ${escapeHtml(item.tipo_faq || "Geral")}</span>
          <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center;">
            <button class="btn btn-sm" id="faq-z-out" title="Diminuir fonte">A-</button>
            <button class="btn btn-sm" id="faq-z-reset" title="Resetar fonte">${state.fontScale}%</button>
            <button class="btn btn-sm" id="faq-z-in" title="Aumentar fonte">A+</button>
            <button class="btn btn-sm" id="faq-fetch-media-btn" title="Baixar imagens e vídeos deste tutorial do SharePoint">📥 Baixar Mídias</button>
            <button class="btn btn-sm" id="faq-export-btn">📦 Exportar HTML</button>
            ${
              spUrl
                ? `<a class="btn btn-sm btn-primary" href="${escapeHtml(spUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🔗 SharePoint ↗</a>`
                : ""
            }
          </div>
        </div>
        <div id="faq-reader-content" class="faq-reader-body" style="font-size:${fontRem}rem;line-height:1.75;max-height:70vh;overflow-y:auto;padding-right:6px;border-top:1px solid var(--border-color);padding-top:14px;">
          ${bodyHtml}
        </div>
        <style>
          .faq-reader-body h1,.faq-reader-body h2,.faq-reader-body h3,.faq-reader-body h4{color:#fff;margin:1.2rem 0 0.6rem;}
          .faq-reader-body p{margin:0 0 0.9rem;}
          .faq-reader-body a{color:#ff6b6b;}
          .faq-reader-body img,.faq-reader-body .faq-img{max-width:100%;height:auto;border-radius:8px;border:1px solid var(--border-color);display:block;margin:14px auto;}
          .faq-reader-body .faq-video-card{background:rgba(255,255,255,0.03);border:1px solid var(--border-color);border-radius:10px;padding:12px;margin:16px auto;text-align:center;}
          .faq-reader-body .faq-video-title{font-weight:600;font-size:0.9rem;margin-bottom:8px;}
          .faq-reader-body .faq-video{width:100%;max-height:58vh;border-radius:8px;background:#000;display:block;}
          .faq-reader-body .faq-video-actions{display:flex;flex-wrap:wrap;gap:8px;justify-content:center;margin-top:10px;}
          .faq-reader-body .faq-caption{text-align:center;color:var(--text-muted);font-size:0.84rem;font-style:italic;margin-top:6px;}
          .faq-reader-body .faq-sp-card{background:rgba(255,255,255,0.04);border:1px solid var(--border-color);border-radius:8px;padding:14px;margin:14px 0;text-align:center;}
          .faq-reader-body code{background:#232634;color:#ff7b72;padding:2px 6px;border-radius:4px;font-size:0.9em;}
          .faq-reader-body pre{background:#11131a;padding:12px;border-radius:8px;overflow-x:auto;}
          .faq-reader-body ul,.faq-reader-body ol{padding-left:1.5rem;margin:0 0 1rem;}
          .faq-reader-body li{margin-bottom:0.45rem;}
          .faq-reader-body table{border-collapse:collapse;width:100%;margin:12px 0;}
          .faq-reader-body th,.faq-reader-body td{border:1px solid var(--border-color);padding:6px 10px;text-align:left;}
        </style>
        `
      );

      document.getElementById("faq-z-out")?.addEventListener("click", () => {
        state.fontScale = Math.max(80, state.fontScale - 10);
        renderInside();
      });
      document.getElementById("faq-z-reset")?.addEventListener("click", () => {
        state.fontScale = 100;
        renderInside();
      });
      document.getElementById("faq-z-in")?.addEventListener("click", () => {
        state.fontScale = Math.min(150, state.fontScale + 10);
        renderInside();
      });
      document.getElementById("faq-fetch-media-btn")?.addEventListener("click", async (ev) => {
        const btn = ev.currentTarget;
        btn.disabled = true;
        btn.textContent = "Baixando...";
        try {
          const resp = await fetch(`/api/v1/faqs/${encodeURIComponent(item.id)}/fetch-media`, {
            method: "POST",
            credentials: "same-origin",
            headers: buildAuthHeaders(),
          });
          const data = await resp.json().catch(() => ({}));
          if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
          if (data.ok === false) {
            showFeedback(data.error || "Não foi possível baixar as mídias.", true);
          } else {
            if (typeof data.conteudo === "string") {
              item.conteudo = data.conteudo;
            }
            const msg = `Mídias verificadas: ${data.images_downloaded} imagem(ns) e ${data.videos_downloaded} vídeo(s) baixado(s)${data.failed ? ` (${data.failed} falharam — verifique cookies SharePoint)` : ""}.`;
            showFeedback(msg, data.failed > 0 && data.images_downloaded === 0 && data.videos_downloaded === 0);
            renderInside();
            return;
          }
        } catch (err) {
          showFeedback(`Erro ao baixar mídias: ${err.message}`, true);
        } finally {
          btn.disabled = false;
          btn.textContent = "📥 Baixar Mídias";
        }
      });
      document.getElementById("faq-export-btn")?.addEventListener("click", async (ev) => {
        const btn = ev.currentTarget;
        btn.disabled = true;
        btn.textContent = "Gerando...";
        try {
          const resp = await fetch(`/api/v1/faqs/${encodeURIComponent(item.id)}/export/html`, {
            method: "POST",
            credentials: "same-origin",
            headers: buildAuthHeaders(),
          });
          if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
          const blob = await resp.blob();
          const disp = resp.headers.get("Content-Disposition") || "";
          const m = disp.match(/filename="?([^"]+)"?/i);
          const fname = m ? m[1] : `faq_${item.id}_offline.html`;
          const url = URL.createObjectURL(blob);
          const a = document.createElement("a");
          a.href = url;
          a.download = fname;
          document.body.appendChild(a);
          a.click();
          a.remove();
          setTimeout(() => URL.revokeObjectURL(url), 1000);
        } catch (err) {
          showFeedback(`Erro ao exportar HTML: ${err.message}`, true);
        } finally {
          btn.disabled = false;
          btn.textContent = "📦 Exportar HTML";
        }
      });
    };
    renderInside();
  }

  function openVideoModal(vid) {
    if (!openModal) return;
    const isLocal = Boolean(vid.has_local && vid.local_rel);
    const localUrl = isLocal
      ? `/api/v1/faqs/media/video?path=${encodeURIComponent(vid.local_rel)}`
      : "";
    const spUrl = vid.url || getCfg().video_faq_url || "";
    const isLarge = Number(vid.tamanho_bytes || 0) > 120 * 1024 * 1024;

    const playerHtml = isLocal
      ? `
        <video controls preload="metadata" style="width:100%;max-height:60vh;border-radius:8px;background:#000;display:block;" src="${escapeHtml(localUrl)}">
          Seu navegador não suporta reprodução de vídeo.
        </video>
        ${
          isLarge
            ? `<div class="muted" style="font-size:0.78rem;margin-top:6px;">💡 Arquivo grande (${escapeHtml(vid.tamanho)}). Se preferir, use o botão <strong>Abrir no VLC</strong> abaixo.</div>`
            : ""
        }
      `
      : `
        <div class="card" style="text-align:center;padding:24px;">
          <div style="font-size:1.05rem;font-weight:600;margin-bottom:8px;">☁️ Vídeo hospedado no SharePoint Online</div>
          <p class="muted" style="font-size:0.84rem;margin:0 0 14px;">Este vídeo ainda não está salvo localmente em <code>uploads/faq/videos/</code>.</p>
          ${
            spUrl
              ? `<a class="btn btn-primary" href="${escapeHtml(spUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Assistir no SharePoint Stream ↗</a>`
              : ""
          }
        </div>
      `;

    showModal(
      `🎥 ${vid.titulo}`,
      `
      <div style="display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px;font-size:0.8rem;">
        <span class="badge">📂 ${escapeHtml(vid.categoria || "Geral")}</span>
        <span class="badge">💾 ${escapeHtml(vid.tamanho || "N/A")}</span>
        <span class="badge">${isLocal ? "💾 Servidor Local" : "🌐 SharePoint Online"}</span>
      </div>
      ${playerHtml}
      <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--border-color);">
        <span class="muted" style="font-size:0.78rem;">📁 <code>${escapeHtml(vid.local_rel || vid.nome_arquivo || "")}</code></span>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          ${
            isLocal
              ? `<a class="btn btn-sm" href="${escapeHtml(localUrl)}" download="${escapeHtml(vid.nome_arquivo || "video.mp4")}" style="text-decoration:none;">⬇️ Baixar</a>
                 <a class="btn btn-sm" href="bancada://run?tool=vlc&target=${encodeURIComponent(vid.local_rel)}" style="text-decoration:none;">🎬 Abrir no VLC</a>`
              : ""
          }
          ${
            spUrl
              ? `<a class="btn btn-sm btn-primary" href="${escapeHtml(spUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 SharePoint ↗</a>`
              : ""
          }
        </div>
      </div>
      `
    );
  }

  function openUploadVideoModal() {
    if (!openModal) return;
    showModal(
      "📤 Enviar Novo Vídeo FAQ",
      `
      <form id="faq-vid-upload-form" style="display:flex;flex-direction:column;gap:10px;">
        <label class="field-label">📂 Categoria / Subpasta
          <input class="input" name="categoria" value="Geral" required />
        </label>
        <label class="field-label">🎬 Arquivo de Vídeo (.mp4, .webm, .mkv, .mov, .avi, .wmv)
          <input class="input" type="file" name="file" accept=".mp4,.webm,.mkv,.mov,.avi,.wmv" required />
        </label>
        <div id="faq-vid-up-status" class="muted" style="font-size:0.8rem;"></div>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn" id="faq-vid-up-cancel">Cancelar</button>
          <button type="submit" class="btn btn-primary" id="faq-vid-up-submit">⚡ Salvar no Servidor</button>
        </div>
      </form>
      `
    );
    document.getElementById("faq-vid-up-cancel")?.addEventListener("click", () => closeModal?.());
    document.getElementById("faq-vid-upload-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const form = e.currentTarget;
      const statusEl = document.getElementById("faq-vid-up-status");
      const btn = document.getElementById("faq-vid-up-submit");
      btn.disabled = true;
      statusEl.textContent = "Enviando vídeo...";
      try {
        const fd = new FormData(form);
        const resp = await fetch("/api/v1/faqs/media/video/upload", {
          method: "POST",
          credentials: "same-origin",
          headers: buildAuthHeaders(),
          body: fd,
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
        closeModal?.();
        showFeedback(`Vídeo "${data.filename}" enviado para "${data.categoria}"!`);
        await fetchPayload();
        updateTabLabels();
        renderKpis();
        renderSidebar();
        renderBody();
      } catch (err) {
        statusEl.textContent = `Erro: ${err.message}`;
        btn.disabled = false;
      }
    });
  }

  function openImageCarouselModal(folder) {
    if (!openModal) return;
    const imgs = Array.isArray(folder.imagens) ? folder.imagens : [];
    let idx = 0;

    const renderSlide = () => {
      if (!imgs.length) {
        showModal(
          `📂 ${folder.titulo}`,
          `<p class="muted">Nenhuma imagem encontrada nesta pasta.</p>
           ${folder.url ? `<a class="btn btn-primary" href="${escapeHtml(folder.url)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Abrir no SharePoint ↗</a>` : ""}`
        );
        return;
      }
      const im = imgs[idx];
      const isLocal = Boolean(im.has_local && im.local_rel);
      const localUrl = isLocal
        ? `/api/v1/faqs/media/image?path=${encodeURIComponent(im.local_rel)}`
        : "";
      const spUrl = im.url || folder.url || getCfg().image_faq_url || "";

      showModal(
        `🖼️ ${folder.titulo} (${idx + 1}/${imgs.length})`,
        `
        <div style="margin-bottom:10px;display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;">
          <div>
            <strong>${escapeHtml(im.titulo || im.nome_arquivo)}</strong>
            <span class="muted" style="font-size:0.78rem;margin-left:8px;">${escapeHtml(im.tamanho || "N/A")}</span>
          </div>
          <span class="badge">${isLocal ? "💾 Local" : "🌐 SharePoint"}</span>
        </div>
        <div style="display:grid;grid-template-columns:auto 1fr auto;gap:10px;align-items:center;min-height:280px;">
          <button class="btn" id="faq-img-prev" ${idx === 0 ? "disabled" : ""}>⬅️</button>
          <div style="text-align:center;">
            ${
              isLocal
                ? `<img src="${escapeHtml(localUrl)}" alt="${escapeHtml(im.titulo || "")}" style="max-height:58vh;max-width:100%;object-fit:contain;border-radius:8px;border:1px solid var(--border-color);margin:0 auto;display:block;" />`
                : `<div class="card" style="padding:26px;text-align:center;">
                     <div style="font-weight:600;margin-bottom:8px;">☁️ Imagem hospedada no SharePoint Online</div>
                     <p class="muted" style="font-size:0.82rem;margin:0 0 12px;">Este arquivo ainda não foi baixado para cache local.</p>
                     ${spUrl ? `<a class="btn btn-primary" href="${escapeHtml(spUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Abrir no SharePoint ↗</a>` : ""}
                   </div>`
            }
          </div>
          <button class="btn" id="faq-img-next" ${idx >= imgs.length - 1 ? "disabled" : ""}>➡️</button>
        </div>
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-top:12px;padding-top:10px;border-top:1px solid var(--border-color);">
          <span class="muted" style="font-size:0.76rem;"><code>${escapeHtml(im.local_rel || im.nome_arquivo || "")}</code></span>
          <div style="display:flex;gap:8px;">
            ${isLocal ? `<a class="btn btn-sm" href="${escapeHtml(localUrl)}" download="${escapeHtml(im.nome_arquivo || "imagem.png")}" style="text-decoration:none;">⬇️ Baixar</a>` : ""}
            ${spUrl ? `<a class="btn btn-sm btn-primary" href="${escapeHtml(spUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 SharePoint ↗</a>` : ""}
          </div>
        </div>
        `
      );

      document.getElementById("faq-img-prev")?.addEventListener("click", () => {
        if (idx > 0) {
          idx -= 1;
          renderSlide();
        }
      });
      document.getElementById("faq-img-next")?.addEventListener("click", () => {
        if (idx < imgs.length - 1) {
          idx += 1;
          renderSlide();
        }
      });
    };

    renderSlide();
  }

  function openUploadImagesModal() {
    if (!openModal) return;
    showModal(
      "📤 Enviar Imagens de FAQ",
      `
      <form id="faq-img-upload-form" style="display:flex;flex-direction:column;gap:10px;">
        <label class="field-label">📂 Pasta / Tutorial
          <input class="input" name="categoria" value="Geral" required />
        </label>
        <label class="field-label">🖼️ Imagens (.png, .jpg, .jpeg, .webp, .gif, .bmp)
          <input class="input" type="file" name="files" accept=".png,.jpg,.jpeg,.webp,.gif,.bmp" multiple required />
        </label>
        <div id="faq-img-up-status" class="muted" style="font-size:0.8rem;"></div>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn" id="faq-img-up-cancel">Cancelar</button>
          <button type="submit" class="btn btn-primary" id="faq-img-up-submit">⚡ Salvar Imagens</button>
        </div>
      </form>
      `
    );
    document.getElementById("faq-img-up-cancel")?.addEventListener("click", () => closeModal?.());
    document.getElementById("faq-img-upload-form")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const form = e.currentTarget;
      const statusEl = document.getElementById("faq-img-up-status");
      const btn = document.getElementById("faq-img-up-submit");
      btn.disabled = true;
      statusEl.textContent = "Enviando imagens...";
      try {
        const fd = new FormData(form);
        const resp = await fetch("/api/v1/faqs/media/image/upload", {
          method: "POST",
          credentials: "same-origin",
          headers: buildAuthHeaders(),
          body: fd,
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.detail || `HTTP ${resp.status}`);
        closeModal?.();
        showFeedback(`${data.count} imagem(ns) enviada(s) para "${data.categoria}"!`);
        await fetchPayload();
        updateTabLabels();
        renderKpis();
        renderSidebar();
        renderBody();
      } catch (err) {
        statusEl.textContent = `Erro: ${err.message}`;
        btn.disabled = false;
      }
    });
  }

  function renderSidebar() {
    if (!setSidebarHtml) return;
    sidebar?.setSubtitle("FAQ, Tutoriais & Links");
    const cfg = getCfg();

    if (state.activeTab === "sharepoint") {
      const cats = ["Todos", ...new Set(getFaqs().map((f) => f.tipo_faq || "Geral"))].sort((a, b) =>
        a === "Todos" ? -1 : b === "Todos" ? 1 : a.localeCompare(b, "pt-BR")
      );
      setSidebarHtml(`
        <div class="sb-section">
          <div class="sb-title">🔍 Filtros do FAQ</div>
          <label class="field-label">Buscar palavra-chave
            <input id="sb-faq-q" class="input" type="search" value="${escapeHtml(state.faqSearch)}" placeholder="Título, categoria ou texto..." />
          </label>
          <label class="field-label">📂 Categoria
            <select id="sb-faq-cat" class="input">
              ${cats.map((c) => `<option value="${escapeHtml(c)}" ${c === state.faqCat ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
            </select>
          </label>
        </div>
        <div class="sb-section">
          <div class="sb-title">📘 Fonte Markdown (.md)</div>
          <div class="muted" style="font-size:0.74rem;margin-bottom:8px;line-height:1.4;">${escapeHtml(cfg.markdown_source_label || "")}</div>
          <button id="sb-faq-cfg" class="btn" style="width:100%;">⚙️ Configurar Fonte .MD</button>
          <button id="sb-faq-md-upload" class="btn" style="width:100%;margin-top:6px;">📤 Enviar .md Local</button>
        </div>
        <div class="sb-section">
          <div class="sb-title">🌐 SharePoint Online</div>
          <button id="sb-faq-sync" class="btn btn-primary" style="width:100%;">🔄 Sincronizar Catálogo</button>
          ${
            /^https?:\/\//i.test(cfg.markdown_faq_url || "")
              ? `<a class="btn" href="${escapeHtml(cfg.markdown_faq_url)}" target="_blank" rel="noopener noreferrer" style="width:100%;text-align:center;text-decoration:none;margin-top:6px;">🌐 Pasta Markdown ↗</a>`
              : ""
          }
        </div>
      `);
      document.getElementById("sb-faq-q")?.addEventListener("input", (e) => {
        state.faqSearch = e.target.value;
        state.faqPage = 1;
        renderBody();
      });
      document.getElementById("sb-faq-cat")?.addEventListener("change", (e) => {
        state.faqCat = e.target.value;
        state.faqPage = 1;
        renderBody();
      });
      document.getElementById("sb-faq-cfg")?.addEventListener("click", openFaqConfigModal);
      document.getElementById("sb-faq-md-upload")?.addEventListener("click", openUploadMarkdownModal);
      document.getElementById("sb-faq-sync")?.addEventListener("click", startCatalogSync);
      return;
    }

    if (state.activeTab === "videos") {
      const cats = ["Todas", ...new Set(getVideos().map((v) => v.categoria || "Geral"))].sort((a, b) =>
        a === "Todas" ? -1 : b === "Todas" ? 1 : a.localeCompare(b, "pt-BR")
      );
      setSidebarHtml(`
        <div class="sb-section">
          <div class="sb-title">🔍 Filtros de Vídeos</div>
          <label class="field-label">Pesquisar vídeo
            <input id="sb-vid-q" class="input" type="search" value="${escapeHtml(state.vidSearch)}" placeholder="Nome ou arquivo..." />
          </label>
          <label class="field-label">📂 Categoria / Pasta
            <select id="sb-vid-cat" class="input">
              ${cats.map((c) => `<option value="${escapeHtml(c)}" ${c === state.vidCat ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
            </select>
          </label>
          <label style="display:flex;align-items:center;gap:8px;font-size:0.82rem;cursor:pointer;margin-top:6px;">
            <input id="sb-vid-local" type="checkbox" ${state.vidOnlyLocal ? "checked" : ""} />
            Somente em cache local
          </label>
        </div>
        <div class="sb-section">
          <div class="sb-title">⚙️ Ações</div>
          <button id="sb-vid-upload" class="btn btn-primary" style="width:100%;">📤 Enviar Vídeo (.mp4)</button>
          ${
            cfg.video_faq_url
              ? `<a class="btn" href="${escapeHtml(cfg.video_faq_url)}" target="_blank" rel="noopener noreferrer" style="width:100%;text-align:center;text-decoration:none;margin-top:6px;">🌐 SharePoint ↗</a>`
              : ""
          }
        </div>
      `);
      document.getElementById("sb-vid-q")?.addEventListener("input", (e) => {
        state.vidSearch = e.target.value;
        state.vidPage = 1;
        renderBody();
      });
      document.getElementById("sb-vid-cat")?.addEventListener("change", (e) => {
        state.vidCat = e.target.value;
        state.vidPage = 1;
        renderBody();
      });
      document.getElementById("sb-vid-local")?.addEventListener("change", (e) => {
        state.vidOnlyLocal = e.target.checked;
        state.vidPage = 1;
        renderBody();
      });
      document.getElementById("sb-vid-upload")?.addEventListener("click", openUploadVideoModal);
      return;
    }

    if (state.activeTab === "imagens") {
      const cats = ["Todas", ...new Set(getFolders().map((f) => f.categoria || "Geral"))].sort((a, b) =>
        a === "Todas" ? -1 : b === "Todas" ? 1 : a.localeCompare(b, "pt-BR")
      );
      setSidebarHtml(`
        <div class="sb-section">
          <div class="sb-title">🔍 Filtros de Imagens</div>
          <label class="field-label">Pesquisar pasta/imagem
            <input id="sb-img-q" class="input" type="search" value="${escapeHtml(state.imgSearch)}" placeholder="Tutorial ou arquivo..." />
          </label>
          <label class="field-label">📂 Grupo / Categoria
            <select id="sb-img-cat" class="input">
              ${cats.map((c) => `<option value="${escapeHtml(c)}" ${c === state.imgCat ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
            </select>
          </label>
        </div>
        <div class="sb-section">
          <div class="sb-title">⚙️ Ações</div>
          <button id="sb-img-upload" class="btn btn-primary" style="width:100%;">📤 Enviar Imagens</button>
          ${
            cfg.image_faq_url
              ? `<a class="btn" href="${escapeHtml(cfg.image_faq_url)}" target="_blank" rel="noopener noreferrer" style="width:100%;text-align:center;text-decoration:none;margin-top:6px;">🌐 SharePoint ↗</a>`
              : ""
          }
        </div>
      `);
      document.getElementById("sb-img-q")?.addEventListener("input", (e) => {
        state.imgSearch = e.target.value;
        state.imgPage = 1;
        renderBody();
      });
      document.getElementById("sb-img-cat")?.addEventListener("change", (e) => {
        state.imgCat = e.target.value;
        state.imgPage = 1;
        renderBody();
      });
      document.getElementById("sb-img-upload")?.addEventListener("click", openUploadImagesModal);
      return;
    }

    // links
    setSidebarHtml(`
      <div class="sb-section">
        <div class="sb-title">🔍 Filtros de Links</div>
        <label class="field-label">Pesquisar nome ou URL
          <input id="sb-lk-q" class="input" type="search" value="${escapeHtml(state.linkSearch)}" placeholder="OTRS, CitSmart, Zabbix..." />
        </label>
      </div>
    `);
    document.getElementById("sb-lk-q")?.addEventListener("input", (e) => {
      state.linkSearch = e.target.value;
      state.linkPage = 1;
      renderBody();
    });
  }

  function renderBody() {
    if (state.activeTab === "sharepoint") {
      const q = state.faqSearch.trim().toLowerCase();
      const filtered = getFaqs().filter((f) => {
        if (state.faqCat !== "Todos" && f.tipo_faq !== state.faqCat) return false;
        if (!q) return true;
        return [f.titulo, f.tipo_faq, f.conteudo].join(" ").toLowerCase().includes(q);
      });
      const totalPages = Math.max(1, Math.ceil(filtered.length / state.faqPageSize));
      state.faqPage = Math.min(state.faqPage, totalPages);
      const start = (state.faqPage - 1) * state.faqPageSize;
      const slice = filtered.slice(start, start + state.faqPageSize);

      bodyEl.innerHTML = `
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:12px;">
          <strong>Exibindo ${filtered.length} de ${getFaqs().length} FAQs / Tutoriais</strong>
          <span class="muted" style="font-size:0.78rem;">Origem: ${escapeHtml(getCfg().markdown_source_label || "")}</span>
        </div>
        ${
          !slice.length
            ? `<div class="muted">Nenhum FAQ corresponde aos filtros selecionados.</div>`
            : `<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:12px;">
                ${slice
                  .map(
                    (f) => `
                  <article class="card" style="margin:0;padding:14px;display:flex;flex-direction:column;justify-content:space-between;gap:10px;background:rgba(255,255,255,0.025);">
                    <div>
                      <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:4px;">
                        <span class="muted" style="font-size:0.76rem;">📌 ${escapeHtml(f.tipo_faq || "Geral")}</span>
                        ${sourceBadgeHtml(f)}
                      </div>
                      <h3 style="margin:0;font-size:1rem;line-height:1.35;">${escapeHtml(f.titulo)}</h3>
                    </div>
                    <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
                      <button class="btn btn-primary btn-sm" data-read-id="${f.id}">📖 Ler Tutorial</button>
                      ${
                        f.sp_open_url || f.url
                          ? `<a class="btn btn-sm" href="${escapeHtml(f.sp_open_url || f.url)}" target="_blank" rel="noopener noreferrer" style="text-align:center;text-decoration:none;">🔗 SharePoint ↗</a>`
                          : `<button class="btn btn-sm" disabled>🔗 SharePoint</button>`
                      }
                    </div>
                  </article>`
                  )
                  .join("")}
              </div>`
        }
        <div id="faq-pg-mount" style="margin-top:14px;"></div>
      `;
      bodyEl.querySelectorAll("button[data-read-id]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const id = Number(btn.dataset.readId);
          const item = getFaqs().find((x) => Number(x.id) === id);
          if (item) openFaqReader(item);
        });
      });
      renderPagination(bodyEl.querySelector("#faq-pg-mount"), {
        totalItems: filtered.length,
        page: state.faqPage,
        pageSize: state.faqPageSize,
        pageSizes: [6, 10, 20, 50],
        onPageChange: (p) => {
          state.faqPage = p;
          renderBody();
        },
        onPageSizeChange: (sz) => {
          state.faqPageSize = sz;
          state.faqPage = 1;
          renderBody();
        },
      });
      return;
    }

    if (state.activeTab === "videos") {
      const q = state.vidSearch.trim().toLowerCase();
      const filtered = getVideos().filter((v) => {
        if (state.vidOnlyLocal && !v.has_local) return false;
        if (state.vidCat !== "Todas" && v.categoria !== state.vidCat) return false;
        if (!q) return true;
        return [v.titulo, v.categoria, v.nome_arquivo].join(" ").toLowerCase().includes(q);
      });
      const totalPages = Math.max(1, Math.ceil(filtered.length / state.vidPageSize));
      state.vidPage = Math.min(state.vidPage, totalPages);
      const start = (state.vidPage - 1) * state.vidPageSize;
      const slice = filtered.slice(start, start + state.vidPageSize);

      bodyEl.innerHTML = `
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:12px;">
          <div>
            <strong>🎥 Exibindo ${filtered.length} de ${getVideos().length} vídeo(s)</strong>
            <span class="muted" style="font-size:0.8rem;margin-left:8px;">Reproduza localmente ou abra no SharePoint Stream.</span>
          </div>
          ${
            getCfg().video_faq_url
              ? `<a class="btn btn-sm" href="${escapeHtml(getCfg().video_faq_url)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Pasta SharePoint ↗</a>`
              : ""
          }
        </div>
        ${
          !slice.length
            ? `<div class="muted">Nenhum vídeo corresponde aos filtros selecionados.</div>`
            : `<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:12px;">
                ${slice
                  .map(
                    (v, i) => `
                  <article class="card" style="margin:0;padding:14px;display:flex;flex-direction:column;justify-content:space-between;gap:10px;background:rgba(255,255,255,0.025);">
                    <div>
                      <div style="display:flex;justify-content:space-between;gap:6px;align-items:center;margin-bottom:4px;">
                        <span class="muted" style="font-size:0.75rem;">📂 ${escapeHtml(v.categoria || "Geral")}</span>
                        <span class="badge" style="font-size:0.68rem;">${v.has_local ? "💾 Local" : "☁️ Nuvem"}</span>
                      </div>
                      <h4 style="margin:0 0 6px;font-size:0.95rem;line-height:1.3;">🎬 ${escapeHtml(v.titulo)}</h4>
                      <div class="muted" style="font-size:0.74rem;word-break:break-word;">${escapeHtml(v.nome_arquivo || "")} • ${escapeHtml(v.tamanho || "N/A")}</div>
                    </div>
                    <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
                      <button class="btn btn-primary btn-sm" data-vid-idx="${start + i}">🎥 Assistir</button>
                      ${
                        v.has_local && v.local_rel
                          ? `<a class="btn btn-sm" href="bancada://run?tool=vlc&target=${encodeURIComponent(v.local_rel)}" style="text-align:center;text-decoration:none;">▶️ VLC ↗</a>`
                          : `<a class="btn btn-sm" href="${escapeHtml(v.url || getCfg().video_faq_url || "#")}" target="_blank" rel="noopener noreferrer" style="text-align:center;text-decoration:none;">🌐 Stream ↗</a>`
                      }
                    </div>
                  </article>`
                  )
                  .join("")}
              </div>`
        }
        <div id="vid-pg-mount" style="margin-top:14px;"></div>
      `;
      bodyEl.querySelectorAll("button[data-vid-idx]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const item = filtered[Number(btn.dataset.vidIdx)];
          if (item) openVideoModal(item);
        });
      });
      renderPagination(bodyEl.querySelector("#vid-pg-mount"), {
        totalItems: filtered.length,
        page: state.vidPage,
        pageSize: state.vidPageSize,
        pageSizes: [6, 9, 18, 36],
        onPageChange: (p) => {
          state.vidPage = p;
          renderBody();
        },
        onPageSizeChange: (sz) => {
          state.vidPageSize = sz;
          state.vidPage = 1;
          renderBody();
        },
      });
      return;
    }

    if (state.activeTab === "imagens") {
      const q = state.imgSearch.trim().toLowerCase();
      const filtered = getFolders().filter((f) => {
        if (state.imgCat !== "Todas" && f.categoria !== state.imgCat) return false;
        if (!q) return true;
        return (
          String(f.titulo || "").toLowerCase().includes(q) ||
          String(f.categoria || "").toLowerCase().includes(q) ||
          (f.imagens || []).some((im) => String(im.titulo || im.nome_arquivo || "").toLowerCase().includes(q))
        );
      });
      const totalPages = Math.max(1, Math.ceil(filtered.length / state.imgPageSize));
      state.imgPage = Math.min(state.imgPage, totalPages);
      const start = (state.imgPage - 1) * state.imgPageSize;
      const slice = filtered.slice(start, start + state.imgPageSize);

      bodyEl.innerHTML = `
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:12px;">
          <div>
            <strong>🖼️ Exibindo ${filtered.length} de ${getFolders().length} pasta(s)</strong>
          </div>
          ${
            getCfg().image_faq_url
              ? `<a class="btn btn-sm" href="${escapeHtml(getCfg().image_faq_url)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Pasta SharePoint ↗</a>`
              : ""
          }
        </div>
        ${
          !slice.length
            ? `<div class="muted">Nenhuma pasta corresponde aos filtros selecionados.</div>`
            : `<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:12px;">
                ${slice
                  .map(
                    (f, i) => `
                  <article class="card" style="margin:0;padding:14px;display:flex;flex-direction:column;justify-content:space-between;gap:10px;background:rgba(255,255,255,0.025);">
                    <div>
                      <div style="display:flex;justify-content:space-between;gap:6px;align-items:center;margin-bottom:4px;">
                        <span class="muted" style="font-size:0.75rem;">📂 ${escapeHtml(f.categoria || "Galeria")}</span>
                        <span class="badge" style="font-size:0.68rem;">${f.local_count > 0 ? `💾 ${f.local_count} local` : "☁️ Nuvem"}</span>
                      </div>
                      <h4 style="margin:0 0 6px;font-size:0.95rem;line-height:1.3;">📁 ${escapeHtml(f.titulo)}</h4>
                      <div class="muted" style="font-size:0.76rem;">🖼️ <strong>${f.total}</strong> item(ns) neste tutorial</div>
                    </div>
                    <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
                      <button class="btn btn-primary btn-sm" data-folder-idx="${start + i}">🖼️ Ver Galeria</button>
                      ${
                        f.url
                          ? `<a class="btn btn-sm" href="${escapeHtml(f.url)}" target="_blank" rel="noopener noreferrer" style="text-align:center;text-decoration:none;">🌐 SharePoint ↗</a>`
                          : `<button class="btn btn-sm" disabled>🌐 SharePoint</button>`
                      }
                    </div>
                  </article>`
                  )
                  .join("")}
              </div>`
        }
        <div id="img-pg-mount" style="margin-top:14px;"></div>
      `;
      bodyEl.querySelectorAll("button[data-folder-idx]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const folder = filtered[Number(btn.dataset.folderIdx)];
          if (folder) openImageCarouselModal(folder);
        });
      });
      renderPagination(bodyEl.querySelector("#img-pg-mount"), {
        totalItems: filtered.length,
        page: state.imgPage,
        pageSize: state.imgPageSize,
        pageSizes: [6, 12, 24, 48],
        onPageChange: (p) => {
          state.imgPage = p;
          renderBody();
        },
        onPageSizeChange: (sz) => {
          state.imgPageSize = sz;
          state.imgPage = 1;
          renderBody();
        },
      });
      return;
    }

    // links
    const q = state.linkSearch.trim().toLowerCase();
    const filtered = getLinks().filter((l) => {
      if (!q) return true;
      return [l.titulo, l.url].join(" ").toLowerCase().includes(q);
    });
    const totalPages = Math.max(1, Math.ceil(filtered.length / state.linkPageSize));
    state.linkPage = Math.min(state.linkPage, totalPages);
    const start = (state.linkPage - 1) * state.linkPageSize;
    const slice = filtered.slice(start, start + state.linkPageSize);

    bodyEl.innerHTML = `
      <div style="margin-bottom:12px;">
        <strong>🌐 Exibindo ${filtered.length} de ${getLinks().length} link(s) úteis</strong>
      </div>
      ${
        !slice.length
          ? `<div class="muted">Nenhum link cadastrado ou encontrado para a busca.</div>`
          : `<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:12px;">
              ${slice
                .map(
                  (l) => `
                <article class="card" style="margin:0;padding:14px;display:flex;flex-direction:column;justify-content:space-between;gap:10px;background:rgba(255,255,255,0.025);">
                  <div>
                    <h4 style="margin:0 0 6px;font-size:0.98rem;">🚀 ${escapeHtml(l.titulo || "Sem Título")}</h4>
                    <div class="muted" style="font-size:0.74rem;word-break:break-all;">${escapeHtml(l.url || "")}</div>
                  </div>
                  <a class="btn btn-primary" href="${escapeHtml(l.url || "#")}" target="_blank" rel="noopener noreferrer" style="text-align:center;text-decoration:none;width:100%;">🔗 Acessar Sistema ↗</a>
                </article>`
                )
                .join("")}
            </div>`
      }
      <div id="lk-pg-mount" style="margin-top:14px;"></div>
    `;
    renderPagination(bodyEl.querySelector("#lk-pg-mount"), {
      totalItems: filtered.length,
      page: state.linkPage,
      pageSize: state.linkPageSize,
      pageSizes: [6, 12, 24, 48],
      onPageChange: (p) => {
        state.linkPage = p;
        renderBody();
      },
      onPageSizeChange: (sz) => {
        state.linkPageSize = sz;
        state.linkPage = 1;
        renderBody();
      },
    });
  }

  tabBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.faqtab;
      updateTabLabels();
      renderSidebar();
      renderBody();
    });
  });

  renderKpis();
  updateTabLabels();
  renderSidebar();
  renderBody();
}
