/**
 * View dedicada: Mapa & Localização (Plantas Baixas Interativas) — Sistema Bancada STI PWA.
 * Usa **Leaflet v1.9.4 vendored em `/vendor/leaflet/`** (Zero CDN, 100% offline).
 * Paridade com src/tabs/mapas.py:
 * - Seleção de Prédio (7 prédios) e Pavimento
 * - 🎯 Busca e seleção rápida de salas (pan/zoom + popup automático)
 * - 🚶 Rota Interna via algoritmo de Dijkstra (POST /api/v1/mapas/route) com aviso multi-pavimento
 * - Popups interativos com ações "Definir como Origem" e "Definir como Destino"
 * - Botão de Tela Cheia e Resetar Zoom
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { escapeHtml } from "../format.js";

let _leafletPromise = null;

function ensureLeaflet() {
  if (window.L) return Promise.resolve(true);
  if (_leafletPromise) return _leafletPromise;

  _leafletPromise = new Promise((resolve) => {
    if (!document.querySelector('link[href="/vendor/leaflet/leaflet.css"]')) {
      const link = document.createElement("link");
      link.rel = "stylesheet";
      link.href = "/vendor/leaflet/leaflet.css";
      document.head.appendChild(link);
    }

    if (!document.getElementById("bancada-leaflet-dark-theme")) {
      const style = document.createElement("style");
      style.id = "bancada-leaflet-dark-theme";
      style.textContent = `
        .leaflet-container { background: #0d1117; font-family: inherit; z-index: 1; }
        #mp-canvas { position: relative; z-index: 1; isolation: isolate; }
        .leaflet-popup-content-wrapper, .leaflet-popup-tip {
          background: #161b22; color: #f3f4f6; border: 1px solid rgba(255,75,75,0.45);
        }
        .leaflet-popup-content { margin: 12px 14px; font-size: 0.84rem; }
        .leaflet-control-zoom a {
          background: #1a1f29 !important; color: #f3f4f6 !important; border-color: rgba(255,255,255,0.12) !important;
        }
        .leaflet-control-zoom a:hover { background: #262e3d !important; }
      `;
      document.head.appendChild(style);
    }

    const s = document.createElement("script");
    s.src = "/vendor/leaflet/leaflet.js";
    s.async = true;
    s.onload = () => resolve(Boolean(window.L));
    s.onerror = () => resolve(false);
    document.head.appendChild(s);
  });

  return _leafletPromise;
}

export async function renderMapas(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Mapas &amp; Plantas Baixas...</div>`;

  const hasLeaflet = await ensureLeaflet();
  if (!hasLeaflet) {
    container.innerHTML = `<section class="card"><p class="auth-error">Biblioteca Leaflet não encontrada em <code>/vendor/leaflet/</code>. Execute <code>python3 scripts/download_libs.py</code>.</p></section>`;
    return;
  }

  let cfg = { predios: [] };
  let allPins = [];
  try {
    const res = await apiFetch("/api/v1/mapas/config", { offlineCache: true });
    cfg = res.data?.config || { predios: [] };
    allPins = Array.isArray(res.data?.pins) ? res.data.pins : [];
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar mapas: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  const predios = Array.isArray(cfg.predios) ? cfg.predios : [];
  if (!predios.length) {
    container.innerHTML = `<section class="card"><p class="muted">Nenhum prédio configurado no mapa.</p></section>`;
    return;
  }

  const state = {
    predioId: String(predios[0].id),
    pavId: predios[0].pavimentos?.[0]?.id ?? 0,
    search: "",
    selectedPinId: "",
    origemId: "",
    destinoId: "",
    routeData: null,
    routeMessage: "",
  };

  let mapInstance = null;
  let imageLayer = null;
  let markersLayer = null;
  let meshLayer = null;
  let routeLayer = null;
  let markerById = new Map();
  let showMesh = false;
  let devMode = false;
  let saveCtrlBtn = null;
  let meshCtrlBtn = null;
  let devCtrlBtn = null;

  function drawMeshLayer() {
    if (!mapInstance) return;
    if (meshLayer) {
      mapInstance.removeLayer(meshLayer);
      meshLayer = null;
    }
    if (!showMesh && !devMode) return;

    const predio = getPredio();
    const pav = getPavimento();
    if (!predio || !pav) return;
    const h = Number(pav.height) || 1080;
    const caminhos = predio.caminhos || {};
    const nos = Array.isArray(caminhos["nós"]) ? caminhos["nós"] : [];
    const arestas = Array.isArray(caminhos.arestas) ? caminhos.arestas : [];
    const nodesMap = new Map(nos.map((n) => [String(n.id), n]));

    meshLayer = window.L.layerGroup().addTo(mapInstance);

    for (const edge of arestas) {
      const n1 = nodesMap.get(String(edge.de));
      const n2 = nodesMap.get(String(edge.para));
      if (!n1 || !n2) continue;
      if (Number(n1.pavimento_id) !== Number(state.pavId) || Number(n2.pavimento_id) !== Number(state.pavId)) continue;
      window.L.polyline(
        [[Number(n1.y), Number(n1.x)], [Number(n2.y), Number(n2.x)]],
        { color: "#facc15", weight: 2, opacity: 0.7, dashArray: "5, 5" }
      ).addTo(meshLayer);
    }

    for (const n of nos) {
      if (Number(n.pavimento_id) !== Number(state.pavId)) continue;
      window.L.circleMarker([Number(n.y), Number(n.x)], {
        radius: 4,
        color: "#facc15",
        weight: 1.5,
        fillColor: "#f59e0b",
        fillOpacity: 0.85,
      })
        .bindTooltip(`Nó ${escapeHtml(n.id)} (${n.x}, ${n.y})`)
        .addTo(meshLayer);
    }
  }

  async function saveConfigToDb() {
    if (!saveCtrlBtn) return;
    const origHtml = saveCtrlBtn.innerHTML;
    saveCtrlBtn.innerHTML = '<span style="font-size:14px;">⏳</span>';
    try {
      // Sincroniza allPins de volta em cfg.predios[i].pins
      for (const p of cfg.predios || []) {
        p.pins = allPins
          .filter((pin) => String(pin.predio_id) === String(p.id))
          .map((pin) => ({
            id: pin.id,
            sala: pin.sala,
            pavimento_id: Number(pin.pavimento_id),
            x: Math.round(Number(pin.x)),
            y: Math.round(Number(pin.y)),
            descricao: pin.descricao || "",
          }));
      }
      await apiFetch("/api/v1/mapas/config", {
        method: "PUT",
        requireOnline: true,
        offlineCache: false,
        body: { config: cfg },
      });
      showRouteBanner("💾 Alterações do mapa salvas no banco de dados com sucesso!", "ok");
    } catch (err) {
      showRouteBanner(`Erro ao salvar alterações do mapa: ${err.message}`, "err");
    } finally {
      saveCtrlBtn.innerHTML = origHtml;
    }
  }

  function openAddDevElementModal(x, y) {
    if (!ctx.openModal) return;
    const modalBody = ctx.openModal({
      title: `🛠️ Adicionar Elemento (${x}, ${y})`,
      html: `
        <form id="mp-dev-add-form" style="display:grid;gap:10px;">
          <div style="display:flex;gap:14px;font-size:0.84rem;">
            <label style="display:flex;align-items:center;gap:6px;cursor:pointer;">
              <input type="radio" name="elem_type" value="pin" checked /> 📍 Nova Sala (Pin)
            </label>
            <label style="display:flex;align-items:center;gap:6px;cursor:pointer;">
              <input type="radio" name="elem_type" value="no" /> 🟡 Nó de Caminho
            </label>
          </div>
          <div id="mp-dev-pin-fields" style="display:grid;gap:8px;">
            <div>
              <label class="field-label">Nome da Sala *</label>
              <input name="sala" class="input" placeholder="Ex: Sala 105 — STI" />
            </div>
            <div>
              <label class="field-label">Descrição (opcional)</label>
              <input name="descricao" class="input" placeholder="Ex: Próximo à recepção" />
            </div>
          </div>
          <div class="mono muted" style="font-size:0.76rem;">Coordenadas: X=${x}, Y=${y} • Pavimento ID=${state.pavId}</div>
          <div style="display:flex;justify-content:flex-end;gap:8px;">
            <button type="submit" class="btn btn-primary">Adicionar</button>
          </div>
        </form>
      `,
    });

    const form = modalBody.querySelector("#mp-dev-add-form");
    const pinFields = modalBody.querySelector("#mp-dev-pin-fields");
    form.querySelectorAll('input[name="elem_type"]').forEach((r) => {
      r.addEventListener("change", () => {
        pinFields.style.display = r.value === "pin" && r.checked ? "grid" : "none";
      });
    });

    form.addEventListener("submit", (e) => {
      e.preventDefault();
      const fd = new FormData(form);
      const elemType = fd.get("elem_type");
      const predio = getPredio();

      if (elemType === "pin") {
        const sala = String(fd.get("sala") || "").trim();
        if (!sala) return;
        const slug = sala
          .toLowerCase()
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "")
          .replace(/[^a-z0-9]+/g, "_")
          .replace(/^_|_$/g, "");
        const newPin = {
          id: `${slug || "pin"}_${Date.now().toString(36)}`,
          predio_id: state.predioId,
          pavimento_id: Number(state.pavId),
          sala,
          x: Math.round(x),
          y: Math.round(y),
          descricao: String(fd.get("descricao") || "").trim(),
        };
        allPins.push(newPin);
        ctx.closeModal?.();
        showRouteBanner(`📍 Pin "${sala}" adicionado! Clique em 💾 no canto superior direito para salvar.`, "info");
      } else {
        predio.caminhos = predio.caminhos || { "nós": [], arestas: [] };
        predio.caminhos["nós"] = predio.caminhos["nós"] || [];
        const newId = `n_${Date.now().toString(36)}`;
        predio.caminhos["nós"].push({
          id: newId,
          pavimento_id: Number(state.pavId),
          x: Math.round(x),
          y: Math.round(y),
        });
        ctx.closeModal?.();
        showRouteBanner(`🟡 Nó "${newId}" adicionado! Clique em 💾 no canto superior direito para salvar.`, "info");
      }
      renderSidebar();
      renderMap();
    });
  }

  function installTopRightControls(map) {
    const makeBtn = (emoji, title, initialOpacity = "0.6", display = "flex") => {
      const btn = window.L.DomUtil.create("div", "leaflet-bar leaflet-control leaflet-custom-control");
      btn.style.cssText = `background:#1e1f25;width:34px;height:34px;cursor:pointer;display:${display};align-items:center;justify-content:center;border-radius:6px;border:1px solid #464855;opacity:${initialOpacity};transition:all 0.2s;margin-bottom:6px;`;
      btn.title = title;
      btn.innerHTML = `<span style="font-size:16px;line-height:1;">${emoji}</span>`;
      btn.onmouseover = () => { btn.style.background = "#2a2b36"; };
      btn.onmouseout = () => { btn.style.background = "#1e1f25"; };
      window.L.DomEvent.disableClickPropagation(btn);
      return btn;
    };

    const MeshCtrl = window.L.Control.extend({
      options: { position: "topright" },
      onAdd() {
        const el = makeBtn("👁️", "Exibir / Ocultar Malha de Caminhos", "0.55");
        el.onclick = () => {
          showMesh = !showMesh;
          el.style.opacity = showMesh ? "1" : "0.55";
          el.style.borderColor = showMesh ? "#facc15" : "#464855";
          drawMeshLayer();
        };
        meshCtrlBtn = el;
        return el;
      },
    });

    const DevCtrl = window.L.Control.extend({
      options: { position: "topright" },
      onAdd() {
        const el = makeBtn("🛠️", "Modo Desenvolvedor (Editar Mapa)", "0.55");
        el.onclick = () => {
          devMode = !devMode;
          el.style.opacity = devMode ? "1" : "0.55";
          el.style.borderColor = devMode ? "#2ecc71" : "#464855";
          el.style.boxShadow = devMode ? "0 0 8px rgba(46,204,113,0.6)" : "none";
          map.getContainer().style.cursor = devMode ? "crosshair" : "";
          if (saveCtrlBtn) saveCtrlBtn.style.display = devMode ? "flex" : "none";
          if (devMode) {
            showRouteBanner("🛠️ Modo Edição ativo: clique no mapa para adicionar Sala/Nó ou clique em 💾 para salvar.", "info");
          } else {
            showRouteBanner("");
          }
          renderMap();
        };
        devCtrlBtn = el;
        return el;
      },
    });

    const SaveCtrl = window.L.Control.extend({
      options: { position: "topright" },
      onAdd() {
        const el = makeBtn("💾", "Salvar alterações no Banco de Dados", "1", "none");
        el.style.borderColor = "#38bdf8";
        el.onclick = () => saveConfigToDb();
        saveCtrlBtn = el;
        return el;
      },
    });

    map.addControl(new MeshCtrl());
    map.addControl(new DevCtrl());
    map.addControl(new SaveCtrl());
  }

  container.innerHTML = `
    <div id="mp-kpi-mount"></div>
    <section class="card" style="padding:12px;">
      <div class="section-header" style="margin-bottom:10px;">
        <div>
          <h2 id="mp-title" class="section-title" style="margin:0;">📍 Mapa Interno</h2>
          <div id="mp-subtitle" class="muted" style="font-size:0.78rem;">Clique em qualquer marcador para ver detalhes ou traçar rota.</div>
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          <button id="mp-reset-zoom" class="btn btn-sm" type="button">🔄 Resetar Zoom</button>
          <button id="mp-fullscreen" class="btn btn-sm" type="button">⛶ Tela Cheia</button>
        </div>
      </div>
      <div id="mp-route-banner" class="hidden" style="margin-bottom:10px;padding:8px 12px;border-radius:8px;font-size:0.82rem;"></div>
      <div id="mp-canvas" style="width:100%;height:640px;border-radius:8px;overflow:hidden;border:1px solid var(--card-border);position:relative;z-index:1;isolation:isolate;"></div>
    </section>
  `;

  const kpiMount = container.querySelector("#mp-kpi-mount");
  const titleEl = container.querySelector("#mp-title");
  const subtitleEl = container.querySelector("#mp-subtitle");
  const routeBannerEl = container.querySelector("#mp-route-banner");
  const canvasEl = container.querySelector("#mp-canvas");

  function getPredio() {
    return predios.find((p) => String(p.id) === String(state.predioId)) || predios[0];
  }

  function getPavimento() {
    const predio = getPredio();
    const pavs = predio.pavimentos || [];
    return pavs.find((pv) => Number(pv.id) === Number(state.pavId)) || pavs[0] || null;
  }

  function getPredioPins() {
    return allPins.filter((pin) => String(pin.predio_id) === String(state.predioId));
  }

  function getPavPins() {
    return getPredioPins().filter((pin) => Number(pin.pavimento_id) === Number(state.pavId));
  }

  function showRouteBanner(text, type = "info") {
    if (!text) {
      routeBannerEl.classList.add("hidden");
      return;
    }
    const styles = {
      ok: "background:rgba(0,230,118,0.12);border:1px solid rgba(0,230,118,0.45);color:var(--accent-ok);",
      warn: "background:rgba(255,183,77,0.12);border:1px solid rgba(255,183,77,0.45);color:var(--warning-color);",
      err: "background:rgba(255,82,82,0.12);border:1px solid rgba(255,82,82,0.45);color:var(--danger-color);",
      info: "background:rgba(56,189,248,0.12);border:1px solid rgba(56,189,248,0.45);color:var(--info-color);",
    };
    routeBannerEl.style.cssText = `margin-bottom:10px;padding:8px 12px;border-radius:8px;font-size:0.82rem;${styles[type] || styles.info}`;
    routeBannerEl.textContent = text;
    routeBannerEl.classList.remove("hidden");
  }

  async function calculateRoute() {
    if (!state.origemId || !state.destinoId) {
      state.routeData = null;
      showRouteBanner("");
      drawMeshLayer();
    drawRouteLayer();
      return;
    }
    if (state.origemId === state.destinoId) {
      state.routeData = null;
      showRouteBanner("Origem e Destino são idênticos.", "info");
      drawMeshLayer();
    drawRouteLayer();
      return;
    }
    try {
      const res = await apiFetch("/api/v1/mapas/route", {
        method: "POST",
        requireOnline: true,
        offlineCache: false,
        body: {
          predio_id: state.predioId,
          origem_id: state.origemId,
          destino_id: state.destinoId,
        },
      });
      const data = res.data || {};
      if (!data.success || !Array.isArray(data.path) || !data.path.length) {
        state.routeData = null;
        showRouteBanner("Não foi possível calcular uma rota válida para estes pontos.", "err");
      } else {
        state.routeData = data;
        const msg = data.cross_floor
          ? `⚠️ Rota calculada (${data.distance_m} m) — exige mudança de pavimento! Siga até a escada/elevador e alterne o pavimento.`
          : `🎉 Rota calculada com sucesso! Distância estimada: ${data.distance_m} m.`;
        showRouteBanner(msg, data.cross_floor ? "warn" : "ok");
      }
      drawMeshLayer();
    drawRouteLayer();
    } catch (err) {
      state.routeData = null;
      showRouteBanner(`Erro ao calcular rota: ${err.message}`, "err");
      drawMeshLayer();
    drawRouteLayer();
    }
  }

  function drawRouteLayer() {
    if (!mapInstance) return;
    if (routeLayer) {
      mapInstance.removeLayer(routeLayer);
      routeLayer = null;
    }
    if (!state.routeData || !Array.isArray(state.routeData.path)) return;

    const pav = getPavimento();
    if (!pav) return;
    const h = Number(pav.height) || 1080;

    // Agrupa trechos contínuos no pavimento atual
    const nodesOnFloor = state.routeData.path.filter((n) => Number(n.pavimento_id) === Number(state.pavId));
    if (!nodesOnFloor.length) return;

    const pts = [];
    const sp = state.routeData.start_pin;
    const ep = state.routeData.end_pin;
    if (sp && Number(sp.pavimento_id) === Number(state.pavId)) {
      pts.push([Number(sp.y), Number(sp.x)]);
    }
    for (const n of nodesOnFloor) {
      pts.push([Number(n.y), Number(n.x)]);
    }
    if (ep && Number(ep.pavimento_id) === Number(state.pavId)) {
      pts.push([Number(ep.y), Number(ep.x)]);
    }

    if (pts.length >= 2) {
      routeLayer = window.L.polyline(pts, {
        color: "#38bdf8",
        weight: 5,
        opacity: 0.92,
        dashArray: "10, 8",
      }).addTo(mapInstance);
    }
  }

  function renderMap() {
    const predio = getPredio();
    const pav = getPavimento();
    const predioPins = getPredioPins();
    const pavPins = getPavPins();
    const q = state.search.trim().toLowerCase();

    kpiMount.innerHTML = buildKpiGridHtml([
      { label: "Prédios", value: predios.length, sub: "Unidades com planta baixa" },
      { label: "Pavimentos", value: (predio.pavimentos || []).length, sub: predio.nome || "—" },
      { label: "Salas no Pavimento", value: pavPins.length, color: "var(--info-color)", sub: pav?.nome || "—" },
      { label: "Total Mapeado", value: allPins.length, color: "var(--accent-ok)", sub: "Salas em todos os prédios" },
    ]);

    titleEl.textContent = `📍 ${predio.nome || "Prédio"} — ${pav?.nome || "Pavimento"}`;
    subtitleEl.textContent = `${pavPins.length} sala(s) neste pavimento • Clique em um marcador para detalhes ou rota.`;

    if (!pav) return;
    const w = Number(pav.width) || 1920;
    const h = Number(pav.height) || 1080;
    const bounds = [[0, 0], [h, w]];

    if (!mapInstance) {
      mapInstance = window.L.map(canvasEl, {
        crs: window.L.CRS.Simple,
        minZoom: -3,
        maxZoom: 3,
        zoomSnap: 0.25,
      });
      installTopRightControls(mapInstance);
      mapInstance.on("click", (e) => {
        if (!devMode) return;
        const curPav = getPavimento();
        if (!curPav) return;
        const x = Math.round(e.latlng.lng);
        const y = Math.round(e.latlng.lat);
        openAddDevElementModal(x, y);
      });
    }

    if (imageLayer) mapInstance.removeLayer(imageLayer);
    if (markersLayer) mapInstance.removeLayer(markersLayer);
    markerById.clear();

    const imgUrl = `/api/v1/mapas/image?path=${encodeURIComponent(pav.imagem || "")}`;
    imageLayer = window.L.imageOverlay(imgUrl, bounds).addTo(mapInstance);
    mapInstance.fitBounds(bounds);

    markersLayer = window.L.layerGroup().addTo(mapInstance);

    for (const pin of pavPins) {
      const lat = Number(pin.y);
      const lng = Number(pin.x);
      const isOrigem = String(pin.id) === String(state.origemId);
      const isDestino = String(pin.id) === String(state.destinoId);
      const isMatch = q && `${pin.sala || ""} ${pin.descricao || ""} ${pin.id || ""}`.toLowerCase().includes(q);
      const isSelected = String(pin.id) === String(state.selectedPinId);

      const color = isOrigem ? "#00e676" : isDestino ? "#ff4b4b" : isMatch || isSelected ? "#f59e0b" : "#38bdf8";
      const radius = isOrigem || isDestino || isSelected || isMatch ? 9 : 6.5;

      const marker = window.L.circleMarker([lat, lng], {
        radius,
        color: "#0e1117",
        weight: 2,
        fillColor: color,
        fillOpacity: 0.95,
      }).addTo(markersLayer);

      const popupEl = document.createElement("div");
      popupEl.innerHTML = `
        <div style="font-weight:700;font-size:0.9rem;margin-bottom:4px;">${escapeHtml(pin.sala || pin.id)}</div>
        ${pin.descricao ? `<div class="muted" style="font-size:0.78rem;margin-bottom:8px;">${escapeHtml(pin.descricao)}</div>` : ""}
        <div class="mono muted" style="font-size:0.72rem;margin-bottom:8px;">X: ${escapeHtml(pin.x)} • Y: ${escapeHtml(pin.y)}</div>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <button type="button" class="btn btn-sm" data-set-orig="${escapeHtml(pin.id)}" style="border-color:#00e676;color:#00e676;">🟢 Origem</button>
          <button type="button" class="btn btn-sm" data-set-dest="${escapeHtml(pin.id)}" style="border-color:#ff4b4b;color:#ff4b4b;">🔴 Destino</button>
          ${devMode ? `<button type="button" class="btn btn-sm btn-danger" data-del-pin="${escapeHtml(pin.id)}">🗑️ Remover</button>` : ""}
        </div>
      `;
      popupEl.querySelector("[data-del-pin]")?.addEventListener("click", () => {
        allPins = allPins.filter((x) => !(String(x.id) === String(pin.id) && String(x.predio_id) === String(pin.predio_id)));
        mapInstance.closePopup();
        showRouteBanner(`🗑️ Pin "${pin.sala || pin.id}" removido. Clique em 💾 para salvar.`, "warn");
        renderSidebar();
        renderMap();
      });
      popupEl.querySelector("[data-set-orig]")?.addEventListener("click", () => {
        state.origemId = String(pin.id);
        renderSidebar();
        calculateRoute();
        renderMap();
      });
      popupEl.querySelector("[data-set-dest]")?.addEventListener("click", () => {
        state.destinoId = String(pin.id);
        renderSidebar();
        calculateRoute();
        renderMap();
      });

      marker.bindPopup(popupEl);
      marker.bindTooltip(escapeHtml(pin.sala || pin.id), { direction: "top", offset: [0, -8] });
      markerById.set(String(pin.id), marker);
    }

    drawMeshLayer();
    drawRouteLayer();

    if (state.selectedPinId && markerById.has(String(state.selectedPinId))) {
      const m = markerById.get(String(state.selectedPinId));
      mapInstance.setView(m.getLatLng(), Math.max(mapInstance.getZoom(), 0.25), { animate: true });
      m.openPopup();
    }

    setTimeout(() => mapInstance?.invalidateSize(), 120);
  }

  function renderSidebar() {
    if (!ctx.setSidebarHtml) return;
    const predio = getPredio();
    const pavs = predio.pavimentos || [];
    const predioPins = getPredioPins().sort((a, b) => String(a.sala || "").localeCompare(String(b.sala || ""), "pt-BR"));
    const pavPins = getPavPins().sort((a, b) => String(a.sala || "").localeCompare(String(b.sala || ""), "pt-BR"));
    const q = state.search.trim().toLowerCase();
    const matches = q ? predioPins.filter((p) => `${p.sala || ""} ${p.descricao || ""}`.toLowerCase().includes(q)) : [];

    const sb = ctx.setSidebarHtml(`
      <div style="font-weight:700;font-size:0.9rem;">📍 Mapas &amp; Localização</div>

      <div>
        <label class="field-label" for="sb-mp-predio">🏢 Selecione o Prédio</label>
        <select id="sb-mp-predio" class="input">
          ${predios.map((p) => `<option value="${escapeHtml(p.id)}" ${String(p.id) === String(state.predioId) ? "selected" : ""}>${escapeHtml(p.nome)}</option>`).join("")}
        </select>
      </div>

      <div>
        <label class="field-label" for="sb-mp-pav">🪜 Selecione o Pavimento</label>
        <select id="sb-mp-pav" class="input">
          ${pavs.map((pv) => `<option value="${escapeHtml(pv.id)}" ${Number(pv.id) === Number(state.pavId) ? "selected" : ""}>${escapeHtml(pv.nome)}</option>`).join("")}
        </select>
      </div>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🎯 Salas</div>
      <div>
        <label class="field-label" for="sb-mp-sala">Ir para a Sala (neste pavimento)</label>
        <select id="sb-mp-sala" class="input">
          <option value="">— Selecione uma sala —</option>
          ${pavPins.map((pin) => `<option value="${escapeHtml(pin.id)}" ${String(pin.id) === String(state.selectedPinId) ? "selected" : ""}>${escapeHtml(pin.sala || pin.id)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-mp-search">🔍 Buscar Sala ou Local</label>
        <input id="sb-mp-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Ex: TI, Recepção, Dr..." />
        ${q ? `<div class="muted" style="font-size:0.74rem;margin-top:4px;">${matches.length ? `✨ ${matches.length} correspondência(s) neste prédio` : "⚠️ Nenhum local encontrado"}</div>` : ""}
      </div>
      <button id="sb-mp-clear-sala" class="btn" type="button">🧹 Limpar busca</button>

      <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🚶 Rota Interna (Dijkstra)</div>
      <div>
        <label class="field-label" for="sb-mp-orig">🟢 Ponto de Origem</label>
        <select id="sb-mp-orig" class="input">
          <option value="">— Selecione a Origem —</option>
          ${predioPins.map((pin) => `<option value="${escapeHtml(pin.id)}" ${String(pin.id) === String(state.origemId) ? "selected" : ""}>${escapeHtml(pin.sala || pin.id)}</option>`).join("")}
        </select>
      </div>
      <div>
        <label class="field-label" for="sb-mp-dest">🔴 Ponto de Destino</label>
        <select id="sb-mp-dest" class="input">
          <option value="">— Selecione o Destino —</option>
          ${predioPins.map((pin) => `<option value="${escapeHtml(pin.id)}" ${String(pin.id) === String(state.destinoId) ? "selected" : ""}>${escapeHtml(pin.sala || pin.id)}</option>`).join("")}
        </select>
      </div>
      <button id="sb-mp-clear-route" class="btn" type="button">🧹 Limpar rota</button>
    `);

    sb.querySelector("#sb-mp-predio")?.addEventListener("change", (e) => {
      state.predioId = e.target.value;
      const newPredio = getPredio();
      state.pavId = newPredio.pavimentos?.[0]?.id ?? 0;
      state.selectedPinId = "";
      state.origemId = "";
      state.destinoId = "";
      state.routeData = null;
      showRouteBanner("");
      renderSidebar();
      renderMap();
    });
    sb.querySelector("#sb-mp-pav")?.addEventListener("change", (e) => {
      state.pavId = Number(e.target.value);
      state.selectedPinId = "";
      renderSidebar();
      renderMap();
    });
    sb.querySelector("#sb-mp-sala")?.addEventListener("change", (e) => {
      state.selectedPinId = e.target.value;
      renderMap();
    });
    sb.querySelector("#sb-mp-search")?.addEventListener("input", (e) => {
      state.search = e.target.value;
      renderMap();
    });
    sb.querySelector("#sb-mp-clear-sala")?.addEventListener("click", () => {
      state.search = "";
      state.selectedPinId = "";
      renderSidebar();
      renderMap();
    });
    sb.querySelector("#sb-mp-orig")?.addEventListener("change", (e) => {
      state.origemId = e.target.value;
      calculateRoute();
      renderMap();
    });
    sb.querySelector("#sb-mp-dest")?.addEventListener("change", (e) => {
      state.destinoId = e.target.value;
      calculateRoute();
      renderMap();
    });
    sb.querySelector("#sb-mp-clear-route")?.addEventListener("click", () => {
      state.origemId = "";
      state.destinoId = "";
      state.routeData = null;
      showRouteBanner("");
      renderSidebar();
      renderMap();
    });
  }

  container.querySelector("#mp-reset-zoom").addEventListener("click", () => {
    const pav = getPavimento();
    if (!mapInstance || !pav) return;
    mapInstance.fitBounds([[0, 0], [Number(pav.height) || 1080, Number(pav.width) || 1920]]);
  });

  container.querySelector("#mp-fullscreen").addEventListener("click", () => {
    if (!document.fullscreenElement) {
      canvasEl.requestFullscreen?.().catch(() => {});
    } else {
      document.exitFullscreen?.().catch(() => {});
    }
    setTimeout(() => mapInstance?.invalidateSize(), 200);
  });

  renderSidebar();
  renderMap();
}
