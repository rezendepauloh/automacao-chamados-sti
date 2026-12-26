/**
 * Componente reutilizável de diagramas GoJS (Offline-First, Zero CDN)
 * — Sistema Bancada STI PWA.
 * Usa `/vendor/gojs/go.js` (v2.3.17 baixado via `scripts/download_libs.py` e cacheado no SW).
 * Fornece:
 * - renderGoJsOuTree(targetEl, opts)
 * - renderGoJsOrgChart(targetEl, opts)
 */

import { escapeHtml } from "../format.js";

let _goJsPromise = null;

export function ensureGoJs() {
  if (window.go) return Promise.resolve(true);
  if (_goJsPromise) return _goJsPromise;

  _goJsPromise = new Promise((resolve) => {
    const existing = document.querySelector('script[src="/vendor/gojs/go.js"]');
    if (existing) {
      if (existing.dataset.loaded === "1") return resolve(Boolean(window.go));
      existing.addEventListener("load", () => resolve(Boolean(window.go)), { once: true });
      existing.addEventListener("error", () => resolve(false), { once: true });
      return;
    }
    const s = document.createElement("script");
    s.src = "/vendor/gojs/go.js";
    s.async = true;
    s.onload = () => {
      s.dataset.loaded = "1";
      resolve(Boolean(window.go));
    };
    s.onerror = () => resolve(false);
    document.head.appendChild(s);
  });

  return _goJsPromise;
}

function makeToolbarHtml(idPrefix, extraText = "") {
  return `
    <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;margin-bottom:8px;">
      <div class="muted" style="font-size:0.78rem;">${extraText}</div>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button type="button" class="btn btn-sm" data-gj-act="fit">🎯 Centralizar</button>
        <button type="button" class="btn btn-sm" data-gj-act="expand">➕ Expandir nível</button>
        <button type="button" class="btn btn-sm" data-gj-act="collapse">➖ Recolher tudo</button>
        <button type="button" class="btn btn-sm" data-gj-act="zoomin">🔍+</button>
        <button type="button" class="btn btn-sm" data-gj-act="zoomout">🔍−</button>
      </div>
    </div>
    <div id="${idPrefix}-canvas" style="width:100%;height:620px;background:#0d1117;border:1px solid var(--card-border);border-radius:8px;overflow:hidden;"></div>
  `;
}

function bindToolbar(container, diagram) {
  container.querySelector('[data-gj-act="fit"]')?.addEventListener("click", () => {
    diagram.commandHandler.zoomToFit();
  });
  container.querySelector('[data-gj-act="expand"]')?.addEventListener("click", () => {
    diagram.startTransaction("expandAll");
    diagram.nodes.each((n) => {
      if (n.isVisible()) {
        n.isTreeExpanded = true;
      }
    });
    diagram.commitTransaction("expandAll");
    diagram.commandHandler.zoomToFit();
  });
  container.querySelector('[data-gj-act="collapse"]')?.addEventListener("click", () => {
    diagram.startTransaction("collapseAll");
    diagram.nodes.each((n) => {
      if (n.findTreeLevel() >= 1) n.isTreeExpanded = false;
    });
    diagram.commitTransaction("collapseAll");
    diagram.commandHandler.zoomToFit();
  });
  container.querySelector('[data-gj-act="zoomin"]')?.addEventListener("click", () => {
    diagram.commandHandler.increaseZoom();
  });
  container.querySelector('[data-gj-act="zoomout"]')?.addEventListener("click", () => {
    diagram.commandHandler.decreaseZoom();
  });
}

/**
 * Renderiza a Árvore de Unidades Organizacionais (OUs) em canvas GoJS interativo.
 */
export async function renderGoJsOuTree(
  targetEl,
  { ous = [], users = [], computers = [], search = "", onNodeClick = null } = {}
) {
  if (!targetEl) return false;
  const ok = await ensureGoJs();
  if (!ok || !window.go || !targetEl.isConnected) return false;

  const go = window.go;
  const $ = go.GraphObject.make;

  const uCountByOu = new Map();
  const cCountByOu = new Map();
  for (const u of users) uCountByOu.set(u.parent_ou_dn, (uCountByOu.get(u.parent_ou_dn) || 0) + 1);
  for (const c of computers) cCountByOu.set(c.parent_ou_dn, (cCountByOu.get(c.parent_ou_dn) || 0) + 1);

  const validDns = new Set(ous.map((o) => o.dn));
  const q = String(search || "").trim().toLowerCase();

  const nodeDataArray = ous.map((o) => {
    const parent = validDns.has(o.parent_dn) ? o.parent_dn : undefined;
    const uCnt = uCountByOu.get(o.dn) || 0;
    const cCnt = cCountByOu.get(o.dn) || 0;
    const isMatch = Boolean(q && `${o.name || ""} ${o.dn || ""} ${o.canonical_name || ""}`.toLowerCase().includes(q));
    return {
      key: o.dn,
      parent,
      name: o.name || o.dn,
      counts: `👤 ${uCnt}   💻 ${cCnt}`,
      isMatch,
      raw: o,
    };
  });

  targetEl.innerHTML = makeToolbarHtml(
    "gj-ou",
    `GoJS v2.3 • <strong>${ous.length}</strong> OUs • Use o scroll para zoom e arraste para navegar.`
  );
  const canvasEl = targetEl.querySelector("#gj-ou-canvas");

  const diagram = $(go.Diagram, canvasEl, {
    "undoManager.isEnabled": false,
    "toolManager.mouseWheelBehavior": go.ToolManager.WheelZoom,
    initialAutoScale: go.Diagram.UniformToFill,
    contentAlignment: go.Spot.TopCenter,
    layout: $(go.TreeLayout, {
      angle: 0,
      layerSpacing: 52,
      nodeSpacing: 16,
      arrangement: go.TreeLayout.ArrangementVertical,
    }),
  });

  diagram.nodeTemplate = $(
    go.Node,
    "Auto",
    {
      isTreeExpanded: true,
      click: (_e, obj) => {
        if (typeof onNodeClick === "function" && obj.part?.data?.raw) {
          onNodeClick(obj.part.data.raw);
        }
      },
    },
    $(
      go.Shape,
      "RoundedRectangle",
      {
        fill: "#1a1f29",
        stroke: "#3b82f6",
        strokeWidth: 1.5,
        cursor: "pointer",
      },
      new go.Binding("stroke", "isMatch", (m) => (m ? "#f59e0b" : "#3b82f6")),
      new go.Binding("strokeWidth", "isMatch", (m) => (m ? 3 : 1.5)),
      new go.Binding("fill", "isMatch", (m) => (m ? "#2a2315" : "#1a1f29"))
    ),
    $(
      go.Panel,
      "Horizontal",
      { margin: new go.Margin(7, 10, 7, 10) },
      $(
        go.Panel,
        "Vertical",
        $(
          go.TextBlock,
          {
            font: "600 12px system-ui, sans-serif",
            stroke: "#f3f4f6",
            maxSize: new go.Size(210, NaN),
            wrap: go.TextBlock.WrapFit,
            alignment: go.Spot.Left,
          },
          new go.Binding("text", "name", (n) => `📁 ${n}`)
        ),
        $(
          go.TextBlock,
          {
            font: "11px ui-monospace, monospace",
            stroke: "#9ca3af",
            margin: new go.Margin(3, 0, 0, 0),
            alignment: go.Spot.Left,
          },
          new go.Binding("text", "counts")
        )
      ),
      $("TreeExpanderButton", {
        margin: new go.Margin(0, 0, 0, 8),
        width: 16,
        height: 16,
      })
    )
  );

  diagram.linkTemplate = $(
    go.Link,
    { routing: go.Link.Orthogonal, corner: 6 },
    $(go.Shape, { stroke: "#374151", strokeWidth: 1.3 })
  );

  diagram.model = new go.TreeModel(nodeDataArray);

  // Recolhe a partir do nível 2 para não poluir na abertura
  diagram.startTransaction("initCollapse");
  diagram.nodes.each((n) => {
    if (n.findTreeLevel() >= 1) n.isTreeExpanded = false;
  });
  diagram.commitTransaction("initCollapse");

  // Se houver busca ativa, expande caminho e centraliza no primeiro resultado
  if (q) {
    const firstMatch = diagram.nodes.filter((n) => n.data.isMatch).first();
    if (firstMatch) {
      let cur = firstMatch.findTreeParentNode();
      while (cur) {
        cur.isTreeExpanded = true;
        cur = cur.findTreeParentNode();
      }
      diagram.centerRect(firstMatch.actualBounds);
      diagram.scale = Math.max(diagram.scale, 0.85);
    }
  } else {
    setTimeout(() => diagram.commandHandler.zoomToFit(), 80);
  }

  bindToolbar(targetEl, diagram);
  return true;
}

/**
 * Renderiza o Organograma de Pessoas (gestor → liderados) em canvas GoJS interativo.
 */
export async function renderGoJsOrgChart(
  targetEl,
  { users = [], search = "", onNodeClick = null } = {}
) {
  if (!targetEl) return false;
  const ok = await ensureGoJs();
  if (!ok || !window.go || !targetEl.isConnected) return false;

  const go = window.go;
  const $ = go.GraphObject.make;

  const q = String(search || "").trim().toLowerCase();
  const byDn = new Map(users.filter((u) => u.dn).map((u) => [u.dn, u]));

  // Mantém apenas usuários que têm gestor ou lideram alguém para o organograma ficar legível
  const hasReports = new Set();
  for (const u of users) {
    if (u.manager && byDn.has(u.manager)) hasReports.add(u.manager);
  }
  const orgUsers = users.filter((u) => (u.manager && byDn.has(u.manager)) || hasReports.has(u.dn));
  const targetList = orgUsers.length ? orgUsers : users.slice(0, 120);
  const validKeys = new Set(targetList.map((u) => u.dn || u.sam_account_name));

  const nodeDataArray = targetList.map((u) => {
    const key = u.dn || u.sam_account_name;
    const parent = u.manager && validKeys.has(u.manager) ? u.manager : undefined;
    const isMatch = Boolean(q && `${u.display_name || ""} ${u.title || ""} ${u.department || ""}`.toLowerCase().includes(q));
    return {
      key,
      parent,
      name: u.display_name || u.sam_account_name,
      title: u.title || "—",
      dept: u.department || "",
      isMatch,
      raw: u,
    };
  });

  targetEl.innerHTML = makeToolbarHtml(
    "gj-org",
    `GoJS v2.3 • <strong>${targetList.length}</strong> pessoas com vínculo hierárquico • Clique em um cartão para ver a ficha completa.`
  );
  const canvasEl = targetEl.querySelector("#gj-org-canvas");

  const diagram = $(go.Diagram, canvasEl, {
    "undoManager.isEnabled": false,
    "toolManager.mouseWheelBehavior": go.ToolManager.WheelZoom,
    contentAlignment: go.Spot.TopCenter,
    layout: $(go.TreeLayout, {
      angle: 90,
      layerSpacing: 44,
      nodeSpacing: 18,
    }),
  });

  diagram.nodeTemplate = $(
    go.Node,
    "Auto",
    {
      cursor: "pointer",
      click: (_e, obj) => {
        if (typeof onNodeClick === "function" && obj.part?.data?.raw) {
          onNodeClick(obj.part.data.raw);
        }
      },
    },
    $(
      go.Shape,
      "RoundedRectangle",
      { fill: "#1a1f29", stroke: "#10b981", strokeWidth: 1.5 },
      new go.Binding("stroke", "isMatch", (m) => (m ? "#f59e0b" : "#10b981")),
      new go.Binding("strokeWidth", "isMatch", (m) => (m ? 3 : 1.5)),
      new go.Binding("fill", "isMatch", (m) => (m ? "#2a2315" : "#1a1f29"))
    ),
    $(
      go.Panel,
      "Vertical",
      { margin: new go.Margin(8, 12, 8, 12), defaultAlignment: go.Spot.Center },
      $(
        go.TextBlock,
        {
          font: "700 12px system-ui, sans-serif",
          stroke: "#f3f4f6",
          maxSize: new go.Size(190, NaN),
          wrap: go.TextBlock.WrapFit,
          textAlign: "center",
        },
        new go.Binding("text", "name")
      ),
      $(
        go.TextBlock,
        {
          font: "11px system-ui, sans-serif",
          stroke: "#9ca3af",
          maxSize: new go.Size(190, NaN),
          wrap: go.TextBlock.WrapFit,
          margin: new go.Margin(2, 0, 0, 0),
          textAlign: "center",
        },
        new go.Binding("text", "title")
      ),
      $(
        go.TextBlock,
        {
          font: "10px ui-monospace, monospace",
          stroke: "#38bdf8",
          maxSize: new go.Size(190, NaN),
          margin: new go.Margin(3, 0, 0, 0),
          textAlign: "center",
        },
        new go.Binding("text", "dept")
      ),
      $("TreeExpanderButton", {
        margin: new go.Margin(5, 0, 0, 0),
        width: 16,
        height: 16,
      })
    )
  );

  diagram.linkTemplate = $(
    go.Link,
    { routing: go.Link.Orthogonal, corner: 6 },
    $(go.Shape, { stroke: "#4b5563", strokeWidth: 1.4 })
  );

  diagram.model = new go.TreeModel(nodeDataArray);

  diagram.startTransaction("initCollapse");
  diagram.nodes.each((n) => {
    if (n.findTreeLevel() >= 1) n.isTreeExpanded = false;
  });
  diagram.commitTransaction("initCollapse");

  if (q) {
    const firstMatch = diagram.nodes.filter((n) => n.data.isMatch).first();
    if (firstMatch) {
      let cur = firstMatch.findTreeParentNode();
      while (cur) {
        cur.isTreeExpanded = true;
        cur = cur.findTreeParentNode();
      }
      diagram.centerRect(firstMatch.actualBounds);
      diagram.scale = Math.max(diagram.scale, 0.85);
    }
  } else {
    setTimeout(() => diagram.commandHandler.zoomToFit(), 80);
  }

  bindToolbar(targetEl, diagram);
  return true;
}

export function renderGoJsFallbackNotice() {
  return `<div class="muted" style="font-size:0.78rem;margin-bottom:8px;">⚠️ <code>${escapeHtml("/vendor/gojs/go.js")}</code> não encontrado — exibindo árvore HTML nativa. Execute <code>python3 scripts/download_libs.py</code>.</div>`;
}
