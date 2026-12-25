/**
 * Componente reutilizável de Calendário Interativo (Offline-First, Zero CDN)
 * — Sistema Bancada STI PWA.
 *
 * Estratégia híbrida em um único componente:
 * - Usa **FullCalendar v6** vendored em `/vendor/fullcalendar/` (baixado via `scripts/download_libs.py`
 *   e `00-iniciar.sh`, 100% offline e cache-first no Service Worker) com visualizações
 *   Mês, Semana, Dia e Lista, barras multi-dia contínuas e idioma pt-BR.
 * - Caso `web/vendor/fullcalendar/` não esteja presente, cai automaticamente no calendário
 *   Vanilla JS embutido (grade mensal + lista) com a mesma interface `mountCalendar()`.
 */

import { escapeHtml } from "../format.js";

const MONTHS_PT = [
  "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
  "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
];
const WEEKDAYS_PT = ["Dom", "Seg", "Ter", "Qua", "Qui", "Sex", "Sáb"];

let _fcLoadPromise = null;
let _fcThemeInjected = false;

function injectFullCalendarDarkTheme() {
  if (_fcThemeInjected) return;
  _fcThemeInjected = true;
  const style = document.createElement("style");
  style.id = "bancada-fc-dark-theme";
  style.textContent = `
    .fc {
      --fc-border-color: rgba(255, 255, 255, 0.09);
      --fc-page-bg-color: transparent;
      --fc-neutral-bg-color: rgba(255, 255, 255, 0.03);
      --fc-list-event-hover-bg-color: rgba(255, 255, 255, 0.05);
      --fc-today-bg-color: rgba(255, 75, 75, 0.12);
      --fc-button-bg-color: #1f2633;
      --fc-button-border-color: rgba(255, 255, 255, 0.14);
      --fc-button-text-color: #f3f4f6;
      --fc-button-hover-bg-color: #2a3344;
      --fc-button-hover-border-color: rgba(255, 75, 75, 0.55);
      --fc-button-active-bg-color: #ff4b4b;
      --fc-button-active-border-color: #ff4b4b;
      --fc-event-text-color: #ffffff;
      color: #f3f4f6;
      font-size: 0.84rem;
    }
    .fc .fc-toolbar-title { font-size: 1.08rem; font-weight: 700; text-transform: capitalize; }
    .fc .fc-button { border-radius: 7px; padding: 5px 10px; font-size: 0.8rem; font-weight: 500; box-shadow: none !important; }
    .fc .fc-col-header-cell-cushion { color: #9ca3af; font-size: 0.76rem; text-transform: uppercase; padding: 8px 4px; text-decoration: none; }
    .fc .fc-daygrid-day-number { color: #d1d5db; font-size: 0.78rem; padding: 6px; text-decoration: none; }
    .fc .fc-daygrid-event { border-radius: 4px; padding: 1px 4px; font-size: 0.73rem; cursor: pointer; }
    .fc .fc-list-day-cushion { background: #161b22 !important; }
    .fc .fc-list-event { cursor: pointer; }
    .fc .fc-more-link { color: #38bdf8; font-weight: 600; font-size: 0.72rem; }
  `;
  document.head.appendChild(style);
}

function loadScript(src) {
  return new Promise((resolve, reject) => {
    const existing = document.querySelector(`script[src="${src}"]`);
    if (existing) {
      if (existing.dataset.loaded === "1") return resolve();
      existing.addEventListener("load", () => resolve(), { once: true });
      existing.addEventListener("error", () => reject(new Error(`Falha ao carregar ${src}`)), { once: true });
      return;
    }
    const s = document.createElement("script");
    s.src = src;
    s.async = true;
    s.onload = () => {
      s.dataset.loaded = "1";
      resolve();
    };
    s.onerror = () => reject(new Error(`Falha ao carregar ${src}`));
    document.head.appendChild(s);
  });
}

function ensureFullCalendar() {
  if (window.FullCalendar) return Promise.resolve(true);
  if (_fcLoadPromise) return _fcLoadPromise;

  _fcLoadPromise = (async () => {
    try {
      await loadScript("/vendor/fullcalendar/index.global.min.js");
      try {
        await loadScript("/vendor/fullcalendar/pt-br.global.min.js");
      } catch {
        // segue com fallback interno caso o locale não esteja presente
      }
      return Boolean(window.FullCalendar);
    } catch {
      return false;
    }
  })();

  return _fcLoadPromise;
}

function buildLegendHtml(legend) {
  if (!Array.isArray(legend) || !legend.length) return "";
  return `
    <div style="display:flex;flex-wrap:wrap;gap:12px;font-size:0.76rem;margin-bottom:10px;" class="muted">
      ${legend
        .map(
          (l) =>
            `<span style="display:inline-flex;align-items:center;gap:6px;"><span style="width:10px;height:10px;border-radius:3px;background:${escapeHtml(l.color)};display:inline-block;"></span>${escapeHtml(l.label)}</span>`
        )
        .join("")}
    </div>
  `;
}

function toYmd(d) {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

function parseDatePart(raw) {
  if (!raw) return "";
  const m = String(raw).trim().match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : "";
}

function mountFallbackVanillaCalendar(targetEl, { events = [], legend = [], initialDate = null, onEventClick = null }) {
  const baseDate = initialDate ? new Date(initialDate) : new Date();
  let viewYear = Number.isNaN(baseDate.getTime()) ? new Date().getFullYear() : baseDate.getFullYear();
  let viewMonth = Number.isNaN(baseDate.getTime()) ? new Date().getMonth() : baseDate.getMonth();
  let viewMode = "month";

  const indexedEvents = (Array.isArray(events) ? events : []).map((ev, idx) => ({
    ...ev,
    _idx: idx,
    _startYmd: parseDatePart(ev.start),
    _endYmd: parseDatePart(ev.end) || parseDatePart(ev.start),
  }));

  function eventsForDay(ymd) {
    return indexedEvents.filter((ev) => ev._startYmd && ymd >= ev._startYmd && ymd <= ev._endYmd);
  }

  function eventsForMonth(year, month) {
    const first = `${year}-${String(month + 1).padStart(2, "0")}-01`;
    const last = toYmd(new Date(year, month + 1, 0));
    return indexedEvents
      .filter((ev) => ev._startYmd && ev._endYmd >= first && ev._startYmd <= last)
      .sort((a, b) => a._startYmd.localeCompare(b._startYmd));
  }

  function render() {
    const todayYmd = toYmd(new Date());
    let bodyHtml = "";

    if (viewMode === "month") {
      const startWeekday = new Date(viewYear, viewMonth, 1).getDay();
      const daysInMonth = new Date(viewYear, viewMonth + 1, 0).getDate();
      const totalCells = Math.ceil((startWeekday + daysInMonth) / 7) * 7;

      const cells = [];
      for (let i = 0; i < totalCells; i += 1) {
        const cellDate = new Date(viewYear, viewMonth, 1 - startWeekday + i);
        const ymd = toYmd(cellDate);
        const inMonth = cellDate.getMonth() === viewMonth;
        const isToday = ymd === todayYmd;
        const dayEvs = eventsForDay(ymd);

        const evPills = dayEvs
          .slice(0, 4)
          .map((ev) => {
            const bg = ev.backgroundColor || "#3b82f6";
            return `<button type="button" data-cal-ev="${ev._idx}" title="${escapeHtml(ev.title)}" style="display:block;width:100%;text-align:left;border:none;border-left:3px solid ${escapeHtml(ev.borderColor || bg)};background:${escapeHtml(bg)}cc;color:#fff;font-size:0.7rem;padding:2px 5px;border-radius:4px;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin-top:3px;">${escapeHtml(ev.title)}</button>`;
          })
          .join("");
        const moreBadge = dayEvs.length > 4 ? `<div class="muted" style="font-size:0.68rem;margin-top:2px;">+${dayEvs.length - 4} mais</div>` : "";

        cells.push(`
          <div style="min-height:92px;padding:6px;border:1px solid var(--card-border);border-radius:6px;background:${isToday ? "rgba(255,75,75,0.12)" : inMonth ? "var(--bg-dark)" : "rgba(255,255,255,0.015)"};opacity:${inMonth ? "1" : "0.45"};overflow:hidden;">
            <div style="display:flex;justify-content:space-between;align-items:center;font-size:0.74rem;font-weight:${isToday ? "700" : "500"};color:${isToday ? "#ff4b4b" : "var(--text-secondary)"};">
              <span>${cellDate.getDate()}</span>
              ${isToday ? `<span style="font-size:0.64rem;color:#ff4b4b;">Hoje</span>` : ""}
            </div>
            ${evPills}
            ${moreBadge}
          </div>
        `);
      }

      bodyHtml = `
        <div style="overflow-x:auto;">
          <div style="min-width:680px;">
            <div style="display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:6px;margin-bottom:6px;text-align:center;font-size:0.76rem;font-weight:700;" class="muted">
              ${WEEKDAYS_PT.map((w) => `<div>${w}</div>`).join("")}
            </div>
            <div style="display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:6px;">${cells.join("")}</div>
          </div>
        </div>
      `;
    } else {
      const monthEvs = eventsForMonth(viewYear, viewMonth);
      bodyHtml = monthEvs.length
        ? `<div style="display:flex;flex-direction:column;gap:8px;">
            ${monthEvs
              .map((ev) => {
                const bg = ev.backgroundColor || "#3b82f6";
                const rangeStr = ev._startYmd === ev._endYmd ? ev._startYmd : `${ev._startYmd} → ${ev._endYmd}`;
                return `
                  <button type="button" data-cal-ev="${ev._idx}" class="card" style="text-align:left;cursor:pointer;padding:10px 14px;border-left:4px solid ${escapeHtml(bg)};display:flex;justify-content:space-between;align-items:center;gap:12px;width:100%;">
                    <div>
                      <div style="font-weight:600;font-size:0.86rem;">${escapeHtml(ev.title)}</div>
                      <div class="muted" style="font-size:0.76rem;">${escapeHtml(ev.extendedProps?.tipo || "")}</div>
                    </div>
                    <span class="mono muted" style="font-size:0.78rem;white-space:nowrap;">${escapeHtml(rangeStr)}</span>
                  </button>`;
              })
              .join("")}
          </div>`
        : `<p class="muted" style="margin:0;">Nenhum evento agendado para ${MONTHS_PT[viewMonth]} de ${viewYear}.</p>`;
    }

    targetEl.innerHTML = `
      <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;margin-bottom:12px;">
        <div style="display:flex;align-items:center;gap:6px;">
          <button type="button" class="btn btn-sm" data-cal-nav="prev">‹ Anterior</button>
          <button type="button" class="btn btn-sm" data-cal-nav="today">Hoje</button>
          <button type="button" class="btn btn-sm" data-cal-nav="next">Próximo ›</button>
        </div>
        <h3 style="margin:0;font-size:1.02rem;font-weight:700;">${MONTHS_PT[viewMonth]} de ${viewYear}</h3>
        <div style="display:flex;align-items:center;gap:6px;">
          <button type="button" class="btn btn-sm ${viewMode === "month" ? "btn-primary" : ""}" data-cal-mode="month">📅 Mês</button>
          <button type="button" class="btn btn-sm ${viewMode === "list" ? "btn-primary" : ""}" data-cal-mode="list">📋 Lista</button>
        </div>
      </div>
      ${buildLegendHtml(legend)}
      ${bodyHtml}
    `;

    targetEl.querySelectorAll("button[data-cal-nav]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const dir = btn.dataset.calNav;
        if (dir === "today") {
          const now = new Date();
          viewYear = now.getFullYear();
          viewMonth = now.getMonth();
        } else if (dir === "prev") {
          viewMonth -= 1;
          if (viewMonth < 0) {
            viewMonth = 11;
            viewYear -= 1;
          }
        } else {
          viewMonth += 1;
          if (viewMonth > 11) {
            viewMonth = 0;
            viewYear += 1;
          }
        }
        render();
      });
    });

    targetEl.querySelectorAll("button[data-cal-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        viewMode = btn.dataset.calMode;
        render();
      });
    });

    targetEl.querySelectorAll("button[data-cal-ev]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const ev = indexedEvents[Number(btn.dataset.calEv)];
        if (ev && typeof onEventClick === "function") onEventClick(ev);
      });
    });
  }

  render();
}

/**
 * Monta o calendário interativo dentro de `targetEl`.
 * Usa FullCalendar v6 vendored em `/vendor/fullcalendar/` quando disponível,
 * ou o calendário Vanilla JS nativo como fallback offline.
 */
export function mountCalendar(
  targetEl,
  { events = [], legend = [], initialDate = null, initialView = "dayGridMonth", height = "auto", onEventClick = null } = {}
) {
  if (!targetEl) return;

  targetEl.innerHTML = `${buildLegendHtml(legend)}<div data-cal-canvas class="muted" style="font-size:0.84rem;">Carregando calendário...</div>`;
  const canvasEl = targetEl.querySelector("[data-cal-canvas]");

  ensureFullCalendar().then((hasFc) => {
    if (!targetEl.isConnected) return;

    if (!hasFc || !window.FullCalendar) {
      mountFallbackVanillaCalendar(targetEl, { events, legend, initialDate, onEventClick });
      return;
    }

    injectFullCalendarDarkTheme();
    canvasEl.innerHTML = "";

    const fc = new window.FullCalendar.Calendar(canvasEl, {
      locale: "pt-br",
      initialView,
      initialDate: initialDate || undefined,
      height,
      dayMaxEvents: 4,
      nowIndicator: true,
      headerToolbar: {
        left: "prev,next today",
        center: "title",
        right: "dayGridMonth,timeGridWeek,timeGridDay,listMonth",
      },
      buttonText: {
        today: "Hoje",
        month: "Mês",
        week: "Semana",
        day: "Dia",
        list: "Lista",
      },
      events,
      eventClick: (info) => {
        info.jsEvent.preventDefault();
        if (typeof onEventClick === "function") {
          onEventClick({
            title: info.event.title,
            start: info.event.startStr,
            end: info.event.endStr,
            backgroundColor: info.event.backgroundColor,
            borderColor: info.event.borderColor,
            extendedProps: info.event.extendedProps || {},
          });
        }
      },
    });
    fc.render();
  });
}
