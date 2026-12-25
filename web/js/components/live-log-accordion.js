/**
 * Componente reutilizável de Accordion de Log em Tempo Real — Sistema Bancada STI PWA.
 * Uso:
 *   const acc = createLiveLogAccordion(mountEl, { title: "🔄 Status da Atualização" });
 *   acc.runStream("/api/v1/chamados/orquestrador/stream", {
 *     autoHideMs: 1500,
 *     onDone: async (exitCode) => { ... },
 *   });
 */

export function createLiveLogAccordion(mountEl, { title = "🔄 Status da Execução" } = {}) {
  if (!mountEl) {
    throw new Error("Elemento de montagem não informado para createLiveLogAccordion.");
  }

  mountEl.innerHTML = `
    <details class="card" data-log-details style="padding:10px 14px;display:none;">
      <summary data-log-summary style="cursor:pointer;font-weight:600;font-size:0.86rem;">${title}</summary>
      <div data-log-body class="mono" style="margin-top:8px;font-size:0.78rem;line-height:1.6;white-space:pre-wrap;color:#cbd5e1;max-height:260px;overflow-y:auto;"></div>
    </details>
  `;

  const detailsEl = mountEl.querySelector("[data-log-details]");
  const bodyEl = mountEl.querySelector("[data-log-body]");
  let lines = [];
  let activeSource = null;

  function show() {
    detailsEl.style.display = "block";
    detailsEl.open = true;
  }

  function hide() {
    detailsEl.open = false;
    detailsEl.style.display = "none";
  }

  function clear() {
    lines = [];
    bodyEl.textContent = "";
  }

  function stripAnsi(str) {
    return String(str || "").replace(/\x1b\[[0-9;]*[a-zA-Z]/g, "");
  }

  function append(message) {
    const ts = new Date().toLocaleTimeString("pt-BR");
    lines.push(`[${ts}] ${stripAnsi(message)}`);
    bodyEl.textContent = lines.join("\n");
    bodyEl.scrollTop = bodyEl.scrollHeight;
  }

  function closeStream() {
    if (activeSource) {
      activeSource.close();
      activeSource = null;
    }
  }

  /**
   * Conecta a um endpoint SSE (`text/event-stream`), exibe as linhas ao vivo
   * e opcionalmente oculta o accordion ao finalizar com exit=0.
   */
  function runStream(url, { startMessage, autoHideMs = 1500, onDone } = {}) {
    closeStream();
    clear();
    show();
    if (startMessage) append(startMessage);

    const es = new EventSource(url);
    activeSource = es;

    let finished = false;
    const finalize = async (exitCode) => {
      if (finished) return;
      finished = true;
      closeStream();
      if (typeof onDone === "function") {
        await onDone(exitCode);
      }
      if (String(exitCode) === "0" && autoHideMs > 0) {
        setTimeout(() => hide(), autoHideMs);
      }
    };

    es.onmessage = (ev) => {
      if (ev.data) append(ev.data);
    };
    es.addEventListener("done", (ev) => {
      finalize(ev.data);
    });
    es.onerror = () => {
      append("Conexão de stream encerrada.");
      finalize("-1");
    };

    return () => {
      closeStream();
    };
  }

  return { show, hide, clear, append, closeStream, runStream };
}
