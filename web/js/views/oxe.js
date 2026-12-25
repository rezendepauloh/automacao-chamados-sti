/**
 * View dedicada: Central Telefônica (OXE) — Sistema Bancada STI PWA.
 * Paridade completa com src/tabs/central_telefonica.py:
 * - Sidebar: Sincronizar OXE (SSE + Live Log Accordion), link OXE Web, busca global,
 *   filtros multi-seleção (Categoria, Tipo de Estação, Grupo de Captura, Cat. Rede Pública,
 *   Função/Role), checkboxes MAC/IP e opções de números sem ramal na sequência
 * - 3 subabas: Lista de Ramais, Números Disponíveis (com faixa personalizada) e Ranges Oficiais
 * - Modal completo "📞 Detalhes Completos do Ramal" (6 seções + JSON bruto ou card de ramal livre)
 * - Exportação CSV em todas as 3 subabas + paginação completa
 */

import { apiFetch } from "../api.js";
import { buildKpiGridHtml } from "../components/kpi-cards.js";
import { createLiveLogAccordion } from "../components/live-log-accordion.js";
import { mountPaginatedTable } from "../components/pagination.js";
import { escapeHtml, formatRelativeTime } from "../format.js";

const OFFICIAL_RANGES = [
  { unidade: "PGJ 1", ddd: "67 3312", inicio: 4200, fim: 4299, obs: "" },
  { unidade: "PGJ 1", ddd: "67 3312", inicio: 4300, fim: 4399, obs: "" },
  { unidade: "PGJ 1", ddd: "67 3312", inicio: 5500, fim: 5599, obs: "" },
  { unidade: "PGJ 2", ddd: "67 3318", inicio: 2000, fim: 2099, obs: "" },
  { unidade: "PGJ 2", ddd: "67 3318", inicio: 2100, fim: 2199, obs: "" },
  { unidade: "PGJ 2", ddd: "67 3318", inicio: 3900, fim: 3999, obs: "" },
  { unidade: "PGJ 3", ddd: "67 3318", inicio: 8900, fim: 8999, obs: "Verificar na OXE (doc. original indica fim 8899)" },
  { unidade: "PGJ 3", ddd: "67 2020", inicio: 9300, fim: 9399, obs: "" },
  { unidade: "PGJ 3", ddd: "67 2020", inicio: 9400, fim: 9499, obs: "" },
  { unidade: "PGJ 4", ddd: "67 2020", inicio: 9000, fim: 9099, obs: "" },
  { unidade: "PGJ 4", ddd: "67 2020", inicio: 9100, fim: 9199, obs: "" },
  { unidade: "PGJ 4", ddd: "67 2020", inicio: 9200, fim: 9299, obs: "" },
  { unidade: "PJCHA", ddd: "67 3357", inicio: 2400, fim: 2499, obs: "" },
  { unidade: "PJCHA", ddd: "67 3357", inicio: 2500, fim: 2599, obs: "" },
  { unidade: "PJCGR", ddd: "67 3316", inicio: 2700, fim: 2799, obs: "" },
  { unidade: "PJCGR", ddd: "67 3316", inicio: 2800, fim: 2899, obs: "" },
  { unidade: "PJCGR", ddd: "67 3316", inicio: 2900, fim: 2999, obs: "" },
  { unidade: "PJESP", ddd: "67 3316", inicio: 4000, fim: 4099, obs: "" },
  { unidade: "CORUMBÁ", ddd: "67 2020", inicio: 8700, fim: 8799, obs: "" },
  { unidade: "TRÊS LAGOAS", ddd: "67 2020", inicio: 8800, fim: 8899, obs: "" },
];

function pad4(n) {
  return String(n).padStart(4, "0");
}

function isValidVal(val) {
  const s = String(val ?? "").trim();
  return Boolean(s && !["-", "none", "nan", "null", "0.0.0.0", "00:00:00:00:00:00"].includes(s.toLowerCase()));
}

function getField(item, ...keys) {
  const all = item?.all_fields || item || {};
  for (const k of keys) {
    if (isValidVal(item?.[k])) return String(item[k]).trim();
    if (isValidVal(all[k])) return String(all[k]).trim();
  }
  return "-";
}

function getUnitForExtension(num) {
  for (const r of OFFICIAL_RANGES) {
    if (num >= r.inicio && num <= r.fim) return r.unidade;
  }
  return "-";
}

function formatGapRanges(nums) {
  if (!nums.length) return "Nenhum (faixa completa)";
  const sorted = [...nums].sort((a, b) => a - b);
  const parts = [];
  let start = sorted[0];
  let prev = sorted[0];
  for (let i = 1; i < sorted.length; i += 1) {
    if (sorted[i] === prev + 1) {
      prev = sorted[i];
    } else {
      parts.push(start === prev ? pad4(start) : `${pad4(start)}–${pad4(prev)}`);
      start = sorted[i];
      prev = sorted[i];
    }
  }
  parts.push(start === prev ? pad4(start) : `${pad4(start)}–${pad4(prev)}`);
  return parts.join(", ");
}

function buildExistingSet(items) {
  const set = new Set();
  for (const it of items) {
    const r = String(it.ramal || "").trim();
    if (/^\d+$/.test(r)) set.add(Number(r));
  }
  return set;
}

function findNeighbors(sortedExisting, num) {
  let prev = "-";
  let next = "-";
  for (const n of sortedExisting) {
    if (n < num) prev = pad4(n);
    else if (n > num) {
      next = pad4(n);
      break;
    }
  }
  return { prev, next };
}

function buildOfficialRangesStatus(existingSet) {
  return OFFICIAL_RANGES.map((r) => {
    const capacidade = r.fim - r.inicio + 1;
    let cadastrados = 0;
    const disponiveis = [];
    for (let n = r.inicio; n <= r.fim; n += 1) {
      if (existingSet.has(n)) cadastrados += 1;
      else disponiveis.push(n);
    }
    const ocupacao = capacidade > 0 ? Number(((cadastrados / capacidade) * 100).toFixed(1)) : 0;
    return {
      unidade: r.unidade,
      inicio_tel: `${r.ddd}-${pad4(r.inicio)}`,
      fim_tel: `${r.ddd}-${pad4(r.fim)}`,
      faixa: `${pad4(r.inicio)}–${pad4(r.fim)}`,
      capacidade,
      cadastrados,
      disponiveis_qtd: disponiveis.length,
      ocupacao,
      primeiro_livre: disponiveis.length ? pad4(disponiveis[0]) : "Lotada",
      numeros_disponiveis: formatGapRanges(disponiveis),
      obs: r.obs || "-",
      inicio_int: r.inicio,
      fim_int: r.fim,
    };
  });
}

function buildMissingExtensions(existingSet, customStart = null, customEnd = null) {
  const sortedExisting = [...existingSet].sort((a, b) => a - b);
  const missing = [];

  if (customStart !== null && customEnd !== null) {
    const a = Math.min(customStart, customEnd);
    const b = Math.min(Math.max(customStart, customEnd), a + 10000);
    for (let n = a; n <= b; n += 1) {
      if (!existingSet.has(n)) {
        const { prev, next } = findNeighbors(sortedExisting, n);
        const centena = Math.floor(n / 100) * 100;
        missing.push({
          ramal: pad4(n),
          nome: "🆕 Disponível (Não Cadastrado)",
          unidade_oficial: getUnitForExtension(n),
          faixa: `${pad4(centena)}–${pad4(centena + 99)}`,
          ramal_anterior: prev,
          ramal_proximo: next,
          is_missing_extension: true,
        });
      }
    }
    return missing;
  }

  for (const r of OFFICIAL_RANGES) {
    for (let n = r.inicio; n <= r.fim; n += 1) {
      if (!existingSet.has(n)) {
        const { prev, next } = findNeighbors(sortedExisting, n);
        missing.push({
          ramal: pad4(n),
          nome: "🆕 Disponível (Não Cadastrado)",
          unidade_oficial: r.unidade,
          faixa: `${pad4(r.inicio)}–${pad4(r.fim)}`,
          ramal_anterior: prev,
          ramal_proximo: next,
          is_missing_extension: true,
        });
      }
    }
  }
  return missing;
}

function downloadCsv(filename, headers, rows) {
  const esc = (v) => `"${String(v ?? "").replace(/"/g, '""')}"`;
  const lines = [headers.map(esc).join(";"), ...rows.map((r) => r.map(esc).join(";"))];
  const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function checkboxGroupHtml(group, values, selectedSet) {
  if (!values.length) return `<span class="muted" style="font-size:0.76rem;">Sem opções</span>`;
  return values
    .map(
      (v) => `
      <label style="display:flex;align-items:center;gap:6px;font-size:0.76rem;cursor:pointer;padding:2px 0;">
        <input type="checkbox" data-oxe-group="${group}" value="${escapeHtml(v)}" ${selectedSet.has(v) ? "checked" : ""} />
        <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;" title="${escapeHtml(v)}">${escapeHtml(v)}</span>
      </label>`
    )
    .join("");
}

export async function renderOxe(container, ctx = {}) {
  container.innerHTML = `<div class="card muted">Carregando Central Telefônica (OXE)...</div>`;

  let items = [];
  let oxeUrl = "";
  let fromCache = false;
  let savedAt = null;

  async function fetchOxe() {
    const res = await apiFetch("/api/v1/oxe?limit=5000");
    items = Array.isArray(res.data?.items) ? res.data.items : [];
    oxeUrl = res.data?.oxe_url || "";
    fromCache = res.fromCache;
    savedAt = res.savedAt;
  }

  try {
    await fetchOxe();
  } catch (err) {
    container.innerHTML = `<section class="card"><p class="auth-error">Erro ao carregar OXE: ${escapeHtml(err.message)}</p></section>`;
    return;
  }

  let existingSet = buildExistingSet(items);
  let officialRangesStatus = buildOfficialRangesStatus(existingSet);
  let missingAuto = buildMissingExtensions(existingSet);

  const uniq = (fn) => [...new Set(items.map(fn).filter(isValidVal))].sort((a, b) => a.localeCompare(b, "pt-BR"));
  const categorias = uniq((i) => i.categoria_dispositivo);
  const tiposEstacao = uniq((i) => i.tipo_estacao || i.tipo);
  const gruposCaptura = uniq((i) => i.grupo_captura);
  const catsPub = uniq((i) => i.cat_rede_publica);
  const roles = uniq((i) => i.funcao_role);

  const state = {
    activeTab: "lista", // "lista" | "disponiveis" | "ranges"
    search: "",
    selCategorias: new Set(),
    selTipos: new Set(),
    selGrupos: new Set(),
    selCatPub: new Set(),
    selRoles: new Set(),
    onlyWithMac: false,
    onlyWithIp: false,
    onlyWithoutMac: false,
    onlyWithoutIp: false,
    includeMissing: false,
    onlyMissing: false,
    // Subaba Disponíveis
    dispUnidade: "Todas",
    dispCustomStart: "",
    dispCustomEnd: "",
    // Subaba Ranges
    rangeUnidade: "Todas",
    rangeOnlyFree: false,
  };

  function openRamalModal(item) {
    if (!ctx.openModal) return;
    const ramalNum = item.ramal || "-";
    const safeOxeHref = /^https?:\/\//i.test(oxeUrl) ? oxeUrl : "";

    if (item.is_missing_extension) {
      ctx.openModal({
        title: `🆕 Ramal ${ramalNum} — Não Cadastrado (Disponível)`,
        html: `
          <div class="card" style="padding:12px;border-color:rgba(0,230,118,0.4);background:rgba(0,230,118,0.08);">
            O número <strong>${escapeHtml(ramalNum)}</strong> não está cadastrado na Central Telefônica OXE e está livre na sequência para criação de um novo ramal.
          </div>
          ${buildKpiGridHtml([
            { label: "Unidade Oficial", value: item.unidade_oficial || "-" },
            { label: "Faixa (Centena)", value: item.faixa || "-" },
            { label: "Ramal Anterior", value: item.ramal_anterior || "-", mono: true },
            { label: "Próximo Ramal", value: item.ramal_proximo || "-", mono: true },
          ])}
          ${
            safeOxeHref
              ? `<a class="btn btn-primary" href="${escapeHtml(safeOxeHref)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Abrir Central OXE para Criar Ramal ↗</a>`
              : ""
          }
        `,
      });
      return;
    }

    const nome = getField(item, "nome", "nome_exibido", "nome_titular", "annu_name", "display_name");
    const rawDict = item.all_fields || item;
    const cleanJson = JSON.stringify(
      Object.fromEntries(Object.entries(rawDict).filter(([, v]) => isValidVal(v))),
      null,
      2
    );

    const row2 = (aLabel, aVal, bLabel, bVal) => `
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:10px;font-size:0.82rem;margin-top:8px;">
        <div><span class="muted">${aLabel}:</span> <strong>${escapeHtml(aVal)}</strong></div>
        <div><span class="muted">${bLabel}:</span> <strong>${escapeHtml(bVal)}</strong></div>
      </div>`;

    ctx.openModal({
      title: `📞 Ramal ${ramalNum} — ${nome}`,
      html: `
        <div class="muted" style="font-size:0.78rem;">Ficha técnica completa extraída da Central Telefônica Alcatel-Lucent OmniPCX Enterprise (OXE).</div>

        <details open class="card" style="padding:12px;">
          <summary style="cursor:pointer;font-weight:700;font-size:0.86rem;">👤 Identificação do Assinante &amp; Titular</summary>
          ${row2("Ramal", ramalNum, "Login Externo", getField(item, "login_externo", "external_login"))}
          ${row2("Nome Titular", getField(item, "nome_titular", "annu_name", "nome"), "E-mail", getField(item, "email", "mail_address"))}
          ${row2("Complemento", getField(item, "complemento", "annu_first_name", "utf8_phone_book_first_name"), "Idioma (Language_Id)", getField(item, "language_id"))}
          ${row2("Nome Exibido", getField(item, "nome_exibido", "phone_book_name", "display_name", "nome"), "Qtd. Usuários", getField(item, "number_of_users"))}
        </details>

        <details open class="card" style="padding:12px;">
          <summary style="cursor:pointer;font-weight:700;font-size:0.86rem;">🌐 Rede, IP &amp; Hardware</summary>
          ${row2("Endereço IP", getField(item, "ip", "endereco_ip", "ip_address"), "Endereço PABX", `${getField(item, "endereco_equipamento")} (Rack ${getField(item, "rack", "equipment_address_rack")} / Placa ${getField(item, "placa", "equipment_address_board")} / Term ${getField(item, "terminal", "equipment_address_terminal")})`)}
          ${row2("MAC Address", getField(item, "mac", "mac_address", "ethernet_address"), "Criptografia Nativa", getField(item, "nativeencryption"))}
          ${row2("Categoria Dispositivo", getField(item, "categoria_dispositivo"), "Suporte a Vídeo", getField(item, "videosupportprofile"))}
        </details>

        <details open class="card" style="padding:12px;">
          <summary style="cursor:pointer;font-weight:700;font-size:0.86rem;">📞 Telefonia, Grupo de Captura &amp; Regras de Acesso</summary>
          ${row2("Grupo de Captura", getField(item, "grupo_captura", "pickup_group_name"), "Centro de Custo", getField(item, "centro_de_custo", "cost_center_name", "cost_center_id"))}
          ${row2("Cat. Rede Pública", getField(item, "cat_rede_publica", "public_network_category_id"), "Função Adm", getField(item, "funcao_adm", "function"))}
          ${row2("Cat. Encaminhamento Ext.", getField(item, "external_forwarding_category_id"), "Cat. Chamador", getField(item, "caller_category"))}
          ${row2("Cat. Medição / Tarifação", getField(item, "metering_category"), "Cat. Conexão / Dados", `${getField(item, "connection_category_id")} / ${getField(item, "data_connection_category_id")}`)}
        </details>

        <details class="card" style="padding:12px;">
          <summary style="cursor:pointer;font-weight:700;font-size:0.86rem;">⚙️ Tipo de Estação, Perfil &amp; Teclado</summary>
          ${row2("Tipo de Estação", getField(item, "tipo_estacao", "tipo_de_estacao", "station_type", "tipo"), "Módulos de Extensão", `${getField(item, "add_on_module_1")} / ${getField(item, "add_on_module_2")}`)}
          ${row2("Subtipo de Estação", getField(item, "subtipo", "station_sub_type"), "Teclado Interno", getField(item, "internal_keyboard"))}
          ${row2("Função / Role", getField(item, "funcao_role", "set_role"), "Entidade / Domínio", `${getField(item, "entity_number")} / ${getField(item, "domain_identifier")}`)}
          ${row2("Perfil DM / Tipo", `${getField(item, "dm_profile")} | ${getField(item, "profile_type")}`, "Licença Opex", getField(item, "opex_license"))}
        </details>

        <details class="card" style="padding:12px;">
          <summary style="cursor:pointer;font-weight:700;font-size:0.86rem;">🎙️ Correio de Voz &amp; Recursos Especiais</summary>
          ${row2("Tipo Correio de Voz", getField(item, "voice_mail_type"), "Controle PIN", `${getField(item, "pin_group_control")} (Grupo ${getField(item, "user_pin_group")})`)}
          ${row2("Ramal Correio de Voz", getField(item, "voice_mail_directory_number"), "Atendimento VIP", getField(item, "vip"))}
          ${row2("Grupo ACD", `${getField(item, "acd_group_directory_number")} (${getField(item, "acd_type")})`, "Chamada Urgente", getField(item, "urgent_call"))}
        </details>

        <details class="card" style="padding:12px;">
          <summary style="cursor:pointer;font-weight:700;font-size:0.86rem;">🔍 Dicionário Completo de Dados Brutos (API OXE)</summary>
          <pre class="mono" style="margin:8px 0 0;font-size:0.74rem;max-height:240px;overflow:auto;background:var(--bg-dark);padding:10px;border-radius:8px;">${escapeHtml(cleanJson)}</pre>
        </details>
      `,
    });
  }

  const safeOxeUrl = /^https?:\/\//i.test(oxeUrl) ? oxeUrl : "";
  const unidadesOficiais = ["Todas", ...new Set(OFFICIAL_RANGES.map((r) => r.unidade))];

  container.innerHTML = `
    <div id="oxe-sync-log-mount"></div>

    <div id="oxe-kpi-mount"></div>

    <section class="card" style="padding:12px 16px;">
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn btn-primary" data-oxetab="lista" id="oxe-tab-lista">📋 Lista de Ramais</button>
        <button class="btn" data-oxetab="disponiveis" id="oxe-tab-disp">🆕 Números Disponíveis / Sem Cadastro</button>
        <button class="btn" data-oxetab="ranges" id="oxe-tab-ranges">📐 Ranges Oficiais por Unidade</button>
      </div>
    </section>

    <section class="card" id="oxe-body"></section>
  `;

  const syncAcc = createLiveLogAccordion(container.querySelector("#oxe-sync-log-mount"), {
    title: "🔄 Sincronização da Central Telefônica (OXE)",
  });
  const kpiMount = container.querySelector("#oxe-kpi-mount");
  const bodyEl = container.querySelector("#oxe-body");
  const tabListaBtn = container.querySelector("#oxe-tab-lista");
  const tabDispBtn = container.querySelector("#oxe-tab-disp");
  const tabRangesBtn = container.querySelector("#oxe-tab-ranges");

  function renderSidebarForActiveTab() {
    if (!ctx.setSidebarHtml) return;

    const topActions = `
      <div style="font-weight:700;font-size:0.9rem;">📞 Central OXE</div>
      <button id="sb-oxe-sync" class="btn btn-primary" type="button">🔄 Sincronizar Ramais (OXE)</button>
      ${safeOxeUrl ? `<a class="btn" href="${escapeHtml(safeOxeUrl)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">🌐 Abrir Central OXE ↗</a>` : ""}
    `;

    let filtersHtml = "";
    if (state.activeTab === "lista") {
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">📋 Filtros — Lista de Ramais</div>
        <div>
          <label class="field-label" for="sb-oxe-search">Buscar por Ramal, Nome, IP, MAC ou Login</label>
          <input id="sb-oxe-search" class="input" type="search" value="${escapeHtml(state.search)}" placeholder="Ex: 2153, Jean, 10.111..., 48:7A..." />
        </div>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary style="cursor:pointer;font-size:0.78rem;font-weight:600;">Categoria do Dispositivo (${categorias.length})</summary>
          <div style="max-height:140px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("cat", categorias, state.selCategorias)}</div>
        </details>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary style="cursor:pointer;font-size:0.78rem;font-weight:600;">Tipo de Estação OXE (${tiposEstacao.length})</summary>
          <div style="max-height:140px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("tipo", tiposEstacao, state.selTipos)}</div>
        </details>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary style="cursor:pointer;font-size:0.78rem;font-weight:600;">👥 Grupo de Captura (${gruposCaptura.length})</summary>
          <div style="max-height:140px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("grupo", gruposCaptura, state.selGrupos)}</div>
        </details>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary style="cursor:pointer;font-size:0.78rem;font-weight:600;">🌐 Cat. Rede Pública (${catsPub.length})</summary>
          <div style="max-height:140px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("catpub", catsPub, state.selCatPub)}</div>
        </details>

        <details style="border:1px solid var(--card-border);border-radius:8px;padding:6px 8px;">
          <summary style="cursor:pointer;font-size:0.78rem;font-weight:600;">🎭 Função / Role (${roles.length})</summary>
          <div style="max-height:140px;overflow-y:auto;margin-top:4px;">${checkboxGroupHtml("role", roles, state.selRoles)}</div>
        </details>

        <div style="display:flex;flex-direction:column;gap:4px;font-size:0.76rem;padding-top:4px;border-top:1px solid var(--card-border);">
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-oxe-wmac" ${state.onlyWithMac ? "checked" : ""} /> Apenas com MAC Address</label>
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-oxe-wip" ${state.onlyWithIp ? "checked" : ""} /> Apenas com Endereço IP</label>
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-oxe-nomac" ${state.onlyWithoutMac ? "checked" : ""} /> Apenas sem MAC Address</label>
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-oxe-noip" ${state.onlyWithoutIp ? "checked" : ""} /> Apenas sem Endereço IP</label>
        </div>

        <div style="display:flex;flex-direction:column;gap:4px;font-size:0.76rem;padding-top:6px;border-top:1px solid var(--card-border);">
          <div style="font-weight:600;font-size:0.78rem;">🆕 Números sem Ramal (Sequência)</div>
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-oxe-inc-miss" ${state.includeMissing ? "checked" : ""} /> Incluir números não cadastrados</label>
          <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="sb-oxe-only-miss" ${state.onlyMissing ? "checked" : ""} /> Exibir apenas não cadastrados</label>
        </div>

        <button id="sb-oxe-clear" class="btn" type="button">🧹 Limpar Tudo</button>
      `;
    } else if (state.activeTab === "disponiveis") {
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">🆕 Filtros — Números Disponíveis</div>
        <div>
          <label class="field-label" for="sb-disp-unit">Unidade Oficial</label>
          <select id="sb-disp-unit" class="input">
            ${unidadesOficiais.map((u) => `<option value="${escapeHtml(u)}" ${u === state.dispUnidade ? "selected" : ""}>${escapeHtml(u)}</option>`).join("")}
          </select>
        </div>
        <div>
          <label class="field-label" for="sb-disp-start">Faixa Personalizada (Início)</label>
          <input id="sb-disp-start" class="input mono" type="number" placeholder="Ex: 4200" value="${escapeHtml(state.dispCustomStart)}" />
        </div>
        <div>
          <label class="field-label" for="sb-disp-end">Faixa Personalizada (Fim)</label>
          <input id="sb-disp-end" class="input mono" type="number" placeholder="Ex: 4299" value="${escapeHtml(state.dispCustomEnd)}" />
        </div>
        <div style="display:flex;gap:6px;">
          <button id="sb-disp-apply" class="btn btn-primary" type="button" style="flex:1;">Aplicar</button>
          <button id="sb-disp-clear" class="btn" type="button">🧹 Limpar</button>
        </div>
      `;
    } else {
      filtersHtml = `
        <div style="font-weight:600;font-size:0.8rem;padding-top:6px;border-top:1px solid var(--card-border);">📐 Filtros — Ranges Oficiais</div>
        <div>
          <label class="field-label" for="sb-range-unit">Unidade Oficial</label>
          <select id="sb-range-unit" class="input">
            ${unidadesOficiais.map((u) => `<option value="${escapeHtml(u)}" ${u === state.rangeUnidade ? "selected" : ""}>${escapeHtml(u)}</option>`).join("")}
          </select>
        </div>
        <label style="display:flex;align-items:center;gap:6px;font-size:0.78rem;cursor:pointer;">
          <input type="checkbox" id="sb-range-free" ${state.rangeOnlyFree ? "checked" : ""} /> Apenas faixas com ramais livres
        </label>
        <button id="sb-range-clear" class="btn" type="button">🧹 Limpar filtros</button>
      `;
    }

    const sb = ctx.setSidebarHtml(`${topActions}${filtersHtml}`);

    // Botão sincronizar (comum às 3 subabas)
    sb.querySelector("#sb-oxe-sync")?.addEventListener("click", () => {
      const btn = sb.querySelector("#sb-oxe-sync");
      btn.disabled = true;
      const t0 = performance.now();
      syncAcc.runStream("/api/v1/oxe/sync/stream", {
        startMessage: "Iniciando sincronização dos ramais da Central OXE...",
        autoHideMs: 1500,
        onDone: async (rc) => {
          try {
            await fetchOxe();
            existingSet = buildExistingSet(items);
            officialRangesStatus = buildOfficialRangesStatus(existingSet);
            missingAuto = buildMissingExtensions(existingSet);
            const elapsed = ((performance.now() - t0) / 1000).toFixed(2);
            syncAcc.append(`Concluído (exit=${rc}) em ${elapsed}s — ${items.length} ramais carregados.`);
            renderAll();
          } catch (err) {
            syncAcc.append(`ERRO ao recarregar ramais: ${err.message}`);
          } finally {
            btn.disabled = false;
          }
        },
      });
    });

    if (state.activeTab === "lista") {
      const groupMap = {
        cat: state.selCategorias,
        tipo: state.selTipos,
        grupo: state.selGrupos,
        catpub: state.selCatPub,
        role: state.selRoles,
      };
      sb.querySelector("#sb-oxe-search")?.addEventListener("input", (e) => {
        state.search = e.target.value;
        renderAll();
      });
      sb.querySelectorAll("input[data-oxe-group]").forEach((cb) => {
        cb.addEventListener("change", (e) => {
          const set = groupMap[e.target.dataset.oxeGroup];
          if (!set) return;
          if (e.target.checked) set.add(e.target.value);
          else set.delete(e.target.value);
          renderAll();
        });
      });
      const bindFlag = (sel, key) => {
        sb.querySelector(sel)?.addEventListener("change", (e) => {
          state[key] = e.target.checked;
          renderAll();
        });
      };
      bindFlag("#sb-oxe-wmac", "onlyWithMac");
      bindFlag("#sb-oxe-wip", "onlyWithIp");
      bindFlag("#sb-oxe-nomac", "onlyWithoutMac");
      bindFlag("#sb-oxe-noip", "onlyWithoutIp");
      bindFlag("#sb-oxe-inc-miss", "includeMissing");
      bindFlag("#sb-oxe-only-miss", "onlyMissing");

      sb.querySelector("#sb-oxe-clear")?.addEventListener("click", () => {
        state.search = "";
        Object.values(groupMap).forEach((s) => s.clear());
        state.onlyWithMac = false;
        state.onlyWithIp = false;
        state.onlyWithoutMac = false;
        state.onlyWithoutIp = false;
        state.includeMissing = false;
        state.onlyMissing = false;
        renderSidebarForActiveTab();
        renderAll();
      });
    } else if (state.activeTab === "disponiveis") {
      sb.querySelector("#sb-disp-unit")?.addEventListener("change", (e) => {
        state.dispUnidade = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-disp-apply")?.addEventListener("click", () => {
        state.dispCustomStart = sb.querySelector("#sb-disp-start").value.trim();
        state.dispCustomEnd = sb.querySelector("#sb-disp-end").value.trim();
        renderAll();
      });
      sb.querySelector("#sb-disp-clear")?.addEventListener("click", () => {
        state.dispUnidade = "Todas";
        state.dispCustomStart = "";
        state.dispCustomEnd = "";
        renderSidebarForActiveTab();
        renderAll();
      });
    } else {
      sb.querySelector("#sb-range-unit")?.addEventListener("change", (e) => {
        state.rangeUnidade = e.target.value;
        renderAll();
      });
      sb.querySelector("#sb-range-free")?.addEventListener("change", (e) => {
        state.rangeOnlyFree = e.target.checked;
        renderAll();
      });
      sb.querySelector("#sb-range-clear")?.addEventListener("click", () => {
        state.rangeUnidade = "Todas";
        state.rangeOnlyFree = false;
        renderSidebarForActiveTab();
        renderAll();
      });
    }
  }

  function getFilteredLista() {
    let base = items;
    if (state.onlyMissing) {
      base = missingAuto;
    } else if (state.includeMissing) {
      base = [...items, ...missingAuto].sort((a, b) => Number(a.ramal || 0) - Number(b.ramal || 0));
    }

    const q = state.search.trim().toLowerCase();
    return base.filter((it) => {
      if (state.selCategorias.size && !state.selCategorias.has(it.categoria_dispositivo)) return false;
      if (state.selTipos.size && !state.selTipos.has(it.tipo_estacao || it.tipo)) return false;
      if (state.selGrupos.size && !state.selGrupos.has(it.grupo_captura)) return false;
      if (state.selCatPub.size && !state.selCatPub.has(it.cat_rede_publica)) return false;
      if (state.selRoles.size && !state.selRoles.has(it.funcao_role)) return false;
      if (state.onlyWithMac && !isValidVal(it.mac)) return false;
      if (state.onlyWithIp && !isValidVal(it.ip)) return false;
      if (state.onlyWithoutMac && isValidVal(it.mac)) return false;
      if (state.onlyWithoutIp && isValidVal(it.ip)) return false;

      if (!q) return true;
      const haystack = it.all_fields
        ? Object.values(it.all_fields).join(" ")
        : Object.values(it).join(" ");
      return haystack.toLowerCase().includes(q);
    });
  }

  function renderAll() {
    const filteredLista = getFilteredLista();
    const withIpOrMac = items.filter((i) => isValidVal(i.ip) || isValidVal(i.mac)).length;

    kpiMount.innerHTML = buildKpiGridHtml([
      {
        label: "Ramais (Filtrados / Cadastrados)",
        valueHtml: `${filteredLista.length} <span class="muted" style="font-size:0.95rem;font-weight:400;">/ ${items.length}</span>`,
        sub: fromCache ? `Cache offline (${formatRelativeTime(savedAt)})` : "Atualizado do servidor",
      },
      { label: "Com IP ou MAC", value: withIpOrMac, color: "var(--info-color)", sub: "Estações IP / Softphones" },
      { label: "Disponíveis (Oficiais)", value: missingAuto.length, color: "var(--accent-ok)", sub: "Livres nas faixas oficiais" },
      { label: "Ranges Oficiais", value: officialRangesStatus.length, sub: "Faixas mapeadas por unidade" },
    ]);

    tabListaBtn.textContent = `📋 Lista de Ramais (${filteredLista.length})`;
    tabDispBtn.textContent = `🆕 Números Disponíveis (${missingAuto.length})`;
    tabRangesBtn.textContent = `📐 Ranges Oficiais (${officialRangesStatus.length})`;

    [tabListaBtn, tabDispBtn, tabRangesBtn].forEach((b) =>
      b.classList.toggle("btn-primary", b.dataset.oxetab === state.activeTab)
    );

    if (state.activeTab === "lista") {
      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title">📋 Lista de Ramais (${filteredLista.length})</h2>
            <div class="muted" style="font-size:0.78rem;">Clique em qualquer linha ou no botão <strong>👁️ Detalhes</strong> para abrir o modal com a ficha completa do ramal.</div>
          </div>
          <button id="oxe-csv-lista" class="btn" type="button">📥 Exportar CSV</button>
        </div>
        <div id="oxe-lista-tbl"></div>
      `;

      bodyEl.querySelector("#oxe-csv-lista").addEventListener("click", () => {
        downloadCsv(
          `oxe_ramais_${Date.now()}.csv`,
          ["Ramal", "Nome", "Unidade/Localidade", "Setor", "Categoria", "Tipo Estação", "Grupo Captura", "IP", "MAC"],
          filteredLista.map((r) => [
            r.ramal, r.nome, r.unidade_oficial || r.localidade || "", r.setor || "",
            r.categoria_dispositivo || "", r.tipo_estacao || r.tipo || "", r.grupo_captura || "", r.ip || "", r.mac || "",
          ])
        );
      });

      const tblMount = bodyEl.querySelector("#oxe-lista-tbl");
      mountPaginatedTable(tblMount, {
        rows: filteredLista,
        emptyMessage: "Nenhum ramal encontrado para os filtros aplicados.",
        pageSize: 50,
        columns: [
          {
            label: "Ação",
            render: (r) =>
              `<td><button class="btn btn-sm" data-oxe-open="${escapeHtml(r.ramal)}" data-oxe-miss="${r.is_missing_extension ? "1" : "0"}" type="button" style="white-space:nowrap;">👁️ Detalhes</button></td>`,
          },
          { label: "Ramal", render: (r) => `<td class="mono"><strong>${escapeHtml(r.ramal || "—")}</strong></td>` },
          { label: "Nome / Titular", render: (r) => `<td>${escapeHtml(r.nome || "—")}</td>` },
          { label: "Categoria", render: (r) => `<td><span class="nav-badge">${escapeHtml(r.categoria_dispositivo || (r.is_missing_extension ? "Disponível" : "—"))}</span></td>` },
          { label: "Tipo Estação", render: (r) => `<td>${escapeHtml(r.tipo_estacao || r.tipo || "—")}</td>` },
          { label: "Grupo Captura", render: (r) => `<td>${escapeHtml(r.grupo_captura || "—")}</td>` },
          { label: "IP", render: (r) => `<td class="mono">${escapeHtml(r.ip || "—")}</td>` },
          { label: "MAC", render: (r) => `<td class="mono">${escapeHtml(r.mac || "—")}</td>` },
        ],
      });

      tblMount.addEventListener("click", (e) => {
        if (e.target.closest("a, select, input")) return;
        const btn = e.target.closest("button[data-oxe-open]");
        const tr = e.target.closest("tbody tr");
        const targetBtn = btn || (tr ? tr.querySelector("button[data-oxe-open]") : null);
        if (!targetBtn) return;
        const ramal = String(targetBtn.dataset.oxeOpen || "").trim();
        const isMiss = targetBtn.dataset.oxeMiss === "1";
        const found = filteredLista.find(
          (x) => String(x.ramal || "").trim() === ramal && Boolean(x.is_missing_extension) === isMiss
        );
        if (found) openRamalModal(found);
      });
      tblMount.querySelectorAll("tbody tr").forEach((tr) => {
        tr.style.cursor = "pointer";
      });
    } else if (state.activeTab === "disponiveis") {
      const customA = /^\d+$/.test(state.dispCustomStart) ? Number(state.dispCustomStart) : null;
      const customB = /^\d+$/.test(state.dispCustomEnd) ? Number(state.dispCustomEnd) : null;
      const dispList = buildMissingExtensions(existingSet, customA, customB).filter(
        (m) => state.dispUnidade === "Todas" || m.unidade_oficial === state.dispUnidade
      );

      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title">🆕 Números Disponíveis (Não Cadastrados na Sequência)</h2>
            <div class="muted" style="font-size:0.78rem;">Use os filtros no menu lateral esquerdo para filtrar por Unidade Oficial ou Faixa Personalizada.</div>
          </div>
          <button id="oxe-csv-disp" class="btn" type="button">📥 Exportar CSV</button>
        </div>

        <div id="oxe-disp-tbl"></div>
      `;

      bodyEl.querySelector("#oxe-csv-disp").addEventListener("click", () => {
        downloadCsv(
          `oxe_disponiveis_${Date.now()}.csv`,
          ["Ramal Livre", "Unidade Oficial", "Faixa", "Ramal Anterior", "Próximo Ramal"],
          dispList.map((m) => [m.ramal, m.unidade_oficial, m.faixa, m.ramal_anterior, m.ramal_proximo])
        );
      });

      const tblMount = bodyEl.querySelector("#oxe-disp-tbl");
      mountPaginatedTable(tblMount, {
        rows: dispList,
        emptyMessage: "Nenhum número disponível encontrado para a faixa/unidade selecionada.",
        pageSize: 50,
        columns: [
          {
            label: "Ação",
            render: (m) => `<td><button class="btn btn-sm" data-oxe-open-miss="${escapeHtml(m.ramal)}" type="button">👁️ Detalhes</button></td>`,
          },
          { label: "Ramal Livre", render: (m) => `<td class="mono"><strong style="color:var(--accent-ok);">${escapeHtml(m.ramal)}</strong></td>` },
          { label: "Unidade Oficial", render: (m) => `<td><span class="nav-badge">${escapeHtml(m.unidade_oficial)}</span></td>` },
          { label: "Faixa", render: (m) => `<td class="mono">${escapeHtml(m.faixa)}</td>` },
          { label: "Ramal Anterior", render: (m) => `<td class="mono">${escapeHtml(m.ramal_anterior)}</td>` },
          { label: "Próximo Ramal", render: (m) => `<td class="mono">${escapeHtml(m.ramal_proximo)}</td>` },
        ],
      });

      tblMount.addEventListener("click", (e) => {
        const btn = e.target.closest("button[data-oxe-open-miss]");
        if (!btn) return;
        const found = dispList.find((m) => String(m.ramal) === String(btn.dataset.oxeOpenMiss));
        if (found) openRamalModal(found);
      });
    } else {
      const rangesFiltered = officialRangesStatus.filter((r) => {
        if (state.rangeUnidade !== "Todas" && r.unidade !== state.rangeUnidade) return false;
        if (state.rangeOnlyFree && r.disponiveis_qtd <= 0) return false;
        return true;
      });

      const chartHtml = rangesFiltered.length
        ? `
        <div class="card" style="padding:14px;margin-bottom:14px;background:var(--bg-dark);">
          <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;margin-bottom:10px;">
            <div style="font-weight:700;font-size:0.86rem;">📊 Ocupação &amp; Disponibilidade por Faixa Oficial</div>
            <div style="display:flex;gap:12px;font-size:0.74rem;" class="muted">
              <span style="display:inline-flex;align-items:center;gap:5px;"><span style="width:10px;height:10px;border-radius:3px;background:#ff4b4b;display:inline-block;"></span> Cadastrados</span>
              <span style="display:inline-flex;align-items:center;gap:5px;"><span style="width:10px;height:10px;border-radius:3px;background:#00e676;display:inline-block;"></span> Disponíveis</span>
            </div>
          </div>
          <div style="display:flex;flex-direction:column;gap:8px;">
            ${rangesFiltered
              .map((r) => {
                const occPct = Math.min(100, Math.max(0, r.ocupacao));
                const freePct = Number((100 - occPct).toFixed(1));
                return `
                <div style="display:grid;grid-template-columns:165px 1fr 125px;gap:10px;align-items:center;font-size:0.78rem;">
                  <div style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="${escapeHtml(r.unidade)} (${escapeHtml(r.faixa)})">
                    <strong>${escapeHtml(r.unidade)}</strong> <span class="mono muted">${escapeHtml(r.faixa)}</span>
                  </div>
                  <div style="height:16px;border-radius:6px;overflow:hidden;background:rgba(255,255,255,0.06);display:flex;">
                    <div style="width:${occPct}%;background:#ff4b4b;" title="Cadastrados: ${r.cadastrados} (${occPct}%)"></div>
                    <div style="width:${freePct}%;background:#00e676;" title="Disponíveis: ${r.disponiveis_qtd} (${freePct}%)"></div>
                  </div>
                  <div class="mono" style="text-align:right;white-space:nowrap;font-size:0.74rem;">
                    <span style="color:#ff8a8a;">${r.cadastrados}</span> / <span style="color:var(--accent-ok);font-weight:700;">${r.disponiveis_qtd} liv.</span> (${occPct}%)
                  </div>
                </div>`;
              })
              .join("")}
          </div>
        </div>`
        : "";

      bodyEl.innerHTML = `
        <div class="section-header">
          <div>
            <h2 class="section-title">📐 Ranges Oficiais de Telefones para Cadastro (OXE)</h2>
            <div class="muted" style="font-size:0.78rem;">Use os filtros no menu lateral esquerdo para filtrar por Unidade Oficial ou exibir apenas faixas com vagas.</div>
          </div>
          <button id="oxe-csv-ranges" class="btn" type="button">📥 Exportar CSV</button>
        </div>

        ${chartHtml}

        <div id="oxe-ranges-tbl"></div>
      `;

      bodyEl.querySelector("#oxe-csv-ranges").addEventListener("click", () => {
        downloadCsv(
          `oxe_ranges_oficiais_${Date.now()}.csv`,
          ["Unidade", "Início", "Fim", "Faixa", "Capacidade", "Cadastrados", "Disponíveis", "Ocupação (%)", "Primeiro Livre", "Números Disponíveis", "Observação"],
          rangesFiltered.map((r) => [
            r.unidade, r.inicio_tel, r.fim_tel, r.faixa, r.capacidade, r.cadastrados,
            r.disponiveis_qtd, `${r.ocupacao}%`, r.primeiro_livre, r.numeros_disponiveis, r.obs,
          ])
        );
      });

      mountPaginatedTable(bodyEl.querySelector("#oxe-ranges-tbl"), {
        rows: rangesFiltered,
        emptyMessage: "Nenhuma faixa oficial encontrada para o filtro selecionado.",
        pageSize: 25,
        columns: [
          { label: "Unidade", render: (r) => `<td><strong>${escapeHtml(r.unidade)}</strong></td>` },
          { label: "Início", render: (r) => `<td class="mono" style="white-space:nowrap;">${escapeHtml(r.inicio_tel)}</td>` },
          { label: "Fim", render: (r) => `<td class="mono" style="white-space:nowrap;">${escapeHtml(r.fim_tel)}</td>` },
          { label: "Faixa", render: (r) => `<td class="mono">${escapeHtml(r.faixa)}</td>` },
          { label: "Cap.", render: (r) => `<td class="mono">${r.capacidade}</td>` },
          { label: "Cad.", render: (r) => `<td class="mono">${r.cadastrados}</td>` },
          { label: "Livres", render: (r) => `<td class="mono"><strong style="color:${r.disponiveis_qtd > 0 ? "var(--accent-ok)" : "var(--danger-color)"};">${r.disponiveis_qtd}</strong></td>` },
          { label: "Ocupação", render: (r) => `<td class="mono">${r.ocupacao}%</td>` },
          { label: "1º Livre", render: (r) => `<td class="mono">${escapeHtml(r.primeiro_livre)}</td>` },
          { label: "Números Disponíveis", render: (r) => `<td style="font-size:0.76rem;max-width:280px;">${escapeHtml(r.numeros_disponiveis)}</td>` },
          { label: "Observação", render: (r) => `<td class="muted" style="font-size:0.76rem;">${escapeHtml(r.obs)}</td>` },
        ],
      });
    }
  }

  [tabListaBtn, tabDispBtn, tabRangesBtn].forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeTab = btn.dataset.oxetab;
      renderSidebarForActiveTab();
      renderAll();
    });
  });

  renderSidebarForActiveTab();
  renderAll();
}
