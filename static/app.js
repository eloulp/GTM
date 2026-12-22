const state = {
  mode: "personalizada",
  portafolio: "__ALL__",
  prevKey: null,
  currKey: null,
  estado: "__ALL__",
  tipoTrabajo: "__ALL__",
  allTablesVisible: false,
  activeSection: "all",
  egDetailFilter: "__ALL__",
  egSearch: "",
  egSelectedPulsoProyecto: null,
  egCrossFilter: null,
  esfuerzoChartMode: "top10",
  esfuerzoTableTab: "all",
  esfuerzoSearch: "",
  dashboard: null,
  selectedFile: null,
  editingCorteId: null,
  pptOrder: null,
  pptSelected: null,
};

let dashboardRequestSeq = 0;
let lastRenderedEstadosKey = "";
let lastRenderedPortafoliosKey = "";

const DEFAULT_PORTAFOLIOS = [
  { key: "clients", label: "01 Clients Projects" },
  { key: "sap", label: "02 SAP Projects" },
  { key: "staffing", label: "03 Staffing Services" },
  { key: "inhouse", label: "04 HH In-house Projects" },
  { key: "cell", label: "05 Cell Initiatives" },
];

const PORTAFOLIO_LABELS = {
  __ALL__: "Todos",
  __NONE__: "Ninguno",
  clients: "01 Clients Projects",
  sap: "02 SAP Projects",
  staffing: "03 Staffing Services",
  inhouse: "04 HH In-house Projects",
  cell: "05 Cell Initiatives",
};

const PORTAFOLIO_FILE_TAGS = {
  clients: "_01_Clients_Projects",
  sap: "_02_SAP_Projects",
  staffing: "_03_Staffing_Services",
  inhouse: "_04_HH_Inhouse_Projects",
  cell: "_05_Cell_Initiatives",
};

function parsePortafolioKeys(portafolio = state.portafolio) {
  if (!portafolio || portafolio === "__ALL__") return null;
  if (portafolio === "__NONE__") return [];
  const rawList = Array.isArray(portafolio)
    ? portafolio
    : String(portafolio).split(",").map((s) => s.trim()).filter(Boolean);
  if (rawList.includes("__ALL__")) return null;
  const cleaned = rawList.filter((k) => k && k !== "__NONE__");
  if (!cleaned.length) return [];
  if (cleaned.length === DEFAULT_PORTAFOLIOS.length) return null;
  return cleaned;
}

function getPortafolioLabel(portafolio = state.portafolio) {
  const keys = parsePortafolioKeys(portafolio);
  if (keys === null) return "Todos";
  if (!keys.length) return "Ninguno";
  if (keys.length === 1) return PORTAFOLIO_LABELS[keys[0]] || keys[0];
  if (keys.length === 2) return keys.map((k) => PORTAFOLIO_LABELS[k] || k).join(" + ");
  return `${keys.length} portafolios`;
}

function getPortafolioFileTag(portafolio = state.portafolio) {
  const keys = parsePortafolioKeys(portafolio);
  if (keys === null) return "";
  if (!keys.length) return "_Sin_Portafolio";
  if (keys.length === 1) return PORTAFOLIO_FILE_TAGS[keys[0]] || `_${keys[0]}`;
  return `_${keys.length}_Portafolios`;
}

const PORTAFOLIO_PPTX_LABELS = {
  clients: "Clients Projects",
  sap: "SAP Projects",
  staffing: "Staffing Services",
  inhouse: "HH In-house Projects",
  cell: "Cell Initiatives",
};

function getPortafolioPptxLabel(portafolio = state.portafolio) {
  const keys = parsePortafolioKeys(portafolio);
  if (keys === null) return "Portafolio Completo";
  if (!keys.length) return "Sin Portafolio";
  if (keys.length === 1) return `Portafolio ${PORTAFOLIO_PPTX_LABELS[keys[0]] || keys[0]}`;
  return keys.map((k) => PORTAFOLIO_PPTX_LABELS[k] || k).join(" + ");
}

function stripExportTitleParentheses(baseTitle) {
  return String(baseTitle || "")
    .replace(/\s*\([^)]*\)/g, "")
    .replace(/\s{2,}/g, " ")
    .trim();
}

function formatExportViewTitle(baseTitle, portafolio = state.portafolio) {
  return `${stripExportTitleParentheses(baseTitle)} - ${getPortafolioPptxLabel(portafolio)}`;
}

function formatViewTitle(baseTitle, portafolio = state.portafolio) {
  return `${baseTitle} - ${getPortafolioLabel(portafolio)}`;
}

const PREV_COLOR = "#9AA8BA";
const CURR_COLOR = "#05549D";
const PALETTE = [
  "#05549D", "#66CCFF", "#660099", "#FF3399", "#00CCAA",
  "#373A36", "#2B7DE9", "#9333EA", "#F472B6", "#38BDF8",
  "#0E7490", "#A855F7", "#64748B", "#E11D48",
];

const ESTADO_GEN_COLORS = {
  "En cumplimiento": "#0E9F6E",
  "En precaución": "#EAB308",
  "En incumplimiento": "#FF3399",
  "Sin informe de estado": "#9AA8BA",
};

const PLOT_CFG = { responsive: true, displaylogo: false };

function switchTab(tab) {
  document.querySelectorAll(".nav-tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === tab));
  document.querySelectorAll(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === `tab-${tab}`));
  if (tab === "dashboard") {
    loadDashboard();
  } else {
    loadHistory();
  }
}

document.querySelectorAll(".nav-tab").forEach((btn) => {
  btn.addEventListener("click", () => switchTab(btn.dataset.tab));
});

// ==================== DASHBOARD ====================

function appendMultiFilterParam(params, paramName, value) {
  if (value === "__ALL__") {
    params.set(paramName, "__ALL__");
  } else if (value === "__NONE__" || (Array.isArray(value) && value.length === 0)) {
    params.set(paramName, "__NONE__");
  } else if (Array.isArray(value)) {
    value.forEach((item) => params.append(paramName, item));
  } else {
    params.set(paramName, value || "__ALL__");
  }
}

function buildDashboardFilterParams() {
  const params = new URLSearchParams({
    mode: state.mode,
    tipo_trabajo_override: state.tipoTrabajo,
  });
  appendMultiFilterParam(params, "portafolio", state.portafolio);
  appendMultiFilterParam(params, "estado", state.estado);
  if (state.prevKey) params.set("prev_key", state.prevKey);
  if (state.currKey) params.set("curr_key", state.currKey);
  return params;
}

async function loadDashboard() {
  const reqId = ++dashboardRequestSeq;
  const params = buildDashboardFilterParams();

  const res = await fetch(`/api/dashboard?${params.toString()}`);
  const data = await res.json();
  if (reqId !== dashboardRequestSeq) return;
  state.dashboard = data;
  state.egCrossFilter = null;
  state.egSelectedPulsoProyecto = null;

  const emptyEl = document.getElementById("empty-state");
  const contentEl = document.getElementById("dashboard-content");

  if (!data.has_data) {
    emptyEl.classList.remove("hidden");
    contentEl.classList.add("hidden");
    return;
  }

  emptyEl.classList.add("hidden");
  contentEl.classList.remove("hidden");

  populateControls(data);
  renderKPIs(data);
  renderAllViews(data);
}

function getSelectedValuesSet(stateVal, allKeys) {
  if (stateVal === "__ALL__") return new Set(allKeys);
  if (stateVal === "__NONE__") return new Set();
  if (Array.isArray(stateVal)) return new Set(stateVal);
  if (typeof stateVal === "string" && stateVal.includes(",")) {
    return new Set(stateVal.split(",").map((s) => s.trim()).filter(Boolean));
  }
  return stateVal ? new Set([stateVal]) : new Set();
}

function updateMultiTriggerLabel({ stateVal, options, textElId, triggerBtnId, allLabel, noneLabel, countSuffix }) {
  const textEl = document.getElementById(textElId);
  const triggerBtn = document.getElementById(triggerBtnId);
  if (!textEl || !triggerBtn) return;

  const allKeys = options.map((o) => o.key);
  const selectedSet = getSelectedValuesSet(stateVal, allKeys);
  const selectedOpts = options.filter((o) => selectedSet.has(o.key));

  let label;
  if (options.length > 0 && selectedOpts.length === options.length) {
    label = allLabel;
  } else if (selectedOpts.length === 0) {
    label = noneLabel;
  } else if (selectedOpts.length === 1) {
    label = selectedOpts[0].label;
  } else if (selectedOpts.length === 2 && selectedOpts.map((o) => o.label).join(", ").length <= 32) {
    label = selectedOpts.map((o) => o.label).join(", ");
  } else {
    label = `${selectedOpts.length} ${countSuffix}`;
  }
  textEl.textContent = label;
  triggerBtn.title = selectedOpts.length ? selectedOpts.map((o) => o.label).join(", ") : noneLabel;
}

function syncMultiCheckboxes(cfg) {
  const menu = document.getElementById(cfg.menuId);
  if (!menu) return;
  const allKeys = cfg.options.map((o) => o.key);
  const selectedSet = getSelectedValuesSet(cfg.getState(), allKeys);
  const allChk = document.getElementById(cfg.allChkId);
  const itemChks = menu.querySelectorAll(`.${cfg.itemClass}`);

  let checkedCount = 0;
  itemChks.forEach((chk) => {
    const isChecked = selectedSet.has(chk.value);
    chk.checked = isChecked;
    if (isChecked) checkedCount += 1;
  });

  if (allChk) {
    allChk.checked = cfg.options.length > 0 && checkedCount === cfg.options.length;
    allChk.indeterminate = checkedCount > 0 && checkedCount < cfg.options.length;
  }
  updateMultiTriggerLabel({
    stateVal: cfg.getState(),
    options: cfg.options,
    textElId: cfg.textElId,
    triggerBtnId: cfg.triggerBtnId,
    allLabel: cfg.allLabel,
    noneLabel: cfg.noneLabel,
    countSuffix: cfg.countSuffix,
  });
}

function renderMultiCheckboxes(cfg) {
  const menu = document.getElementById(cfg.menuId);
  if (!menu) return;

  const key = JSON.stringify(cfg.options);
  if (key !== cfg.getLastKey()) {
    cfg.setLastKey(key);
    menu.innerHTML = `
      <label class="checkbox-menu-item checkbox-menu-all">
        <input type="checkbox" id="${cfg.allChkId}" />
        <span>${escapeHtml(cfg.allLabel)}</span>
      </label>
      <div class="checkbox-menu-divider"></div>
      ${cfg.options
        .map(
          (opt) => `
        <label class="checkbox-menu-item">
          <input type="checkbox" class="${cfg.itemClass}" value="${escapeHtml(opt.key)}" />
          <span>${escapeHtml(opt.label)}</span>
        </label>`
        )
        .join("")}
    `;

    const allChk = document.getElementById(cfg.allChkId);
    if (allChk) {
      allChk.addEventListener("change", () => {
        cfg.setState(allChk.checked ? "__ALL__" : "__NONE__");
        syncMultiCheckboxes(cfg);
        loadDashboard();
      });
    }

    menu.querySelectorAll(`.${cfg.itemClass}`).forEach((chk) => {
      chk.addEventListener("change", () => {
        const checkedVals = Array.from(menu.querySelectorAll(`.${cfg.itemClass}`))
          .filter((el) => el.checked)
          .map((el) => el.value);
        if (checkedVals.length === 0) {
          cfg.setState("__NONE__");
        } else if (checkedVals.length === cfg.options.length) {
          cfg.setState("__ALL__");
        } else {
          cfg.setState(checkedVals);
        }
        syncMultiCheckboxes(cfg);
        loadDashboard();
      });
    });
  }

  syncMultiCheckboxes(cfg);
}

function renderEstadoCheckboxes(estadosDisponibles) {
  renderMultiCheckboxes({
    menuId: "estado-checkbox-menu",
    allChkId: "chk-estado-all",
    itemClass: "chk-estado-item",
    textElId: "estado-trigger-text",
    triggerBtnId: "btn-estado-dropdown",
    allLabel: "Todos los estados",
    noneLabel: "Ningún estado",
    countSuffix: "estados seleccionados",
    options: estadosDisponibles.map((e) => ({ key: e, label: e })),
    getState: () => state.estado,
    setState: (val) => { state.estado = val; },
    getLastKey: () => lastRenderedEstadosKey,
    setLastKey: (k) => { lastRenderedEstadosKey = k; },
  });
}

function renderPortafolioCheckboxes(portafoliosDisponibles) {
  renderMultiCheckboxes({
    menuId: "portafolio-checkbox-menu",
    allChkId: "chk-portafolio-all",
    itemClass: "chk-portafolio-item",
    textElId: "portafolio-trigger-text",
    triggerBtnId: "btn-portafolio-dropdown",
    allLabel: "Todos los portafolios",
    noneLabel: "Ningún portafolio",
    countSuffix: "portafolios seleccionados",
    options: portafoliosDisponibles,
    getState: () => state.portafolio,
    setState: (val) => { state.portafolio = val; },
    getLastKey: () => lastRenderedPortafoliosKey,
    setLastKey: (k) => { lastRenderedPortafoliosKey = k; },
  });
}

function toggleDropdownMenu(menuId, btnId, forceOpen = null) {
  const menu = document.getElementById(menuId);
  const btn = document.getElementById(btnId);
  if (!menu || !btn) return;
  const shouldOpen = forceOpen === null ? menu.classList.contains("hidden") : Boolean(forceOpen);
  menu.classList.toggle("hidden", !shouldOpen);
  btn.setAttribute("aria-expanded", shouldOpen ? "true" : "false");
}

function toggleEstadoMenu(forceOpen = null) {
  toggleDropdownMenu("estado-checkbox-menu", "btn-estado-dropdown", forceOpen);
}

function togglePortafolioMenu(forceOpen = null) {
  toggleDropdownMenu("portafolio-checkbox-menu", "btn-portafolio-dropdown", forceOpen);
}

function populateControls(data) {
  const selMode = document.getElementById("select-mode");
  const selPrev = document.getElementById("select-prev");
  const selCurr = document.getElementById("select-curr");
  const selTipo = document.getElementById("select-tipo");

  if (selMode && data.mode) {
    selMode.value = data.mode;
  }

  const periods = data.periods || [];
  selCurr.innerHTML = periods
    .map((p) => `<option value="${p.key}">${p.label}</option>`)
    .join("");
  selCurr.value = data.curr_period.key;

  selPrev.innerHTML =
    `<option value="__NONE__">(Sin periodo anterior)</option>` +
    periods.map((p) => `<option value="${p.key}">${p.label}</option>`).join("");
  selPrev.value = data.prev_period ? data.prev_period.key : "__NONE__";

  const estados = data.filters.estados_disponibles || [];
  if (data.filters.estado === "__ALL__") {
    state.estado = "__ALL__";
  } else if (data.filters.estado === "__NONE__") {
    state.estado = "__NONE__";
  } else if (Array.isArray(data.filters.estados_seleccionados)) {
    state.estado = data.filters.estados_seleccionados;
  }
  renderEstadoCheckboxes(estados);

  const portafolios = data.filters.portafolios_disponibles || DEFAULT_PORTAFOLIOS;
  if (data.filters.portafolio === "__ALL__") {
    state.portafolio = "__ALL__";
  } else if (data.filters.portafolio === "__NONE__") {
    state.portafolio = "__NONE__";
  } else if (Array.isArray(data.filters.portafolios_seleccionados)) {
    state.portafolio = data.filters.portafolios_seleccionados;
  }
  renderPortafolioCheckboxes(portafolios);

  selTipo.value = data.filters.tipo_trabajo;
}

function fmtDeltaBadge(delta) {
  if (delta > 0) return `<span class="delta-badge delta-pos">+${delta}</span>`;
  if (delta < 0) return `<span class="delta-badge delta-neg">${delta}</span>`;
  return `<span class="delta-badge delta-zero">0</span>`;
}

function renderKPIs(data) {
  const k = data.kpis;
  const prevLabel = data.prev_period ? data.prev_period.fecha_corte : "—";
  const currLabel = data.curr_period.fecha_corte;
  const portTag = getPortafolioLabel(data.filters.portafolio || "__ALL__");
  const estadoTag =
    data.filters.estado === "__ALL__"
      ? "Todos"
      : data.filters.estado === "__NONE__"
        ? "Ninguno"
        : data.filters.estado;
  document.getElementById("kpi-grid").innerHTML = `
    <div class="kpi-card">
      <div class="kpi-label">Clientes · ${escapeHtml(portTag)} (${escapeHtml(estadoTag)}) · ${currLabel}</div>
      <div class="kpi-value-row">
        <span class="kpi-value">${k.clientes_activos}</span>
        ${data.prev_period ? fmtDeltaBadge(k.clientes_delta) : ""}
      </div>
      <div class="muted">vs ${prevLabel}</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Proyectos y Servicios (SPP)</div>
      <div class="kpi-value-row">
        <span class="kpi-value">${k.spp_activos}</span>
        ${data.prev_period ? fmtDeltaBadge(k.spp_delta) : ""}
      </div>
      <div class="muted">Recuento P. ${k.spp_proyectos ?? 0} (${k.spp_proyectos_pct ?? 0}%) / S. ${k.spp_servicios ?? 0} (${k.spp_servicios_pct ?? 0}%)</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Países con presencia</div>
      <div class="kpi-value-row">
        <span class="kpi-value">${k.paises}</span>
      </div>
      <div class="muted">Áreas geográficas activas</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">En Cumplimiento (Estado General)</div>
      <div class="kpi-value-row">
        <span class="kpi-value">${k.cumplimiento_pct}%</span>
        <span class="delta-badge ${Number(k.cumplimiento_pct || 0) >= 75 ? "delta-pos" : "delta-neg"}">Meta 75%</span>
      </div>
      <div class="muted">Sobre total de SPP en estado analizado</div>
    </div>
  `;
}

const TABLE_CROSSFILTER_META = {
  "tbl-pais": { title: "1. País (Clientes)", field: "pais", countMode: "clientes", getDataset: (d) => d.views.pais },
  "tbl-spp-pais": { title: "2. SPP por País", field: "pais", getDataset: (d) => d.views.spp_pais },
  "tbl-segmentos": { title: "3. Segmentos (Clientes)", field: "segmento", countMode: "clientes", getDataset: (d) => d.views.segmentos },
  "tbl-contratacion": { title: "4. Tipo de Contratación", field: "tipo_contratacion", getDataset: (d) => d.views.tipo_contratacion },
  "tbl-categorias": { title: "6. Categorías por Cliente", field: "cliente", countMode: "categorias", getDataset: (d) => d.views.categorias },
  "tbl-clientes": { title: "7. Clientes por Categoría", field: "categoria", countMode: "clientes", getDataset: (d) => d.views.clientes },
  "tbl-spp-cat-proy": { title: "8. Categorías · Proyectos", field: "categoria", tipoTrabajo: "Proyecto", getDataset: (d) => d.views.spp_categorias.proyectos },
  "tbl-spp-cat-serv": { title: "8. Categorías · Servicios", field: "categoria", tipoTrabajo: "Servicio", getDataset: (d) => d.views.spp_categorias.servicios },
  "tbl-emb-proy": { title: "9. Embajadores · Proyectos", field: "embajador", tipoTrabajo: "Proyecto", getDataset: (d) => d.views.embajadores.proyectos },
  "tbl-emb-serv": { title: "9. Embajadores · Servicios", field: "embajador", tipoTrabajo: "Servicio", getDataset: (d) => d.views.embajadores.servicios },
  "tbl-resp-proy": { title: "10. Resp. Funcionales · Proyectos", field: "responsable_funcional", tipoTrabajo: "Proyecto", getDataset: (d) => d.views.responsables_funcionales.proyectos },
  "tbl-resp-serv": { title: "10. Resp. Funcionales · Servicios", field: "responsable_funcional", tipoTrabajo: "Servicio", getDataset: (d) => d.views.responsables_funcionales.servicios },
  "tbl-lid-proy": { title: "11. Líderes · Proyectos", field: "project_manager", tipoTrabajo: "Proyecto", getDataset: (d) => d.views.lideres_proyectos.proyectos },
  "tbl-lid-serv": { title: "11. Líderes · Servicios", field: "project_manager", tipoTrabajo: "Servicio", getDataset: (d) => d.views.lideres_proyectos.servicios },
  "tbl-va-proy": { title: "12. Valor Agregado · Proyectos", field: "ac_csm", isArray: true, tipoTrabajo: "Proyecto", getDataset: (d) => d.views.valor_agregado.proyectos },
  "tbl-va-serv": { title: "12. Valor Agregado · Servicios", field: "ac_csm", isArray: true, tipoTrabajo: "Servicio", getDataset: (d) => d.views.valor_agregado.servicios },
  "tbl-estado-gen": { title: "13. Cumplimiento (Semáforo)", field: "estado_general", prevField: "estado_anterior", getDataset: (d) => d.views.estado_general.cumplimiento },
  "tbl-estado-inv": { title: "13. Distribución por Estado", field: "estado_inv_actual", prevField: "estado_inv_anterior", useAllEstados: true, getDataset: (d) => d.views.estado_general.estados_inversion },
};

function formatHours(val, { decimals = 1, withUnit = true } = {}) {
  const num = Number(val || 0);
  const abs = Math.abs(num);
  const useDecimals = abs > 0 && abs < 10 ? Math.max(decimals, 2) : (Number.isInteger(num) ? 0 : decimals);
  const formatted = num.toLocaleString("es-ES", {
    minimumFractionDigits: 0,
    maximumFractionDigits: useDecimals,
  });
  return withUnit ? `${formatted} h` : formatted;
}

function formatSignedHours(val, { decimals = 1, withUnit = true } = {}) {
  const num = Number(val || 0);
  const base = formatHours(num, { decimals, withUnit });
  return num > 0 ? `+${base}` : base;
}

function renderTotalPill(dataset, hasPrev, prevTitle, currTitle) {
  if (!dataset) return "";
  const currTotal = dataset.curr_total ?? 0;
  const prevTotal = dataset.prev_total ?? 0;
  if (hasPrev) {
    return `<span class="chart-total-pill" title="Conteo general distinto (${escapeHtml(prevTitle)} vs ${escapeHtml(currTitle)})">
      <span class="pill-prev">${prevTotal} →</span> <strong>${currTotal}</strong> registros
    </span>`;
  }
  return `<span class="chart-total-pill" title="Conteo general distinto (${escapeHtml(currTitle)})">
    Total: <strong>${currTotal}</strong> registros
  </span>`;
}

function renderEsfuerzoTotalPill(dataset, hasPrev, prevTitle, currTitle) {
  if (!dataset) return "";
  const currTotal = dataset.curr_total ?? 0;
  const prevTotal = dataset.prev_total ?? 0;
  const delta = dataset.total_delta ?? 0;
  if (hasPrev) {
    return `<span class="chart-total-pill" title="Esfuerzo Invertido total (${escapeHtml(prevTitle)} vs ${escapeHtml(currTitle)})">
      <span class="pill-prev">${formatHours(prevTotal)} →</span> <strong>${formatHours(currTotal)}</strong> (${formatSignedHours(delta)})
    </span>`;
  }
  return `<span class="chart-total-pill" title="Esfuerzo Invertido total (${escapeHtml(currTitle)})">
    Esfuerzo Invertido: <strong>${formatHours(currTotal)}</strong>
  </span>`;
}

function buildContratacionTableHtml(dataset, prevTitle, currTitle, tableWrapId = "tbl-contratacion") {
  const rows = dataset.rows || [];
  const esf = dataset.esfuerzo || {};
  const totalDelta = dataset.total_delta ?? 0;
  const deltaClass = totalDelta > 0 ? "delta-pos" : totalDelta < 0 ? "delta-neg" : "delta-zero";
  const deltaText = totalDelta > 0 ? `+${totalDelta}` : `${totalDelta}`;
  const esfTotalDelta = esf.total_delta ?? 0;
  const esfDeltaCls = esfTotalDelta > 0 ? "delta-pos" : esfTotalDelta < 0 ? "delta-neg" : "delta-zero";
  const isDrillable = Boolean(tableWrapId && TABLE_CROSSFILTER_META[tableWrapId]);
  const cf = state.egCrossFilter;
  const rowClsBase = isDrillable ? "pivot-row-clickable" : "";

  return `
    <table class="data-table">
      <thead>
        <tr>
          <th>Tipo de Contratación</th>
          <th class="num">SPP (${prevTitle})</th>
          <th class="num">SPP (${currTitle})</th>
          <th class="num">Δ SPP</th>
          <th class="num">Esfuerzo Ant. (h)</th>
          <th class="num">Esfuerzo Act. (h)</th>
          <th class="num">Δ Esfuerzo (h)</th>
          <th class="num">Δ % Horas</th>
        </tr>
      </thead>
      <tbody>
        ${rows
          .map((r) => {
            const dc = r.delta > 0 ? "delta-pos" : r.delta < 0 ? "delta-neg" : "delta-zero";
            const ds = r.delta > 0 ? `+${r.delta}` : `${r.delta}`;
            const ed = Number(r.esfuerzo_delta || 0);
            const edc = ed > 0 ? "delta-pos" : ed < 0 ? "delta-neg" : "delta-zero";
            const edPct = Number(r.esfuerzo_delta_pct || 0);
            const isActiveRow = Boolean(isDrillable && cf && cf.tableWrapId === tableWrapId && cf.label === r.label);
            const rowCls = isActiveRow ? `${rowClsBase} pivot-row-active` : rowClsBase;
            const dataAttrs = isDrillable
              ? `data-label="${escapeHtml(r.label)}" data-prev="${r.prev}" data-curr="${r.curr}" title="Clic para filtrar el detalle por ${escapeHtml(r.label)}"`
              : "";
            return `
              <tr class="${rowCls}" ${dataAttrs}>
                <td>${escapeHtml(r.label)}</td>
                <td class="num">${r.prev}</td>
                <td class="num"><strong>${r.curr}</strong></td>
                <td class="num"><span class="delta-badge ${dc}">${ds}</span></td>
                <td class="num">${formatHours(r.esfuerzo_prev)}</td>
                <td class="num"><strong>${formatHours(r.esfuerzo_curr)}</strong></td>
                <td class="num"><span class="delta-badge ${edc}">${formatSignedHours(ed)}</span></td>
                <td class="num">${edPct > 0 ? "+" : ""}${edPct}%</td>
              </tr>
            `;
          })
          .join("")}
      </tbody>
      <tfoot>
        <tr>
          <td title="Total general">Total general</td>
          <td class="num">${dataset.prev_total ?? 0}</td>
          <td class="num">${dataset.curr_total ?? 0}</td>
          <td class="num"><span class="delta-badge ${deltaClass}">${deltaText}</span></td>
          <td class="num">${formatHours(esf.prev_total ?? 0)}</td>
          <td class="num">${formatHours(esf.curr_total ?? 0)}</td>
          <td class="num"><span class="delta-badge ${esfDeltaCls}">${formatSignedHours(esfTotalDelta)}</span></td>
          <td class="num">${(esf.total_delta_pct ?? 0) > 0 ? "+" : ""}${esf.total_delta_pct ?? 0}%</td>
        </tr>
      </tfoot>
    </table>
  `;
}

function buildPivotTableHtml(dataset, prevTitle, currTitle, tableWrapId = "") {
  const rows = dataset.rows || [];
  const totalDelta = dataset.total_delta;
  const deltaClass = totalDelta > 0 ? "delta-pos" : totalDelta < 0 ? "delta-neg" : "delta-zero";
  const deltaText = totalDelta > 0 ? `+${totalDelta}` : `${totalDelta}`;
  const isDrillable = Boolean(tableWrapId && TABLE_CROSSFILTER_META[tableWrapId]);
  const cf = state.egCrossFilter;
  const rowClsBase = isDrillable ? "pivot-row-clickable" : "";

  return `
    <table class="data-table">
      <thead>
        <tr>
          <th>Etiqueta</th>
          <th class="num">${prevTitle}</th>
          <th class="num">${currTitle}</th>
          <th class="num" title="Variación absoluta">Var. (Δ)</th>
          <th class="num">Δ %</th>
        </tr>
      </thead>
      <tbody>
        ${rows
          .map((r) => {
            const dc = r.delta > 0 ? "delta-pos" : r.delta < 0 ? "delta-neg" : "delta-zero";
            const ds = r.delta > 0 ? `+${r.delta}` : `${r.delta}`;
            const isActiveRow = Boolean(isDrillable && cf && cf.tableWrapId === tableWrapId && cf.label === r.label);
            const rowCls = isActiveRow ? `${rowClsBase} pivot-row-active` : rowClsBase;
            const dataAttrs = isDrillable
              ? `data-label="${escapeHtml(r.label)}" data-prev="${r.prev}" data-curr="${r.curr}" title="Clic para filtrar el detalle por ${escapeHtml(r.label)}"`
              : "";
            return `
              <tr class="${rowCls}" ${dataAttrs}>
                <td>${escapeHtml(r.label)}</td>
                <td class="num">${r.prev}</td>
                <td class="num"><strong>${r.curr}</strong></td>
                <td class="num"><span class="delta-badge ${dc}">${ds}</span></td>
                <td class="num">${r.delta_pct > 0 ? "+" : ""}${r.delta_pct}%</td>
              </tr>
            `;
          })
          .join("")}
      </tbody>
      <tfoot>
        <tr>
          <td title="Total general (recuento distinto)">Total general</td>
          <td class="num">${dataset.prev_total}</td>
          <td class="num">${dataset.curr_total}</td>
          <td class="num"><span class="delta-badge ${deltaClass}">${deltaText}</span></td>
          <td class="num">${dataset.total_delta_pct > 0 ? "+" : ""}${dataset.total_delta_pct}%</td>
        </tr>
      </tfoot>
    </table>
  `;
}

function wirePivotTableClicks(tableWrapId) {
  const wrap = document.getElementById(tableWrapId);
  if (!wrap || !TABLE_CROSSFILTER_META[tableWrapId]) return;
  const hasPrev = Boolean(state.dashboard && state.dashboard.prev_period);
  wrap.querySelectorAll("tr.pivot-row-clickable").forEach((tr) => {
    tr.addEventListener("click", (ev) => {
      const label = tr.dataset.label;
      if (label == null) return;
      const prevVal = Number(tr.dataset.prev || 0);
      const currVal = Number(tr.dataset.curr || 0);
      const cell = ev.target && ev.target.closest("td");
      let periodSide = "curr";
      if (hasPrev && cell && cell.cellIndex === 1) {
        periodSide = "prev";
      } else if (hasPrev && currVal === 0 && prevVal > 0) {
        periodSide = "prev";
      }
      applyCrossFilter(tableWrapId, label, periodSide, { fromChart: false });
    });
  });
}

function syncActivePivotRowHighlight() {
  const cf = state.egCrossFilter;
  Object.keys(TABLE_CROSSFILTER_META).forEach((tblId) => {
    const wrap = document.getElementById(tblId);
    if (!wrap) return;
    wrap.querySelectorAll("tr.pivot-row-clickable").forEach((tr) => {
      const active = Boolean(cf && cf.tableWrapId === tblId && tr.dataset.label === cf.label);
      tr.classList.toggle("pivot-row-active", active);
    });
  });
}

function matchesCrossFilter(row, cf) {
  if (!cf) return true;
  if (cf.tipoTrabajo && (row.tipo_trabajo || "") !== cf.tipoTrabajo) {
    return false;
  }
  const targetField = cf.periodSide === "prev" && cf.prevField ? cf.prevField : cf.field;
  const rawVal = row[targetField];
  if (cf.isArray) {
    return Array.isArray(rawVal) && rawVal.includes(cf.label);
  }
  const strVal = String(rawVal || "").trim();
  if (cf.label === "(En blanco)") {
    return !strVal;
  }
  return strVal === cf.label;
}

function applyCrossFilter(tableWrapId, label, periodSide = "curr", { fromChart = true } = {}) {
  const meta = TABLE_CROSSFILTER_META[tableWrapId];
  if (!meta || label == null) return;
  const labelStr = String(label);
  const hasPrev = Boolean(state.dashboard && state.dashboard.prev_period);
  const resolvedSide = hasPrev && periodSide === "prev" ? "prev" : "curr";

  const cur = state.egCrossFilter;
  if (
    !fromChart &&
    cur &&
    cur.tableWrapId === tableWrapId &&
    cur.label === labelStr &&
    cur.periodSide === resolvedSide
  ) {
    state.egCrossFilter = null;
    syncActivePivotRowHighlight();
    renderEstadoGeneralDetailBody();
    return;
  }

  state.egCrossFilter = {
    tableWrapId,
    title: meta.title,
    field: meta.field,
    prevField: meta.prevField || null,
    isArray: Boolean(meta.isArray),
    tipoTrabajo: meta.tipoTrabajo || null,
    countMode: meta.countMode || "registros",
    useAllEstados: Boolean(meta.useAllEstados),
    label: labelStr,
    periodSide: resolvedSide,
  };
  // Reset top detail status pill and close any open Pulso panel so matching rows are clear
  state.egDetailFilter = "__ALL__";
  state.egSelectedPulsoProyecto = null;
  syncActivePivotRowHighlight();
  renderEstadoGeneralDetailBody();

  const detailSec = document.getElementById("sec-estado-general-detalle");
  if (detailSec) {
    detailSec.scrollIntoView({ behavior: "smooth", block: "start" });
  }
}

function createToggleButton(tableWrapId) {
  const visible = state.allTablesVisible;
  return `<button class="btn btn-secondary btn-sm btn-toggle-table" data-table="${tableWrapId}">
    ${visible ? "📊 Ocultar tabla" : "📋 Mostrar tabla"}
  </button>`;
}

function createSingleExportBtn(sectionId) {
  return `<button class="btn btn-secondary btn-sm btn-export-single" data-sec="${sectionId}" title="Descargar entregable PPT de esta vista">📈 Exportar Gráfico</button>`;
}

function renderAllViews(data) {
  const v = data.views;
  const prevTitle = data.prev_period ? data.prev_period.fecha_corte : "Sin anterior";
  const currTitle = data.curr_period.fecha_corte;
  const hasPrev = Boolean(data.prev_period);
  const tableCls = state.allTablesVisible ? "" : "hidden";
  const portafolio = data.filters.portafolio || state.portafolio || "__ALL__";
  const vt = (base) => escapeHtml(formatViewTitle(base, portafolio));

  const container = document.getElementById("views-container");
  container.innerHTML = `
    <!-- 1. PAIS -->
    <article class="report-card" id="sec-pais">
      <div class="card-header">
        <div>
          <h3>${vt("1. Distribución de Clientes por Área Geográfica (PAÍS)")}</h3>
          <p class="muted">Recuento distinto de Cliente por País · Comparativa ${prevTitle} vs ${currTitle}</p>
        </div>
        <div class="card-actions">${renderTotalPill(v.pais, hasPrev, prevTitle, currTitle)}${createSingleExportBtn("sec-pais")}${createToggleButton("tbl-pais")}</div>
      </div>
      <div class="two-col-charts">
        <div id="chart-pais-map" class="chart-box"></div>
        <div id="chart-pais-bar" class="chart-box"></div>
      </div>
      <div id="tbl-pais" class="pivot-table-wrap ${tableCls}">
        ${buildPivotTableHtml(v.pais, prevTitle, currTitle, "tbl-pais")}
      </div>
    </article>

    <!-- 2. SPP PAIS -->
    <article class="report-card" id="sec-spp-pais">
      <div class="card-header">
        <div>
          <h3>${vt("2. Proyectos y Servicios por Área Geográfica (SPP PAÍS)")}</h3>
          <p class="muted">Recuento distinto de Proyecto por País · Comparativa ${prevTitle} vs ${currTitle}</p>
        </div>
        <div class="card-actions">${renderTotalPill(v.spp_pais, hasPrev, prevTitle, currTitle)}${createSingleExportBtn("sec-spp-pais")}${createToggleButton("tbl-spp-pais")}</div>
      </div>
      <div class="two-col-charts">
        <div id="chart-spp-pais-map" class="chart-box"></div>
        <div id="chart-spp-pais-bar" class="chart-box"></div>
      </div>
      <div id="tbl-spp-pais" class="pivot-table-wrap ${tableCls}">
        ${buildPivotTableHtml(v.spp_pais, prevTitle, currTitle, "tbl-spp-pais")}
      </div>
    </article>

    <!-- 3. SEGMENTOS -->
    <article class="report-card" id="sec-segmentos">
      <div class="card-header">
        <div>
          <h3>${vt("3. Segmentos de Nuestros Clientes")}</h3>
          <p class="muted">Recuento distinto de Cliente por Tipo de Cliente</p>
        </div>
        <div class="card-actions">${renderTotalPill(v.segmentos, hasPrev, prevTitle, currTitle)}${createSingleExportBtn("sec-segmentos")}${createToggleButton("tbl-segmentos")}</div>
      </div>
      <div class="two-col-charts">
        <div id="chart-segmentos-donut" class="chart-box"></div>
        <div id="chart-segmentos-bar" class="chart-box"></div>
      </div>
      <div id="tbl-segmentos" class="pivot-table-wrap ${tableCls}">
        ${buildPivotTableHtml(v.segmentos, prevTitle, currTitle, "tbl-segmentos")}
      </div>
    </article>

    <!-- 4. TIPO DE CONTRATACION -->
    <article class="report-card" id="sec-contratacion">
      <div class="card-header">
        <div>
          <h3>${vt("4. Tipo de Contratación de Proyectos y Servicios")}</h3>
          <p class="muted">Recuento distinto de Proyecto (SPP) y Esfuerzo Invertido (h) por Tipo de Contratación</p>
        </div>
        <div class="card-actions">${renderTotalPill(v.tipo_contratacion, hasPrev, prevTitle, currTitle)}${renderEsfuerzoTotalPill(v.tipo_contratacion.esfuerzo, hasPrev, prevTitle, currTitle)}${createSingleExportBtn("sec-contratacion")}${createToggleButton("tbl-contratacion")}</div>
      </div>
      <div class="two-col-charts">
        <div id="chart-contratacion-pie" class="chart-box"></div>
        <div id="chart-contratacion-bar" class="chart-box"></div>
      </div>
      <div class="subsection-divider">
        <div class="subsection-header">
          <h4>Esfuerzo Invertido (h) por Tipo de Contratación</h4>
          ${renderEsfuerzoTotalPill(v.tipo_contratacion.esfuerzo, hasPrev, prevTitle, currTitle)}
        </div>
        <div class="two-col-charts">
          <div id="chart-contratacion-esfuerzo-pie" class="chart-box"></div>
          <div id="chart-contratacion-esfuerzo-bar" class="chart-box"></div>
        </div>
      </div>
      <div id="tbl-contratacion" class="pivot-table-wrap ${tableCls}">
        ${buildContratacionTableHtml(v.tipo_contratacion, prevTitle, currTitle, "tbl-contratacion")}
      </div>
    </article>

    <!-- 5. ESFUERZO INVERTIDO POR PERIODO -->
    <article class="report-card" id="sec-esfuerzo-invertido">
      ${buildEsfuerzoInvertidoShell(v.esfuerzo_invertido, prevTitle, currTitle, tableCls, vt)}
    </article>

    <!-- 6. CATEGORIAS -->
    <article class="report-card" id="sec-categorias">
      <div class="card-header">
        <div>
          <h3>${vt("6. Distribución de Categorías de Servicios por Clientes")}</h3>
          <p class="muted">Recuento distinto de Categoría por Cliente</p>
        </div>
        <div class="card-actions">${renderTotalPill(v.categorias, hasPrev, prevTitle, currTitle)}${createSingleExportBtn("sec-categorias")}${createToggleButton("tbl-categorias")}</div>
      </div>
      <div id="chart-categorias" class="chart-box tall"></div>
      <div id="tbl-categorias" class="pivot-table-wrap ${tableCls}">
        ${buildPivotTableHtml(v.categorias, prevTitle, currTitle, "tbl-categorias")}
      </div>
    </article>

    <!-- 7. CLIENTES -->
    <article class="report-card" id="sec-clientes">
      <div class="card-header">
        <div>
          <h3>${vt("7. Distribución de Clientes por Categorías de Servicios")}</h3>
          <p class="muted">Recuento distinto de Cliente por Categoría</p>
        </div>
        <div class="card-actions">${renderTotalPill(v.clientes, hasPrev, prevTitle, currTitle)}${createSingleExportBtn("sec-clientes")}${createToggleButton("tbl-clientes")}</div>
      </div>
      <div id="chart-clientes" class="chart-box tall"></div>
      <div id="tbl-clientes" class="pivot-table-wrap ${tableCls}">
        ${buildPivotTableHtml(v.clientes, prevTitle, currTitle, "tbl-clientes")}
      </div>
    </article>

    <!-- 8. SPP CATEGORIAS -->
    <article class="report-card" id="sec-spp-categorias">
      <div class="card-header">
        <div>
          <h3>${vt("8. Distribución de Proyectos y Servicios por Categorías (SPP CATEGORÍAS)")}</h3>
          <p class="muted">Comparativa separada por Tipo de trabajo: Proyecto y Servicio</p>
        </div>
        <div class="card-actions">${createSingleExportBtn("sec-spp-categorias")}</div>
      </div>
      <div class="two-col-charts">
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Proyectos por Categoría</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.spp_categorias.proyectos, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-spp-cat-proy")}
            </div>
          </div>
          <div id="chart-spp-cat-proy" class="chart-box"></div>
          <div id="tbl-spp-cat-proy" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.spp_categorias.proyectos, prevTitle, currTitle, "tbl-spp-cat-proy")}
          </div>
        </div>
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Servicios por Categoría</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.spp_categorias.servicios, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-spp-cat-serv")}
            </div>
          </div>
          <div id="chart-spp-cat-serv" class="chart-box"></div>
          <div id="tbl-spp-cat-serv" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.spp_categorias.servicios, prevTitle, currTitle, "tbl-spp-cat-serv")}
          </div>
        </div>
      </div>
    </article>

    <!-- 9. EMBAJADORES -->
    <article class="report-card" id="sec-embajadores">
      <div class="card-header">
        <div>
          <h3>${vt("9. Embajadores de Cuenta")}</h3>
          <p class="muted">Recuento distinto de Proyecto por Embajador (Proyectos y Servicios)</p>
        </div>
        <div class="card-actions">${createSingleExportBtn("sec-embajadores")}</div>
      </div>
      <div class="two-col-charts">
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Embajadores · Proyectos</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.embajadores.proyectos, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-emb-proy")}
            </div>
          </div>
          <div id="chart-emb-proy" class="chart-box"></div>
          <div id="tbl-emb-proy" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.embajadores.proyectos, prevTitle, currTitle, "tbl-emb-proy")}
          </div>
        </div>
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Embajadores · Servicios</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.embajadores.servicios, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-emb-serv")}
            </div>
          </div>
          <div id="chart-emb-serv" class="chart-box"></div>
          <div id="tbl-emb-serv" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.embajadores.servicios, prevTitle, currTitle, "tbl-emb-serv")}
          </div>
        </div>
      </div>
    </article>

    <!-- 10. RESPONSABLES FUNCIONALES -->
    <article class="report-card" id="sec-responsables">
      <div class="card-header">
        <div>
          <h3>${vt("10. Responsables Funcionales")}</h3>
          <p class="muted">Recuento distinto de Proyecto por Responsable Funcional</p>
        </div>
        <div class="card-actions">${createSingleExportBtn("sec-responsables")}</div>
      </div>
      <div class="two-col-charts">
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Responsables Funcionales · Proyectos</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.responsables_funcionales.proyectos, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-resp-proy")}
            </div>
          </div>
          <div id="chart-resp-proy" class="chart-box"></div>
          <div id="tbl-resp-proy" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.responsables_funcionales.proyectos, prevTitle, currTitle, "tbl-resp-proy")}
          </div>
        </div>
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Responsables Funcionales · Servicios</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.responsables_funcionales.servicios, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-resp-serv")}
            </div>
          </div>
          <div id="chart-resp-serv" class="chart-box"></div>
          <div id="tbl-resp-serv" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.responsables_funcionales.servicios, prevTitle, currTitle, "tbl-resp-serv")}
          </div>
        </div>
      </div>
    </article>

    <!-- 11. LIDERES DE PROYECTOS -->
    <article class="report-card" id="sec-lideres">
      <div class="card-header">
        <div>
          <h3>${vt("11. Líderes de Proyectos y Coordinadores de Servicios")}</h3>
          <p class="muted">Recuento distinto de Proyecto por Project Manager</p>
        </div>
        <div class="card-actions">${createSingleExportBtn("sec-lideres")}</div>
      </div>
      <div class="two-col-charts">
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Líderes de Proyectos</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.lideres_proyectos.proyectos, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-lid-proy")}
            </div>
          </div>
          <div id="chart-lid-proy" class="chart-box"></div>
          <div id="tbl-lid-proy" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.lideres_proyectos.proyectos, prevTitle, currTitle, "tbl-lid-proy")}
          </div>
        </div>
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Coordinadores y Consultores de Servicios</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.lideres_proyectos.servicios, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-lid-serv")}
            </div>
          </div>
          <div id="chart-lid-serv" class="chart-box"></div>
          <div id="tbl-lid-serv" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.lideres_proyectos.servicios, prevTitle, currTitle, "tbl-lid-serv")}
          </div>
        </div>
      </div>
    </article>

    <!-- 12. VALOR AGREGADO -->
    <article class="report-card" id="sec-valor-agregado">
      <div class="card-header">
        <div>
          <h3>${vt("12. Valor Agregado (CSM y Accountability Management)")}</h3>
          <p class="muted">Detección automática de columnas AC / CSM entre cortes (${v.valor_agregado.specialists.length} especialistas)</p>
        </div>
        <div class="card-actions">
          ${createSingleExportBtn("sec-valor-agregado")}
          <button class="btn btn-secondary btn-sm btn-toggle-table" data-table="tbl-va-matriz">
            ${state.allTablesVisible ? "📊 Ocultar matriz de proyectos" : "🧩 Ver matriz por proyecto"}
          </button>
        </div>
      </div>
      <div class="two-col-charts">
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>CSM y AC · Proyectos</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.valor_agregado.proyectos, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-va-proy")}
            </div>
          </div>
          <div id="chart-va-proy" class="chart-box"></div>
          <div id="tbl-va-proy" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.valor_agregado.proyectos, prevTitle, currTitle, "tbl-va-proy")}
          </div>
        </div>
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>CSM y AC · Servicios</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.valor_agregado.servicios, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-va-serv")}
            </div>
          </div>
          <div id="chart-va-serv" class="chart-box"></div>
          <div id="tbl-va-serv" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.valor_agregado.servicios, prevTitle, currTitle, "tbl-va-serv")}
          </div>
        </div>
      </div>
      <div id="tbl-va-matriz" class="pivot-table-wrap ${tableCls}">
        ${buildValorAgregadoMatrix(v.valor_agregado, currTitle)}
      </div>
    </article>

    <!-- 13. ESTADO GENERAL -->
    <article class="report-card" id="sec-estado-general">
      <div class="card-header">
        <div>
          <h3>${vt("13. Estado General y Estado de Inversión")}</h3>
          <p class="muted">Comparativa de semáforos y distribución general por Estado</p>
        </div>
        <div class="card-actions">${createSingleExportBtn("sec-estado-general")}</div>
      </div>
      <div class="two-col-charts">
        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Estado General · ${hasPrev ? `${prevTitle} vs ` : ""}${currTitle}</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.estado_general.cumplimiento, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-estado-gen")}
            </div>
          </div>
          <div class="two-col-charts">
            <div id="chart-eg-prev" class="chart-box"></div>
            <div id="chart-eg-curr" class="chart-box"></div>
          </div>
          <div id="tbl-estado-gen" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.estado_general.cumplimiento, prevTitle, currTitle, "tbl-estado-gen")}
          </div>
        </div>

        <div class="sub-panel">
          <div class="sub-panel-header">
            <h4>Distribución por Estado (Todos los registros)</h4>
            <div class="sub-panel-actions">
              ${renderTotalPill(v.estado_general.estados_inversion, hasPrev, prevTitle, currTitle)}
              ${createToggleButton("tbl-estado-inv")}
            </div>
          </div>
          <div id="chart-estado-inv" class="chart-box"></div>
          <div id="tbl-estado-inv" class="pivot-table-wrap ${tableCls}">
            ${buildPivotTableHtml(v.estado_general.estados_inversion, prevTitle, currTitle, "tbl-estado-inv")}
          </div>
        </div>
      </div>
    </article>

    <div id="sec-estado-general-detalle-wrap" class="detail-standalone-wrap">
      ${buildEstadoGeneralDetailBlock(v.estado_general.detalle || {}, prevTitle, currTitle)}
    </div>
  `;

  // Wire toggle buttons
  container.querySelectorAll(".btn-toggle-table").forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = document.getElementById(btn.dataset.table);
      const isHidden = target.classList.toggle("hidden");
      if (btn.dataset.table === "tbl-va-matriz") {
        btn.textContent = isHidden ? "🧩 Ver matriz por proyecto" : "📊 Ocultar matriz de proyectos";
      } else {
        btn.textContent = isHidden ? "📋 Mostrar tabla" : "📊 Ocultar tabla";
      }
    });
  });

  // Wire per-card quick PPT export buttons
  container.querySelectorAll(".btn-export-single").forEach((btn) => {
    btn.addEventListener("click", () => {
      exportViewsToPpt([btn.dataset.sec], {
        includeCover: false,
        includeTables: false,
        triggerBtn: btn,
      });
    });
  });

  // Wire pivot table row clicks for cross-filtering
  Object.keys(TABLE_CROSSFILTER_META).forEach((tblId) => wirePivotTableClicks(tblId));

  // Wire Estado General detail filter pills
  wireEstadoGeneralDetailFilters();

  // Wire Esfuerzo Invertido (Vista 19) controls and render charts/table
  wireEsfuerzoInvertidoControls();

  // Render Plotly charts (with drill-down table target)
  renderMapChart("chart-pais-map", v.pais, `Clientes por País (${currTitle})`, "tbl-pais");
  renderCompareBar("chart-pais-bar", v.pais, prevTitle, currTitle, hasPrev, true, "tbl-pais");

  renderMapChart("chart-spp-pais-map", v.spp_pais, `Proyectos/Servicios por País (${currTitle})`, "tbl-spp-pais");
  renderCompareBar("chart-spp-pais-bar", v.spp_pais, prevTitle, currTitle, hasPrev, true, "tbl-spp-pais");

  renderPieChart("chart-segmentos-donut", v.segmentos, `Segmentos (${currTitle})`, true, "tbl-segmentos");
  renderCompareBar("chart-segmentos-bar", v.segmentos, prevTitle, currTitle, hasPrev, true, "tbl-segmentos");

  renderPieChart("chart-contratacion-pie", v.tipo_contratacion, `Contratación SPP (${currTitle})`, false, "tbl-contratacion");
  renderCompareBar("chart-contratacion-bar", v.tipo_contratacion, prevTitle, currTitle, hasPrev, false, "tbl-contratacion");

  if (v.tipo_contratacion.esfuerzo) {
    renderPieChart("chart-contratacion-esfuerzo-pie", v.tipo_contratacion.esfuerzo, `Esfuerzo Invertido (${currTitle})`, true, "tbl-contratacion", { isHours: true });
    renderCompareBar("chart-contratacion-esfuerzo-bar", v.tipo_contratacion.esfuerzo, prevTitle, currTitle, hasPrev, false, "tbl-contratacion", { isHours: true });
  }

  renderCompareBar("chart-categorias", v.categorias, prevTitle, currTitle, hasPrev, true, "tbl-categorias");
  renderCompareBar("chart-clientes", v.clientes, prevTitle, currTitle, hasPrev, true, "tbl-clientes");

  renderCompareBar("chart-spp-cat-proy", v.spp_categorias.proyectos, prevTitle, currTitle, hasPrev, true, "tbl-spp-cat-proy");
  renderCompareBar("chart-spp-cat-serv", v.spp_categorias.servicios, prevTitle, currTitle, hasPrev, true, "tbl-spp-cat-serv");

  renderCompareBar("chart-emb-proy", v.embajadores.proyectos, prevTitle, currTitle, hasPrev, true, "tbl-emb-proy");
  renderCompareBar("chart-emb-serv", v.embajadores.servicios, prevTitle, currTitle, hasPrev, true, "tbl-emb-serv");

  renderCompareBar("chart-resp-proy", v.responsables_funcionales.proyectos, prevTitle, currTitle, hasPrev, false, "tbl-resp-proy");
  renderCompareBar("chart-resp-serv", v.responsables_funcionales.servicios, prevTitle, currTitle, hasPrev, false, "tbl-resp-serv");

  renderCompareBar("chart-lid-proy", v.lideres_proyectos.proyectos, prevTitle, currTitle, hasPrev, true, "tbl-lid-proy");
  renderCompareBar("chart-lid-serv", v.lideres_proyectos.servicios, prevTitle, currTitle, hasPrev, true, "tbl-lid-serv");

  renderCompareBar("chart-va-proy", v.valor_agregado.proyectos, prevTitle, currTitle, hasPrev, true, "tbl-va-proy");
  renderCompareBar("chart-va-serv", v.valor_agregado.servicios, prevTitle, currTitle, hasPrev, true, "tbl-va-serv");

  renderEstadoGeneralPies(v.estado_general.cumplimiento, prevTitle, currTitle, hasPrev, "tbl-estado-gen");
  renderCompareBar("chart-estado-inv", v.estado_general.estados_inversion, prevTitle, currTitle, hasPrev, false, "tbl-estado-inv");

  renderEsfuerzoInvertidoBody();

  applySectionFilter();
}

function getEsfuerzoSubtitle(esf, prevTitle, currTitle) {
  const info = (esf && esf.periodo_info) || {};
  const modeLabel = info.mode_label || "Personalizada";
  if (!esf || !esf.has_prev) {
    return `Esfuerzo Invertido acumulado (${currTitle}) · Granularidad: ${modeLabel} · Selecciona un Periodo Anterior para medir el incremento`;
  }
  const daysTag = info.dias_entre_cortes != null ? ` (${info.dias_entre_cortes} días)` : "";
  return `Incremento de Esfuerzo Invertido entre ${prevTitle} y ${currTitle} · Granularidad: ${modeLabel}${daysTag} · Proyectos vs Servicios`;
}

function buildEsfuerzoInvertidoShell(esf, prevTitle, currTitle, tableCls, vt) {
  const safeEsf = esf || {};
  const proy = safeEsf.proyectos || { total_count: 0, con_incremento_count: 0, total_delta_horas: 0 };
  const serv = safeEsf.servicios || { total_count: 0, con_incremento_count: 0, total_delta_horas: 0 };
  const newTotal = (safeEsf.sin_base_previa && safeEsf.sin_base_previa.total) || 0;
  const hasPrev = Boolean(safeEsf.has_prev);
  const totalDelta = (proy.total_delta_horas || 0) + (serv.total_delta_horas || 0);
  const totalItems = (proy.total_count || 0) + (serv.total_count || 0);
  const totalInc = (proy.con_incremento_count || 0) + (serv.con_incremento_count || 0);

  const pillText = hasPrev
    ? `<span class="chart-total-pill" title="Incremento neto de Esfuerzo Invertido">Proy: <strong>${formatSignedHours(proy.total_delta_horas)}</strong> · Serv: <strong>${formatSignedHours(serv.total_delta_horas)}</strong> (Total: ${formatSignedHours(totalDelta)})</span>`
    : `<span class="chart-total-pill">Acumulado: <strong>${formatHours(totalDelta)}</strong></span>`;

  const noticeHtml = hasPrev
    ? ""
    : `<div class="esfuerzo-notice">ℹ️ Estás viendo un único corte (<strong>Sin anterior</strong>). Selecciona un <strong>Periodo Anterior</strong> arriba para calcular el incremento de <strong>Esfuerzo Invertido</strong> y separar los ingresos nuevos sin base previa.</div>`;

  return `
    <div class="card-header">
      <div>
        <h3>${vt("5. Esfuerzo Invertido por Periodo")}</h3>
        <p class="muted">${escapeHtml(getEsfuerzoSubtitle(safeEsf, prevTitle, currTitle))}</p>
      </div>
      <div class="card-actions">${pillText}${createSingleExportBtn("sec-esfuerzo-invertido")}${createToggleButton("tbl-esfuerzo-invertido")}</div>
    </div>
    ${noticeHtml}
    <div class="esfuerzo-toolbar">
      <div class="esfuerzo-mode-pills" id="esfuerzo-mode-pills" role="group" aria-label="Modo de visualización de barras">
        <button type="button" class="esfuerzo-mode-btn ${state.esfuerzoChartMode === "top10" ? "active" : ""}" data-esf-mode="top10">Top 10</button>
        <button type="button" class="esfuerzo-mode-btn ${state.esfuerzoChartMode === "inc" ? "active" : ""}" data-esf-mode="inc">Con incremento (${totalInc})</button>
        <button type="button" class="esfuerzo-mode-btn ${state.esfuerzoChartMode === "all" ? "active" : ""}" data-esf-mode="all">Todos (${totalItems})</button>
      </div>
      <div class="esfuerzo-search-wrap">
        <input type="search" id="esfuerzo-search-input" class="esfuerzo-search-input" placeholder="Buscar proyecto, cliente o contratación..." value="${escapeHtml(state.esfuerzoSearch || "")}" />
      </div>
    </div>
    <div class="two-col-charts">
      <div class="sub-panel">
        <div class="sub-panel-header">
          <h4>Proyectos · ${hasPrev ? "Δ Esfuerzo Invertido" : "Esfuerzo Acumulado"}</h4>
          <div class="sub-panel-actions" id="esfuerzo-proy-pills"></div>
        </div>
        <div id="esfuerzo-proy-summary" class="esfuerzo-summary-strip"></div>
        <div class="esfuerzo-chart-scroll">
          <div id="chart-esfuerzo-proy" class="chart-box"></div>
        </div>
      </div>
      <div class="sub-panel">
        <div class="sub-panel-header">
          <h4>Servicios · ${hasPrev ? "Δ Esfuerzo Invertido" : "Esfuerzo Acumulado"}</h4>
          <div class="sub-panel-actions" id="esfuerzo-serv-pills"></div>
        </div>
        <div id="esfuerzo-serv-summary" class="esfuerzo-summary-strip"></div>
        <div class="esfuerzo-chart-scroll">
          <div id="chart-esfuerzo-serv" class="chart-box"></div>
        </div>
      </div>
    </div>
    <div id="esfuerzo-sin-base-wrap" class="${hasPrev && newTotal > 0 ? "" : "hidden"}"></div>
    <div id="tbl-esfuerzo-invertido" class="pivot-table-wrap ${tableCls}"></div>
  `;
}

function getFilteredEsfuerzoGroupItems(items, searchNorm) {
  let list = items || [];
  if (searchNorm) {
    list = list.filter((r) =>
      normalizeSearchText(r.proyecto).includes(searchNorm) ||
      normalizeSearchText(r.cliente).includes(searchNorm) ||
      normalizeSearchText(r.tipo_contratacion).includes(searchNorm) ||
      normalizeSearchText(r.project_manager).includes(searchNorm)
    );
  }
  return list;
}

function sliceEsfuerzoItemsForChart(items, mode, hasPrev) {
  if (!hasPrev) {
    if (mode === "top10") return items.slice(0, 10);
    return items;
  }
  if (mode === "top10") {
    const pos = items.filter((r) => r.delta_horas > 0);
    return (pos.length ? pos : items).slice(0, 10);
  }
  if (mode === "inc") {
    return items.filter((r) => r.delta_horas > 0);
  }
  return items;
}

function formatEsfuerzoRestante(r) {
  if (!r || !(r.presupuesto > 0) || r.horas_restantes == null) {
    return { text: "—", barSuffix: "", state: "none" };
  }
  if (r.horas_restantes < 0) {
    const exc = formatHours(Math.abs(r.horas_restantes));
    return { text: `${exc} > Presupuesto`, barSuffix: `${exc} > Presupuesto`, state: "excedida" };
  }
  if (r.horas_restantes === 0) {
    return { text: "0 h restantes", barSuffix: "0 h restantes", state: "excedida" };
  }
  const rest = formatHours(r.horas_restantes);
  const near =
    (r.pct_presupuesto != null && r.pct_presupuesto >= 85) ||
    (r.periodos_restantes != null && r.periodos_restantes <= 2.5);
  return {
    text: `${rest} restantes`,
    barSuffix: `${rest} restantes`,
    state: near ? "cerca" : "normal",
  };
}

function renderEsfuerzoBarChart(elId, items, groupLabel, esf) {
  const el = document.getElementById(elId);
  if (!el) return;
  const hasPrev = Boolean(esf && esf.has_prev);
  const info = (esf && esf.periodo_info) || {};
  const diasTxt = info.dias_entre_cortes != null ? ` (${info.dias_entre_cortes} días)` : "";

  if (!items.length) {
    el.style.minHeight = "180px";
    el.innerHTML = `<p class="muted" style="padding:24px 12px;">Sin ${groupLabel.toLowerCase()} que mostrar con el filtro actual.</p>`;
    return;
  }

  const ordered = [...items].reverse();
  const labels = ordered.map((r) => {
    const dupClients = items.filter((x) => x.proyecto === r.proyecto).length > 1;
    return dupClients && r.cliente ? `${r.proyecto} (${r.cliente})` : r.proyecto;
  });
  const vals = ordered.map((r) => (hasPrev ? r.delta_horas : r.horas_curr));
  const maxVal = Math.max(0, ...vals);
  const minVal = Math.min(0, ...vals);

  const colors = ordered.map((r) => {
    const v = hasPrev ? r.delta_horas : r.horas_curr;
    if (v <= 0) return "#94A3B8";
    const rest = formatEsfuerzoRestante(r);
    if (rest.state === "excedida") return "#C81E6E";
    if (rest.state === "cerca") return "#D97706";
    if (r.en_top_10 && r.pct_del_incremento >= 10) return "#05549D";
    return "#0E7490";
  });

  const texts = ordered.map((r) => {
    if (!hasPrev) return formatHours(r.horas_curr);
    const base = formatSignedHours(r.delta_horas);
    if (r.delta_horas > 0) {
      const rest = formatEsfuerzoRestante(r);
      if (rest.state === "excedida" || rest.state === "cerca") {
        return `${base} · ${rest.barSuffix}`;
      }
    }
    return base;
  });

  const hoverTexts = ordered.map((r) => {
    const lines = [
      `<b>${escapeHtml(r.proyecto)}</b>`,
      `Cliente: ${escapeHtml(r.cliente || "—")}`,
      `Contratación: ${escapeHtml(r.tipo_contratacion || "—")}`,
    ];
    if (hasPrev) {
      lines.push(`Anterior: ${formatHours(r.horas_prev)} → Actual: ${formatHours(r.horas_curr)}`);
      lines.push(`<b>Δ Periodo: ${formatSignedHours(r.delta_horas)}</b> (${r.pct_del_incremento}% del incremento)`);
    } else {
      lines.push(`<b>Esfuerzo Invertido: ${formatHours(r.horas_curr)}</b>`);
    }
    if (r.presupuesto > 0) {
      const rest = formatEsfuerzoRestante(r);
      lines.push(`Presupuesto: ${formatHours(r.presupuesto)} (${r.pct_presupuesto}% consumido)`);
      lines.push(`Estimado restante: ${rest.text}`);
    }
    return lines.join("<br>");
  });

  const dynHeight = Math.max(300, ordered.length * 30 + 88);
  el.style.minHeight = `${dynHeight}px`;

  const xAxisTitle = hasPrev
    ? `Δ Esfuerzo Invertido (h) · ${info.mode_label || ""}${diasTxt}`
    : "Esfuerzo Invertido Acumulado (h)";

  Plotly.newPlot(
    elId,
    [
      {
        type: "bar",
        orientation: "h",
        y: labels,
        x: vals,
        text: texts,
        textposition: "outside",
        hovertext: hoverTexts,
        hoverinfo: "text",
        cliponaxis: false,
        marker: { color: colors },
      },
    ],
    {
      height: dynHeight,
      margin: { l: 225, r: 95, t: 18, b: 44 },
      showlegend: false,
      paper_bgcolor: "rgba(0,0,0,0)",
      plot_bgcolor: "rgba(0,0,0,0)",
      font: { family: "Open Sans, Arial, sans-serif", size: 11.5, color: "#373A36" },
      xaxis: {
        title: xAxisTitle,
        automargin: true,
        zeroline: true,
        zerolinecolor: "#CBD5E1",
        range: [
          minVal < 0 ? minVal * 1.15 : 0,
          maxVal > 0 ? maxVal * 1.24 : 10,
        ],
      },
      yaxis: {
        automargin: true,
        ticks: "outside",
        ticklen: 8,
        tickcolor: "rgba(0,0,0,0)",
      },
    },
    PLOT_CFG
  );
}

function buildEsfuerzoSinBaseHtml(sinBase, prevTitle, searchNorm) {
  if (!sinBase) return "";
  const allNew = [
    ...(sinBase.proyectos || []).map((r) => ({ ...r, _tipo: "Proyecto" })),
    ...(sinBase.servicios || []).map((r) => ({ ...r, _tipo: "Servicio" })),
  ];
  const filtered = getFilteredEsfuerzoGroupItems(allNew, searchNorm);
  if (!filtered.length) return "";

  return `
    <div class="esfuerzo-new-box">
      <div class="esfuerzo-new-header">
        <h4>🆕 Ingresos nuevos / sin base previa en ${escapeHtml(prevTitle)} (${filtered.length})</h4>
        <span class="muted" style="font-size:12px;">Separados del ranking de incremento para no distorsionar el ritmo del periodo con horas acumuladas previas</span>
      </div>
      <div class="pivot-table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th>Tipo</th>
              <th>Proyecto / Servicio</th>
              <th>Cliente</th>
              <th>Contratación</th>
              <th>Motivo</th>
              <th class="num">Esfuerzo Ref. Prev. (h)</th>
              <th class="num">Esfuerzo Actual (h)</th>
              <th class="num">Presupuesto (h)</th>
            </tr>
          </thead>
          <tbody>
            ${filtered
              .map((r) => {
                const badgeCls = r._tipo === "Proyecto" ? "is-proy" : "is-serv";
                return `
                  <tr>
                    <td><span class="tipo-badge ${badgeCls}">${escapeHtml(r._tipo)}</span></td>
                    <td><strong>${escapeHtml(r.proyecto)}</strong></td>
                    <td>${escapeHtml(r.cliente || "—")}</td>
                    <td>${escapeHtml(r.tipo_contratacion || "—")}</td>
                    <td>${escapeHtml(r.motivo || "Nuevo en el corte")}</td>
                    <td class="num">${r.horas_prev_ref > 0 ? formatHours(r.horas_prev_ref) : "—"}</td>
                    <td class="num"><strong>${formatHours(r.horas_curr)}</strong></td>
                    <td class="num">${r.presupuesto > 0 ? formatHours(r.presupuesto) : "—"}</td>
                  </tr>
                `;
              })
              .join("")}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function buildEsfuerzoDetailTableHtml(esf, prevTitle, currTitle, searchNorm) {
  const hasPrev = Boolean(esf && esf.has_prev);
  const proyItems = ((esf && esf.proyectos && esf.proyectos.items) || []).map((r) => ({ ...r, _tipo: "Proyecto" }));
  const servItems = ((esf && esf.servicios && esf.servicios.items) || []).map((r) => ({ ...r, _tipo: "Servicio" }));
  const combined = getFilteredEsfuerzoGroupItems([...proyItems, ...servItems], searchNorm)
    .sort((a, b) => (b.delta_horas - a.delta_horas) || (b.horas_curr - a.horas_curr) || a.proyecto.localeCompare(b.proyecto));

  const counts = {
    all: combined.length,
    proy: combined.filter((r) => r._tipo === "Proyecto").length,
    serv: combined.filter((r) => r._tipo === "Servicio").length,
    inc: combined.filter((r) => r.delta_horas > 0).length,
    zero: combined.filter((r) => r.delta_horas <= 0).length,
  };

  let visible = combined;
  if (state.esfuerzoTableTab === "proy") visible = combined.filter((r) => r._tipo === "Proyecto");
  else if (state.esfuerzoTableTab === "serv") visible = combined.filter((r) => r._tipo === "Servicio");
  else if (state.esfuerzoTableTab === "inc") visible = combined.filter((r) => r.delta_horas > 0);
  else if (state.esfuerzoTableTab === "zero") visible = combined.filter((r) => r.delta_horas <= 0);

  const tabs = [
    { key: "all", label: `Todos (${counts.all})` },
    { key: "proy", label: `Proyectos (${counts.proy})` },
    { key: "serv", label: `Servicios (${counts.serv})` },
    ...(hasPrev
      ? [
          { key: "inc", label: `Con incremento (${counts.inc})` },
          { key: "zero", label: `Sin incremento (${counts.zero})` },
        ]
      : []),
  ];

  return `
    <div class="subsection-divider">
      <div class="subsection-header">
        <h4>Detalle completo de Esfuerzo Invertido (${visible.length} frentes)</h4>
        <div class="esfuerzo-mode-pills" id="esfuerzo-table-tabs">
          ${tabs
            .map(
              (t) => `<button type="button" class="esfuerzo-mode-btn ${state.esfuerzoTableTab === t.key ? "active" : ""}" data-esf-tab="${t.key}">${escapeHtml(t.label)}</button>`
            )
            .join("")}
        </div>
      </div>
      <table class="data-table">
        <thead>
          <tr>
            <th>Tipo</th>
            <th>Proyecto / Servicio</th>
            <th>Cliente</th>
            <th>Contratación</th>
            ${hasPrev ? `<th class="num">Esfuerzo (${escapeHtml(prevTitle)})</th>` : ""}
            <th class="num">Esfuerzo (${escapeHtml(currTitle)})</th>
            ${hasPrev ? `<th class="num">Δ Esfuerzo (h)</th><th class="num">% del Δ</th>` : ""}
            <th class="num">Presupuesto (h)</th>
            ${hasPrev ? `<th class="num">Estimado restante</th>` : ""}
          </tr>
        </thead>
        <tbody>
          ${
            visible.length
              ? visible
                  .map((r) => {
                    const badgeCls = r._tipo === "Proyecto" ? "is-proy" : "is-serv";
                    const dc = r.delta_horas > 0 ? "delta-pos" : r.delta_horas < 0 ? "delta-neg" : "delta-zero";
                    const rest = formatEsfuerzoRestante(r);
                    const restHtml =
                      rest.state === "excedida"
                        ? `<span class="delta-badge delta-neg">${escapeHtml(rest.text)}</span>`
                        : rest.state === "cerca"
                        ? `<span class="delta-badge" style="background:#fef3c7;color:#92400e;">${escapeHtml(rest.text)}</span>`
                        : escapeHtml(rest.text);
                    return `
                      <tr>
                        <td><span class="tipo-badge ${badgeCls}">${escapeHtml(r._tipo)}</span></td>
                        <td><strong>${escapeHtml(r.proyecto)}</strong></td>
                        <td>${escapeHtml(r.cliente || "—")}</td>
                        <td>${escapeHtml(r.tipo_contratacion || "—")}</td>
                        ${hasPrev ? `<td class="num">${formatHours(r.horas_prev)}</td>` : ""}
                        <td class="num"><strong>${formatHours(r.horas_curr)}</strong></td>
                        ${
                          hasPrev
                            ? `<td class="num"><span class="delta-badge ${dc}">${formatSignedHours(r.delta_horas)}</span></td>
                               <td class="num">${r.delta_horas > 0 ? `${r.pct_del_incremento}%` : "—"}</td>`
                            : ""
                        }
                        <td class="num">${r.presupuesto > 0 ? `${formatHours(r.presupuesto)} (${r.pct_presupuesto}%)` : "—"}</td>
                        ${hasPrev ? `<td class="num">${restHtml}</td>` : ""}
                      </tr>
                    `;
                  })
                  .join("")
              : `<tr><td colspan="${hasPrev ? 10 : 6}" class="muted" style="text-align:center;padding:16px;">Sin registros para este filtro.</td></tr>`
          }
        </tbody>
      </table>
    </div>
  `;
}

function renderEsfuerzoInvertidoBody() {
  const data = state.dashboard;
  if (!data || !data.views || !data.views.esfuerzo_invertido) return;
  const esf = data.views.esfuerzo_invertido;
  const prevTitle = data.prev_period ? data.prev_period.fecha_corte : "Sin anterior";
  const currTitle = data.curr_period ? data.curr_period.fecha_corte : "";
  const hasPrev = Boolean(esf.has_prev);
  const searchNorm = normalizeSearchText(state.esfuerzoSearch);

  const proyGroup = esf.proyectos || { items: [] };
  const servGroup = esf.servicios || { items: [] };
  const proyFiltered = getFilteredEsfuerzoGroupItems(proyGroup.items, searchNorm);
  const servFiltered = getFilteredEsfuerzoGroupItems(servGroup.items, searchNorm);

  const proyChartItems = sliceEsfuerzoItemsForChart(proyFiltered, state.esfuerzoChartMode, hasPrev);
  const servChartItems = sliceEsfuerzoItemsForChart(servFiltered, state.esfuerzoChartMode, hasPrev);

  const renderSummaryChips = (elId, pillId, fullGroup, filteredList, shownList) => {
    const sumEl = document.getElementById(elId);
    const pillEl = document.getElementById(pillId);
    const incCount = filteredList.filter((r) => r.delta_horas > 0).length;
    const zeroCount = filteredList.filter((r) => r.delta_horas <= 0).length;
    const deltaSum = filteredList.reduce((acc, r) => acc + (r.delta_horas || 0), 0);
    if (pillEl) {
      pillEl.innerHTML = hasPrev
        ? `<span class="chart-total-pill"><strong>${formatSignedHours(deltaSum)}</strong> · Mostrando ${shownList.length} de ${filteredList.length}</span>`
        : `<span class="chart-total-pill">Mostrando ${shownList.length} de ${filteredList.length}</span>`;
    }
    if (sumEl) {
      sumEl.innerHTML = hasPrev
        ? `
          <span class="esfuerzo-stat-chip is-burn">Con incremento: ${incCount}</span>
          <span class="esfuerzo-stat-chip">Sin incremento: ${zeroCount}</span>
          <span class="esfuerzo-stat-chip">Base previa total: ${fullGroup.total_count ?? filteredList.length}</span>
        `
        : `<span class="esfuerzo-stat-chip">Frentes con esfuerzo: ${filteredList.filter((r) => r.horas_curr > 0).length}</span>`;
    }
  };

  renderSummaryChips("esfuerzo-proy-summary", "esfuerzo-proy-pills", proyGroup, proyFiltered, proyChartItems);
  renderSummaryChips("esfuerzo-serv-summary", "esfuerzo-serv-pills", servGroup, servFiltered, servChartItems);

  renderEsfuerzoBarChart("chart-esfuerzo-proy", proyChartItems, "Proyectos", esf);
  renderEsfuerzoBarChart("chart-esfuerzo-serv", servChartItems, "Servicios", esf);

  const sinBaseEl = document.getElementById("esfuerzo-sin-base-wrap");
  if (sinBaseEl) {
    const htmlNew = hasPrev ? buildEsfuerzoSinBaseHtml(esf.sin_base_previa, prevTitle, searchNorm) : "";
    sinBaseEl.innerHTML = htmlNew;
    sinBaseEl.classList.toggle("hidden", !htmlNew);
  }

  const tblWrap = document.getElementById("tbl-esfuerzo-invertido");
  if (tblWrap) {
    tblWrap.innerHTML = buildEsfuerzoDetailTableHtml(esf, prevTitle, currTitle, searchNorm);
    tblWrap.querySelectorAll("[data-esf-tab]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.esfuerzoTableTab = btn.dataset.esfTab;
        renderEsfuerzoInvertidoBody();
      });
    });
  }
}

function wireEsfuerzoInvertidoControls() {
  const pillsWrap = document.getElementById("esfuerzo-mode-pills");
  if (pillsWrap) {
    pillsWrap.querySelectorAll("[data-esf-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.esfuerzoChartMode = btn.dataset.esfMode;
        pillsWrap.querySelectorAll("[data-esf-mode]").forEach((b) =>
          b.classList.toggle("active", b.dataset.esfMode === state.esfuerzoChartMode)
        );
        renderEsfuerzoInvertidoBody();
      });
    });
  }
  const searchEl = document.getElementById("esfuerzo-search-input");
  if (searchEl) {
    searchEl.addEventListener("input", () => {
      state.esfuerzoSearch = searchEl.value || "";
      renderEsfuerzoInvertidoBody();
    });
  }
}

function getEstadoGeneralBadgeClass(label) {
  if (label === "En cumplimiento") return "eg-cumplimiento";
  if (label === "En precaución") return "eg-precaucion";
  if (label === "En incumplimiento") return "eg-incumplimiento";
  return "eg-sin-informe";
}

function getCambioBadgeClass(cambio) {
  if (cambio === "mejoro") return "cambio-mejoro";
  if (cambio === "empeoro") return "cambio-empeoro";
  if (cambio === "cambio") return "cambio-otro";
  return "cambio-igual";
}

function getCambioIconMeta(cambio, fallbackLabel = "") {
  if (cambio === "nuevo") return { icon: "➖", title: "Sin semáforo previo en este filtro" };
  if (cambio === "mejoro") return { icon: "↗", title: "Mejoró" };
  if (cambio === "empeoro") return { icon: "↘", title: "Empeoró" };
  if (cambio === "cambio") return { icon: "🚦", title: "Cambió semáforo" };
  if (cambio === "salio") return { icon: "➖", title: "Sin semáforo en corte actual" };
  if (cambio === "sin_cambio") return { icon: "➖", title: "Sin cambio" };
  return { icon: "➖", title: fallbackLabel || "" };
}

const INV_STATE_ICONS = {
  Iniciando: "🚀",
  Planificando: "🗓️",
  Ejecutando: "▶️",
  "En Espera": "⏸️",
  Cerrado: "🏁",
  "No presente": "∅",
};

const INV_STATE_FILTER_ORDER = [
  { key: "Iniciando", icon: "🚀", cls: "eg-state-iniciando", title: "Pasaron o ingresaron a Iniciando" },
  { key: "Planificando", icon: "🗓️", cls: "eg-state-planificando", title: "Pasaron o ingresaron a Planificando" },
  { key: "Ejecutando", icon: "▶️", cls: "eg-state-ejecutando", title: "Pasaron o ingresaron a Ejecutando" },
  { key: "En Espera", icon: "⏸️", cls: "eg-state-espera", title: "Pasaron a En Espera" },
  { key: "Cerrado", icon: "🏁", cls: "eg-state-cerrado", title: "Pasaron o ingresaron a Cerrado" },
  { key: "No presente", icon: "∅", cls: "eg-state-ausente", title: "No presentes en corte actual" },
];

function getInvStateIcon(estado) {
  return INV_STATE_ICONS[estado] || "—";
}

function normalizeSearchText(val) {
  return String(val || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .trim();
}

function renderInformeDaysPill(r) {
  if (r && r.informe_estado === "no_aplica") {
    return `<span class="pulso-days-pill is-sinfecha" title="No aplica seguimiento de informe (31d) para este estado" aria-label="No aplica seguimiento de informe">—</span>`;
  }
  const fechaTxt = r && r.fecha_ultimo_informe ? escapeHtml(r.fecha_ultimo_informe) : "";
  const dias = r && r.dias_ultimo_informe != null ? r.dias_ultimo_informe : null;
  if (r && r.informe_estado === "vencido") {
    const label = dias != null ? `${dias} d` : ">31 d";
    const title = `Último informe: ${fechaTxt}${dias != null ? ` · hace ${dias} días` : ""} (vencido >31d)`;
    return `<span class="pulso-days-pill is-vencido" title="${title}" aria-label="${title}">${label}</span>`;
  }
  if (r && r.informe_estado === "al_dia") {
    const label = dias != null ? `${dias} d` : "≤31 d";
    const title = `Último informe: ${fechaTxt}${dias != null ? ` · hace ${dias} días` : ""} (al día ≤31d)`;
    return `<span class="pulso-days-pill is-aldia" title="${title}" aria-label="${title}">${label}</span>`;
  }
  return `<span class="pulso-days-pill is-sinfecha" title="Sin fecha de último informe" aria-label="Sin fecha de último informe">—</span>`;
}

function renderDescAlertPill(r) {
  if (!r || r.desc_general_estado === "no_aplica") {
    return `<span class="pulso-days-pill pulso-chars-pill is-sinfecha" title="No aplica evaluación de descripción (100c) para este estado" aria-label="No aplica evaluación de descripción">—</span>`;
  }
  const chars = r.desc_general_len != null ? r.desc_general_len : 0;
  if (r.desc_general_estado === "imprecisa") {
    const title = `Descripción General imprecisa: ${chars} caracteres (mínimo recomendado: 100)`;
    return `<span class="pulso-days-pill pulso-chars-pill is-imprecisa" title="${title}" aria-label="${title}">${chars} c</span>`;
  }
  const title = `Descripción General clara: ${chars} caracteres (≥100)`;
  return `<span class="pulso-days-pill pulso-chars-pill is-aldia" title="${title}" aria-label="${title}">${chars} c</span>`;
}

function buildInformeEligiblePool(items, transitions = []) {
  const pool = [...(items || [])];
  const seen = new Set(pool.map((r) => r.proyecto));
  (transitions || []).forEach((t) => {
    if (t && t.informe_aplica && !seen.has(t.proyecto)) {
      seen.add(t.proyecto);
      pool.push(t);
    }
  });
  return pool;
}

function renderEstadoGeneralDetailBody() {
  const data = state.dashboard;
  if (!data || !data.views || !data.views.estado_general) return;
  const detalleObj = data.views.estado_general.detalle || {};
  const prevTitle = data.prev_period ? data.prev_period.fecha_corte : "Sin anterior";
  const currTitle = data.curr_period ? data.curr_period.fecha_corte : "";

  const isLegacyArray = Array.isArray(detalleObj);
  const rowsList = isLegacyArray ? detalleObj : detalleObj.items || [];
  const exitedList = isLegacyArray ? [] : detalleObj.salieron || [];
  const transitionsList = isLegacyArray ? [] : detalleObj.transiciones_estado || [];
  const allEstadoItems = isLegacyArray ? [] : detalleObj.all_estado_items || [];
  const hasPrev = !isLegacyArray && Boolean(detalleObj.has_prev);

  const cf = state.egCrossFilter;
  let crossFilteredItems = rowsList;
  let crossFilteredExited = exitedList;
  let crossFilteredTransitions = transitionsList;

  if (cf) {
    let sourcePool;
    if (cf.useAllEstados) {
      if (cf.periodSide === "prev") {
        sourcePool = [...allEstadoItems];
        const seenProj = new Set(sourcePool.map((r) => r.proyecto));
        exitedList.forEach((r) => {
          if (!seenProj.has(r.proyecto)) {
            seenProj.add(r.proyecto);
            sourcePool.push(r);
          }
        });
      } else {
        sourcePool = allEstadoItems;
      }
    } else if (cf.periodSide === "prev") {
      sourcePool = [...rowsList, ...exitedList].filter(
        (r) => r.estado_anterior && r.estado_anterior !== "No presente"
      );
    } else {
      sourcePool = rowsList;
    }
    crossFilteredItems = sourcePool.filter((r) => matchesCrossFilter(r, cf));
    crossFilteredExited = exitedList.filter((r) => matchesCrossFilter(r, cf));
    crossFilteredTransitions = transitionsList.filter((r) => matchesCrossFilter(r, cf));
  }

  const crossBarEl = document.getElementById("eg-cross-filter-bar");
  if (crossBarEl) {
    if (cf) {
      let countSummary = `${crossFilteredItems.length} registros`;
      if (cf.countMode === "clientes") {
        const distinctClients = new Set(crossFilteredItems.map((r) => r.cliente).filter(Boolean)).size;
        countSummary = `${distinctClients} clientes · ${crossFilteredItems.length} SPP`;
      } else if (cf.countMode === "categorias") {
        const distinctCats = new Set(crossFilteredItems.map((r) => r.categoria).filter(Boolean)).size;
        countSummary = `${distinctCats} categorías · ${crossFilteredItems.length} SPP`;
      }
      const sideTag = hasPrev
        ? `<span class="eg-cross-period ${cf.periodSide === "prev" ? "is-prev" : "is-curr"}">${
            cf.periodSide === "prev" ? `Anterior (${escapeHtml(prevTitle)})` : `Actual (${escapeHtml(currTitle)})`
          }</span>`
        : "";
      crossBarEl.classList.remove("hidden");
      crossBarEl.innerHTML = `
        <div class="eg-cross-info">
          <span class="eg-cross-pill">
            <span class="eg-cross-view">${escapeHtml(cf.title)}:</span>
            <strong>${escapeHtml(cf.label)}</strong>
          </span>
          ${sideTag}
          <span class="muted">${escapeHtml(countSummary)}</span>
        </div>
        <button type="button" class="eg-cross-clear" id="eg-cross-clear" title="Quitar filtro de vista">✕ Quitar filtro</button>
      `;
      const crossClearBtn = document.getElementById("eg-cross-clear");
      if (crossClearBtn) {
        crossClearBtn.addEventListener("click", () => {
          state.egCrossFilter = null;
          state.egSelectedPulsoProyecto = null;
          syncActivePivotRowHighlight();
          renderEstadoGeneralDetailBody();
        });
      }
    } else {
      crossBarEl.classList.add("hidden");
      crossBarEl.innerHTML = "";
    }
  }

  const searchNorm = normalizeSearchText(state.egSearch);
  const clearBtn = document.getElementById("eg-search-clear");
  if (clearBtn) {
    clearBtn.classList.toggle("hidden", !searchNorm);
  }

  const matchesSearch = (r) => {
    if (!searchNorm) return true;
    return (
      normalizeSearchText(r.proyecto).includes(searchNorm) ||
      normalizeSearchText(r.pais).includes(searchNorm) ||
      normalizeSearchText(r.pais_iso2).includes(searchNorm) ||
      normalizeSearchText(r.pais_iso3).includes(searchNorm) ||
      normalizeSearchText(r.cliente).includes(searchNorm) ||
      normalizeSearchText(r.segmento).includes(searchNorm) ||
      normalizeSearchText(r.categoria).includes(searchNorm) ||
      normalizeSearchText(r.project_manager).includes(searchNorm) ||
      normalizeSearchText(r.estado_inv_actual).includes(searchNorm) ||
      normalizeSearchText(r.estado_inv_anterior).includes(searchNorm)
    );
  };

  const searchedItems = crossFilteredItems.filter(matchesSearch);
  const searchedExited = crossFilteredExited.filter(matchesSearch);
  const searchedTransitions = crossFilteredTransitions.filter(matchesSearch);

  const counts = {
    "En cumplimiento": 0,
    "En precaución": 0,
    "En incumplimiento": 0,
    "Sin informe de estado": 0,
  };
  const informePool = buildInformeEligiblePool(searchedItems, searchedTransitions);
  let changedCount = 0;
  let informeVencidoCount = 0;
  let informeAlDiaCount = 0;
  let descImprecisaCount = 0;
  let descClaraCount = 0;

  searchedItems.forEach((r) => {
    counts[r.estado_general] = (counts[r.estado_general] || 0) + 1;
    if (r.cambio === "mejoro" || r.cambio === "empeoro" || r.cambio === "cambio") {
      changedCount += 1;
    }
  });

  informePool.forEach((r) => {
    if (r.informe_estado === "vencido") {
      informeVencidoCount += 1;
    } else if (r.informe_estado === "al_dia") {
      informeAlDiaCount += 1;
    }
    if (r.desc_general_estado === "imprecisa") {
      descImprecisaCount += 1;
    } else if (r.desc_general_estado === "clara") {
      descClaraCount += 1;
    }
  });

  const stateTransitionCounts = {};
  searchedTransitions.forEach((r) => {
    const target = r.estado_inv_actual || "";
    stateTransitionCounts[target] = (stateTransitionCounts[target] || 0) + 1;
  });

  let activeFilter = state.egDetailFilter || "__ALL__";
  const isStateFilter = activeFilter.startsWith("__STATE_") && activeFilter.endsWith("__");
  if (!hasPrev && (activeFilter === "__CHANGED__" || isStateFilter)) {
    activeFilter = "__ALL__";
    state.egDetailFilter = "__ALL__";
  }

  let filteredRows;
  let activeStateTarget = null;
  if (activeFilter === "__ALL__") {
    filteredRows = searchedItems;
  } else if (activeFilter === "__CHANGED__") {
    filteredRows = searchedItems.filter((r) => r.cambio === "mejoro" || r.cambio === "empeoro" || r.cambio === "cambio");
  } else if (isStateFilter) {
    activeStateTarget = activeFilter.slice("__STATE_".length, -2);
    filteredRows = searchedTransitions.filter((r) => (r.estado_inv_actual || "") === activeStateTarget);
  } else if (activeFilter === "__INFORME_VENCIDO__") {
    filteredRows = informePool.filter((r) => r.informe_estado === "vencido");
  } else if (activeFilter === "__INFORME_AL_DIA__") {
    filteredRows = informePool.filter((r) => r.informe_estado === "al_dia");
  } else if (activeFilter === "__DESC_IMPRECISA__") {
    filteredRows = informePool.filter((r) => r.desc_general_estado === "imprecisa");
  } else if (activeFilter === "__DESC_CLARA__") {
    filteredRows = informePool.filter((r) => r.desc_general_estado === "clara");
  } else {
    filteredRows = searchedItems.filter((r) => r.estado_general === activeFilter);
  }

  const ballHtml = (cls) => `<span class="pulso-ball ${cls} eg-chip-ball" aria-hidden="true"></span>`;

  const filterButtons = [
    {
      key: "__ALL__",
      html: `Todos: ${searchedItems.length}`,
      title: `Todos: ${searchedItems.length}`,
      cls: "eg-all",
    },
    {
      key: "En cumplimiento",
      html: `${ballHtml("pulso-ball-normal")}<span>: ${counts["En cumplimiento"]}</span>`,
      title: `En cumplimiento: ${counts["En cumplimiento"]}`,
      cls: "eg-cumplimiento",
    },
    {
      key: "En precaución",
      html: `${ballHtml("pulso-ball-medio")}<span>: ${counts["En precaución"]}</span>`,
      title: `En precaución: ${counts["En precaución"]}`,
      cls: "eg-precaucion",
    },
    {
      key: "En incumplimiento",
      html: `${ballHtml("pulso-ball-alto")}<span>: ${counts["En incumplimiento"]}</span>`,
      title: `En incumplimiento: ${counts["En incumplimiento"]}`,
      cls: "eg-incumplimiento",
    },
  ];
  if (counts["Sin informe de estado"] > 0) {
    filterButtons.push({
      key: "Sin informe de estado",
      html: `${ballHtml("pulso-ball-vacio")}<span>: ${counts["Sin informe de estado"]}</span>`,
      title: `Sin informe de estado: ${counts["Sin informe de estado"]}`,
      cls: "eg-sin-informe",
    });
  }
  if (hasPrev) {
    filterButtons.push({
      key: "__CHANGED__",
      html: `🚦: ${changedCount}`,
      title: `Cambios de semáforo: ${changedCount}`,
      cls: "eg-cambio-btn",
    });
    INV_STATE_FILTER_ORDER.forEach((st) => {
      const cnt = stateTransitionCounts[st.key] || 0;
      if (cnt > 0) {
        filterButtons.push({
          key: `__STATE_${st.key}__`,
          html: `${st.icon}: ${cnt}`,
          title: `${st.title}: ${cnt}`,
          cls: `eg-state-btn ${st.cls}`,
        });
      }
    });
  }
  filterButtons.push(
    {
      key: "__INFORME_VENCIDO__",
      html: `⚠️ 31d: ${informeVencidoCount}`,
      title: `Informe vencido (>31 días · Ejecutando y pasos a Cerrado / En Espera): ${informeVencidoCount}`,
      cls: "eg-informe-vencido-btn",
    },
    {
      key: "__INFORME_AL_DIA__",
      html: `📝 31d: ${informeAlDiaCount}`,
      title: `Informe al día (≤31 días · Ejecutando y pasos a Cerrado / En Espera): ${informeAlDiaCount}`,
      cls: "eg-informe-aldia-btn",
    },
    {
      key: "__DESC_IMPRECISA__",
      html: `✍️ Imprecisa: ${descImprecisaCount}`,
      title: `Descripción General imprecisa (<100 caracteres · Ejecutando y pasos a Cerrado / En Espera): ${descImprecisaCount}`,
      cls: "eg-desc-imprecisa-btn",
    },
    {
      key: "__DESC_CLARA__",
      html: `📄 Clara: ${descClaraCount}`,
      title: `Descripción General clara (≥100 caracteres · Ejecutando y pasos a Cerrado / En Espera): ${descClaraCount}`,
      cls: "eg-desc-clara-btn",
    }
  );

  const chipsEl = document.getElementById("eg-chips-wrap");
  if (chipsEl) {
    chipsEl.innerHTML = filterButtons
      .map(
        (b) => `
        <button type="button" class="eg-badge eg-filter-btn ${b.cls} ${activeFilter === b.key ? "active" : ""}" data-eg-filter="${escapeHtml(b.key)}" title="${escapeHtml(b.title)}" aria-label="${escapeHtml(b.title)}">
          ${b.html}
        </button>`
      )
      .join("");

    chipsEl.querySelectorAll(".eg-filter-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const clicked = btn.dataset.egFilter;
        if (clicked === "__ALL__") {
          state.egDetailFilter = "__ALL__";
        } else {
          state.egDetailFilter = state.egDetailFilter === clicked ? "__ALL__" : clicked;
        }
        state.egSelectedPulsoProyecto = null;
        renderEstadoGeneralDetailBody();
      });
    });
  }

  const getStatusBallMeta = (val) => {
    if (!val || val === "No presente") {
      return { cls: "pulso-ball-ausente", label: val || "No presente" };
    }
    if (val === "En cumplimiento") {
      return { cls: "pulso-ball-normal", label: val };
    }
    if (val === "En precaución") {
      return { cls: "pulso-ball-medio", label: val };
    }
    if (val === "En incumplimiento") {
      return { cls: "pulso-ball-alto", label: val };
    }
    return { cls: "pulso-ball-vacio", label: val };
  };

  const renderStatusBall = (val) => {
    const meta = getStatusBallMeta(val);
    return `<span class="pulso-ball ${meta.cls}" title="${escapeHtml(meta.label)}" aria-label="${escapeHtml(meta.label)}"></span>`;
  };

  const titleEl = document.getElementById("eg-detail-title");
  if (titleEl) {
    if (activeStateTarget !== null) {
      titleEl.textContent =
        activeStateTarget === "No presente"
          ? `Registros no presentes en corte actual · ${prevTitle} → ${currTitle} (${filteredRows.length})`
          : `Cambios hacia estado ${activeStateTarget} · ${prevTitle} → ${currTitle} (${filteredRows.length})`;
    } else if (cf) {
      titleEl.textContent = `Detalle filtrado · ${cf.label} (${filteredRows.length} de ${crossFilteredItems.length})`;
    } else {
      titleEl.textContent = `Detalle completo por Estado General · ${hasPrev ? `${prevTitle} vs ` : ""}${currTitle} (${filteredRows.length} de ${rowsList.length})`;
    }
  }

  const theadEl = document.getElementById("eg-detail-thead");
  if (theadEl) {
    theadEl.innerHTML = hasPrev
      ? `
        <tr>
          <th class="num">#</th>
          <th class="center">Anterior<span class="th-subdate">${escapeHtml(prevTitle)}</span></th>
          <th class="center">Actual<span class="th-subdate">${escapeHtml(currTitle)}</span></th>
          <th class="center">Cambio</th>
          <th class="center">Estado</th>
          <th class="center">País</th>
          <th>Cliente</th>
          <th>Segmento</th>
          <th>Proyecto / Servicio</th>
          <th>Tipo</th>
          <th>Categoría</th>
          <th>Líder / PL</th>
          <th class="center">Pulso de valor</th>
        </tr>`
      : `
        <tr>
          <th class="num">#</th>
          <th class="center">Estado General</th>
          <th class="center">Estado</th>
          <th class="center">País</th>
          <th>Cliente</th>
          <th>Segmento</th>
          <th>Proyecto / Servicio</th>
          <th>Tipo</th>
          <th>Categoría</th>
          <th>Líder / PL</th>
          <th class="center">Pulso de valor</th>
        </tr>`;
  }

  const renderInvStateBadge = (r) => {
    const curr = r.estado_inv_actual || "";
    const prev = r.estado_inv_anterior || "";
    const currIcon = getInvStateIcon(curr);
    if (hasPrev && prev && curr && prev !== curr) {
      const prevIcon = getInvStateIcon(prev);
      const label = `${prev} → ${curr}`;
      return `<span class="eg-state-pill eg-state-changed" title="${escapeHtml(label)}" aria-label="${escapeHtml(label)}">${prevIcon} → ${currIcon}</span>`;
    }
    const label = curr || "Sin estado";
    return `<span class="eg-state-pill" title="${escapeHtml(label)}" aria-label="${escapeHtml(label)}">${currIcon}</span>`;
  };

  const renderCountryBadge = (r) => {
    const code = r.pais_iso2 || r.pais_iso3 || "—";
    const full = r.pais || "Sin país";
    return `<span class="eg-country-pill" title="${escapeHtml(full)}" aria-label="${escapeHtml(full)}">${escapeHtml(code)}</span>`;
  };

  const colCount = hasPrev ? 13 : 11;
  const tbodyEl = document.getElementById("eg-detail-tbody");
  if (tbodyEl) {
    tbodyEl.innerHTML = filteredRows.length
      ? filteredRows
          .map((r, idx) => {
            const isSelected = state.egSelectedPulsoProyecto === r.proyecto;
            const rowCls = isSelected ? "row-pulso-active" : "";
            const pulsoBtn = `<div class="pulso-cell-wrap">${renderInformeDaysPill(r)}${renderDescAlertPill(r)}<button type="button" class="btn btn-secondary btn-xs btn-ver-pulso ${isSelected ? "active-pulso" : ""}" data-proyecto="${escapeHtml(r.proyecto)}">Ver informe</button></div>`;
            if (hasPrev) {
              const cm = getCambioIconMeta(r.cambio, r.cambio_label);
              return `
                <tr class="${rowCls}">
                  <td class="num">${idx + 1}</td>
                  <td class="center">${renderStatusBall(r.estado_anterior)}</td>
                  <td class="center">${renderStatusBall(r.estado_general)}</td>
                  <td class="center"><span class="eg-badge eg-cambio-icon ${getCambioBadgeClass(r.cambio)}" title="${escapeHtml(cm.title)}" aria-label="${escapeHtml(cm.title)}">${cm.icon}</span></td>
                  <td class="center">${renderInvStateBadge(r)}</td>
                  <td class="center">${renderCountryBadge(r)}</td>
                  <td class="wrap-cell">${escapeHtml(r.cliente || "—")}</td>
                  <td class="wrap-cell">${escapeHtml(r.segmento || "—")}</td>
                  <td class="wrap-cell wrap-proj"><strong>${escapeHtml(r.proyecto)}</strong></td>
                  <td>${escapeHtml(r.tipo_trabajo || "—")}</td>
                  <td class="wrap-cell">${escapeHtml(r.categoria || "—")}</td>
                  <td class="wrap-cell">${escapeHtml(r.project_manager || "—")}</td>
                  <td class="center">${pulsoBtn}</td>
                </tr>`;
            }
            return `
              <tr class="${rowCls}">
                <td class="num">${idx + 1}</td>
                <td class="center">${renderStatusBall(r.estado_general)}</td>
                <td class="center">${renderInvStateBadge(r)}</td>
                <td class="center">${renderCountryBadge(r)}</td>
                <td class="wrap-cell">${escapeHtml(r.cliente || "—")}</td>
                <td class="wrap-cell">${escapeHtml(r.segmento || "—")}</td>
                <td class="wrap-cell wrap-proj"><strong>${escapeHtml(r.proyecto)}</strong></td>
                <td>${escapeHtml(r.tipo_trabajo || "—")}</td>
                <td class="wrap-cell">${escapeHtml(r.categoria || "—")}</td>
                <td class="wrap-cell">${escapeHtml(r.project_manager || "—")}</td>
                <td class="center">${pulsoBtn}</td>
              </tr>`;
          })
          .join("")
      : `<tr><td colspan="${colCount}" class="muted" style="text-align:center; padding:18px;">Sin registros para este filtro.</td></tr>`;

    tbodyEl.querySelectorAll(".btn-ver-pulso").forEach((btn) => {
      btn.addEventListener("click", () => {
        const proj = btn.dataset.proyecto;
        const willOpen = state.egSelectedPulsoProyecto !== proj;
        state.egSelectedPulsoProyecto = willOpen ? proj : null;
        renderEstadoGeneralDetailBody();
        if (willOpen) {
          const panel = document.getElementById("pulso-valor-panel");
          if (panel) panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
        }
      });
    });
  }

  const allPulsoLookup = [...rowsList];
  const seenPulsoProj = new Set(allPulsoLookup.map((r) => r.proyecto));
  [...transitionsList, ...exitedList, ...allEstadoItems].forEach((r) => {
    if (!seenPulsoProj.has(r.proyecto)) {
      seenPulsoProj.add(r.proyecto);
      allPulsoLookup.push(r);
    }
  });
  renderPulsoValorPanel(allPulsoLookup, currTitle);
}

function getPulsoBallMeta(colorVal) {
  const norm = String(colorVal || "").trim().toLowerCase();
  if (norm === "normal" || norm === "n") return { cls: "pulso-ball-normal", title: "Normal" };
  if (norm === "medio" || norm === "m") return { cls: "pulso-ball-medio", title: "Medio" };
  if (norm === "alto" || norm === "h") return { cls: "pulso-ball-alto", title: "Alto" };
  return { cls: "pulso-ball-vacio", title: "Sin dato" };
}

function renderPulsoValorPanel(allRows, currTitle = "") {
  const panel = document.getElementById("pulso-valor-panel");
  if (!panel) return;
  const selectedName = state.egSelectedPulsoProyecto;
  if (!selectedName) {
    panel.classList.add("hidden");
    panel.innerHTML = "";
    return;
  }

  const item = allRows.find((r) => r.proyecto === selectedName);
  if (!item) {
    state.egSelectedPulsoProyecto = null;
    panel.classList.add("hidden");
    panel.innerHTML = "";
    return;
  }

  const statusLabel = item.estado_general || "Sin informe de estado";
  const statusBadge =
    statusLabel === "No presente"
      ? `<span class="eg-badge cambio-salio">No presente</span>`
      : `<span class="eg-badge ${getEstadoGeneralBadgeClass(statusLabel)}">${escapeHtml(statusLabel)}</span>`;
  const informeText = item.fecha_ultimo_informe
    ? `${escapeHtml(item.fecha_ultimo_informe)} · ${renderInformeDaysPill(item)}`
    : "Sin fecha registrada";

  const pulsoRows = Array.isArray(item.pulso_valor) ? item.pulso_valor : [];
  const bodyHtml = pulsoRows.length
    ? `
      <div class="pulso-table-wrap">
        <table class="data-table pulso-table">
          <thead>
            <tr>
              <th class="center pulso-col-estado">Estado general</th>
              <th class="pulso-col-tipo">Tipo</th>
              <th>Descripción</th>
            </tr>
          </thead>
          <tbody>
            ${pulsoRows
              .map((row) => {
                const ball = getPulsoBallMeta(row.color);
                const descHtml = row.descripcion
                  ? escapeHtml(row.descripcion)
                  : `<span class="pulso-desc-empty">Sin descripción</span>`;
                return `
                  <tr>
                    <td class="center pulso-col-estado">
                      <span class="pulso-ball ${ball.cls}" title="${escapeHtml(ball.title)}" aria-label="${escapeHtml(ball.title)}"></span>
                    </td>
                    <td class="pulso-col-tipo"><strong>${escapeHtml(row.tipo)}</strong></td>
                    <td><div class="pulso-desc-box">${descHtml}</div></td>
                  </tr>`;
              })
              .join("")}
          </tbody>
        </table>
      </div>`
    : `
      <div class="pulso-valor-placeholder">
        Este registro salió del corte actual (<strong>${escapeHtml(currTitle)}</strong>), por lo que no cuenta con informe de Pulso de valor vigente en este corte.
      </div>`;

  panel.classList.remove("hidden");
  panel.innerHTML = `
    <div class="pulso-valor-header">
      <div>
        <h5>Pulso de valor · ${escapeHtml(item.proyecto)}</h5>
        <div class="pulso-valor-meta">
          <span><strong>Corte:</strong> ${escapeHtml(currTitle || "—")}</span>
          <span>·</span>
          <span><strong>Cliente:</strong> ${escapeHtml(item.cliente || "—")}</span>
          <span>·</span>
          <span><strong>Tipo:</strong> ${escapeHtml(item.tipo_trabajo || "—")}</span>
          <span>·</span>
          <span><strong>Líder / PL:</strong> ${escapeHtml(item.project_manager || "—")}</span>
          <span>·</span>
          <span><strong>Último informe:</strong> ${informeText}</span>
          <span>·</span>
          ${statusBadge}
        </div>
      </div>
      <button type="button" class="btn btn-secondary btn-xs" id="btn-close-pulso">✕ Cerrar</button>
    </div>
    ${bodyHtml}
  `;

  const closeBtn = document.getElementById("btn-close-pulso");
  if (closeBtn) {
    closeBtn.addEventListener("click", () => {
      state.egSelectedPulsoProyecto = null;
      renderEstadoGeneralDetailBody();
    });
  }
}

function closePulsoValorPanel() {
  if (state.egSelectedPulsoProyecto === null) return;
  state.egSelectedPulsoProyecto = null;
  const panel = document.getElementById("pulso-valor-panel");
  if (panel) {
    panel.classList.add("hidden");
    panel.innerHTML = "";
  }
  document.querySelectorAll("#eg-detail-tbody tr.row-pulso-active").forEach((tr) => tr.classList.remove("row-pulso-active"));
  document.querySelectorAll("#eg-detail-tbody .btn-ver-pulso.active-pulso").forEach((btn) => btn.classList.remove("active-pulso"));
}

document.addEventListener(
  "click",
  (ev) => {
    if (state.egSelectedPulsoProyecto === null) return;
    const target = ev.target;
    if (!(target instanceof Element)) return;
    if (target.closest("#pulso-valor-panel") || target.closest(".btn-ver-pulso")) return;
    if (target.closest("button, [role='button'], select, input, .eg-search-box")) {
      closePulsoValorPanel();
    }
  },
  true
);

function wireEstadoGeneralDetailFilters() {
  const input = document.getElementById("eg-search-input");
  const clearBtn = document.getElementById("eg-search-clear");
  if (input) {
    input.addEventListener("focus", () => {
      closePulsoValorPanel();
    });
    input.addEventListener("input", () => {
      state.egSelectedPulsoProyecto = null;
      state.egSearch = input.value;
      renderEstadoGeneralDetailBody();
    });
  }
  if (clearBtn && input) {
    clearBtn.addEventListener("click", () => {
      state.egSelectedPulsoProyecto = null;
      state.egSearch = "";
      input.value = "";
      renderEstadoGeneralDetailBody();
      input.focus();
    });
  }
  renderEstadoGeneralDetailBody();
}

function buildEstadoGeneralDetailBlock(detalleObj, prevTitle, currTitle) {
  return `
    <div class="detail-section-divider" id="sec-estado-general-detalle">
      <div class="detail-section-header">
        <h4 id="eg-detail-title">Detalle completo por Estado General</h4>
        <div class="eg-search-box">
          <span class="eg-search-icon" aria-hidden="true">🔍</span>
          <input
            type="text"
            id="eg-search-input"
            class="eg-search-input"
            placeholder="Buscar proyecto, servicio, país, cliente, segmento, categoría o líder..."
            value="${escapeHtml(state.egSearch)}"
            autocomplete="off"
          />
          <button
            type="button"
            id="eg-search-clear"
            class="eg-search-clear ${state.egSearch ? "" : "hidden"}"
            title="Limpiar búsqueda"
            aria-label="Limpiar búsqueda"
          >✕</button>
        </div>
      </div>
      <div class="sub-panel">
        <div id="eg-cross-filter-bar" class="eg-cross-filter-bar hidden"></div>
        <div class="eg-summary-chips" id="eg-chips-wrap"></div>
        <div class="detail-table-scroll">
          <table class="data-table detail-table">
            <thead id="eg-detail-thead"></thead>
            <tbody id="eg-detail-tbody"></tbody>
          </table>
        </div>
        <div id="pulso-valor-panel" class="pulso-valor-panel hidden"></div>
      </div>
    </div>
  `;
}

function buildValorAgregadoMatrix(va, currTitle) {
  const sps = va.specialists || [];
  const renderBlock = (title, rows) => `
    <div style="padding:10px 12px; font-weight:700; background:#f8fafc; border-bottom:1px solid #e2e8f0;">
      ${title} (${currTitle}) — ${rows.length} registros
    </div>
    <table class="data-table">
      <thead>
        <tr>
          <th>Proyecto / Servicio</th>
          ${sps.map((sp) => `<th class="num">${escapeHtml(sp)}</th>`).join("")}
        </tr>
      </thead>
      <tbody>
        ${rows
          .map(
            (r) => `
            <tr>
              <td>${escapeHtml(r.proyecto)}</td>
              ${sps
                .map((sp) => `<td class="num">${r.asignaciones[sp] ? "1" : ""}</td>`)
                .join("")}
            </tr>`
          )
          .join("")}
      </tbody>
    </table>
  `;
  return renderBlock("Proyectos", va.detalle_proyectos_actual || []) +
    renderBlock("Servicios", va.detalle_servicios_actual || []);
}

function renderCompareBar(elId, dataset, prevTitle, currTitle, hasPrev, horizontal = false, tableWrapId = "", opts = {}) {
  const isHours = Boolean(opts && opts.isHours);
  const labels = dataset.labels || [];
  const prevVals = dataset.prev_values || [];
  const currVals = dataset.curr_values || [];
  const prevTotal = dataset.prev_total ?? 0;
  const currTotal = dataset.curr_total ?? 0;
  const maxVal = Math.max(0, ...(hasPrev ? prevVals : []), ...currVals);
  const fmtVal = (v) => (isHours ? formatHours(v, { decimals: 0 }) : String(v));
  const prevTotalTxt = isHours ? formatHours(prevTotal, { decimals: 0 }) : String(prevTotal);
  const currTotalTxt = isHours ? formatHours(currTotal, { decimals: 0 }) : String(currTotal);

  const dynHeight = horizontal ? Math.max(340, labels.length * 28 + 98) : 395;
  const el = document.getElementById(elId);
  el.style.minHeight = `${dynHeight}px`;

  const traces = [];
  if (horizontal) {
    const revLabels = [...labels].reverse();
    if (hasPrev) {
      traces.push({
        type: "bar",
        orientation: "h",
        name: `${prevTitle} (Total: ${prevTotalTxt})`,
        meta: { periodSide: "prev" },
        y: revLabels,
        x: [...prevVals].reverse(),
        marker: { color: PREV_COLOR },
        text: [...prevVals].reverse().map(fmtVal),
        textposition: "outside",
        cliponaxis: false,
      });
    }
    traces.push({
      type: "bar",
      orientation: "h",
      name: `${currTitle} (Total: ${currTotalTxt})`,
      meta: { periodSide: "curr" },
      y: revLabels,
      x: [...currVals].reverse(),
      marker: { color: CURR_COLOR },
      text: [...currVals].reverse().map(fmtVal),
      textposition: "outside",
      cliponaxis: false,
    });
  } else {
    if (hasPrev) {
      traces.push({
        type: "bar",
        name: `${prevTitle} (Total: ${prevTotalTxt})`,
        meta: { periodSide: "prev" },
        x: labels,
        y: prevVals,
        marker: { color: PREV_COLOR },
        text: prevVals.map(fmtVal),
        textposition: "outside",
        cliponaxis: false,
      });
    }
    traces.push({
      type: "bar",
      name: `${currTitle} (Total: ${currTotalTxt})`,
      meta: { periodSide: "curr" },
      x: labels,
      y: currVals,
      marker: { color: CURR_COLOR },
      text: currVals.map(fmtVal),
      textposition: "outside",
      cliponaxis: false,
    });
  }

  const xAxisCfg = horizontal
    ? {
        automargin: true,
        rangemode: "tozero",
        range: [0, maxVal > 0 ? Math.max(maxVal + 1, maxVal * 1.14) : 1],
      }
    : {
        automargin: true,
        ticks: "outside",
        ticklen: 6,
        tickcolor: "rgba(0,0,0,0)",
      };

  const yAxisCfg = horizontal
    ? {
        automargin: true,
        ticks: "outside",
        ticklen: 10,
        tickcolor: "rgba(0,0,0,0)",
      }
    : {
        automargin: true,
        rangemode: "tozero",
        range: [0, maxVal > 0 ? Math.max(maxVal + 1, maxVal * 1.2) : 1],
      };

  Plotly.newPlot(
    elId,
    traces,
    {
      barmode: "group",
      height: dynHeight,
      margin: horizontal
        ? { l: 210, r: 46, t: 48, b: 36 }
        : { l: 48, r: 22, t: 54, b: 88 },
      showlegend: true,
      legend: { orientation: "h", x: 0, y: 1.03, yanchor: "bottom" },
      paper_bgcolor: "rgba(0,0,0,0)",
      plot_bgcolor: "rgba(0,0,0,0)",
      font: { family: "Open Sans, Arial, sans-serif", size: 11.5, color: "#373A36" },
      xaxis: xAxisCfg,
      yaxis: yAxisCfg,
    },
    PLOT_CFG
  ).then((gd) => {
    if (!tableWrapId) return;
    gd.on("plotly_click", (ev) => {
      const pt = ev && ev.points && ev.points[0];
      if (!pt) return;
      const clickedLabel = horizontal ? pt.y : pt.x;
      const periodSide = (pt.data && pt.data.meta && pt.data.meta.periodSide) || "curr";
      applyCrossFilter(tableWrapId, clickedLabel, periodSide, { fromChart: true });
    });
  });
}

function renderPieChart(elId, dataset, title, isDonut, tableWrapId = "", opts = {}) {
  const isHours = Boolean(opts && opts.isHours);
  const labels = dataset.labels || [];
  const values = dataset.curr_values || [];
  const currTotal = dataset.curr_total ?? 0;
  const totalTxt = isHours ? formatHours(currTotal, { decimals: 0 }) : String(currTotal);
  const pieTrace = {
    type: "pie",
    labels,
    values,
    hole: isDonut ? 0.48 : 0,
    textinfo: isHours ? "percent" : "value+percent",
    textposition: "inside",
    marker: { colors: PALETTE },
  };
  if (isHours) {
    pieTrace.text = values.map((v) => formatHours(v, { decimals: 0 }));
    pieTrace.hovertemplate = "%{label}<br>%{text} (%{percent})<extra></extra>";
  }
  Plotly.newPlot(
    elId,
    [pieTrace],
    {
      title: { text: `${title} · Total: ${totalTxt}`, font: { size: 13, color: "#373A36" } },
      height: 360,
      margin: { l: 10, r: 10, t: 44, b: 15 },
      showlegend: true,
      legend: { orientation: "h", y: -0.1 },
      paper_bgcolor: "rgba(0,0,0,0)",
      font: { family: "Open Sans, Arial, sans-serif", size: 11.5, color: "#373A36" },
    },
    PLOT_CFG
  ).then((gd) => {
    if (!tableWrapId) return;
    gd.on("plotly_click", (ev) => {
      const pt = ev && ev.points && ev.points[0];
      if (!pt || pt.label == null) return;
      applyCrossFilter(tableWrapId, pt.label, "curr", { fromChart: true });
    });
  });
}

function renderMapChart(elId, dataset, title, tableWrapId = "") {
  const rows = (dataset.rows || []).filter((r) => r.iso3 && r.curr > 0);
  const currTotal = dataset.curr_total ?? 0;
  if (!rows.length) {
    document.getElementById(elId).innerHTML = `<p class="muted" style="padding:20px;">Sin códigos de país mapeados para mapa.</p>`;
    return;
  }
  Plotly.newPlot(
    elId,
    [
      {
        type: "choropleth",
        locationmode: "ISO-3",
        locations: rows.map((r) => r.iso3),
        customdata: rows.map((r) => r.label),
        z: rows.map((r) => r.curr),
        text: rows.map((r) => `${r.label}: ${r.curr} (Anterior: ${r.prev})`),
        hoverinfo: "text",
        colorscale: [
          [0, "#DDE4ED"],
          [0.45, "#66CCFF"],
          [1, "#05549D"],
        ],
        reversescale: false,
        colorbar: { title: "Cant.", len: 0.7 },
      },
    ],
    {
      title: { text: `${title} · Total: ${currTotal}`, font: { size: 13, color: "#373A36" } },
      height: 360,
      margin: { l: 5, r: 5, t: 40, b: 5 },
      geo: {
        scope: "world",
        projection: { type: "natural earth" },
        lataxis: { range: [-35, 32] },
        lonaxis: { range: [-110, -45] },
        showland: true,
        landcolor: "#F3F6FA",
        countrycolor: "#DDE4ED",
      },
      paper_bgcolor: "rgba(0,0,0,0)",
      font: { family: "Open Sans, Arial, sans-serif", color: "#373A36" },
    },
    PLOT_CFG
  ).then((gd) => {
    if (!tableWrapId) return;
    gd.on("plotly_click", (ev) => {
      const pt = ev && ev.points && ev.points[0];
      if (!pt || !pt.customdata) return;
      applyCrossFilter(tableWrapId, pt.customdata, "curr", { fromChart: true });
    });
  });
}

function renderEstadoGeneralPies(dataset, prevTitle, currTitle, hasPrev, tableWrapId = "") {
  const labels = dataset.labels || [];
  const colors = labels.map((l) => ESTADO_GEN_COLORS[l] || "#64748b");
  const prevTotal = dataset.prev_total ?? 0;
  const currTotal = dataset.curr_total ?? 0;

  if (hasPrev) {
    document.getElementById("chart-eg-prev").classList.remove("hidden");
    Plotly.newPlot(
      "chart-eg-prev",
      [
        {
          type: "pie",
          labels,
          values: dataset.prev_values,
          hole: 0.4,
          textinfo: "value+percent",
          marker: { colors },
        },
      ],
      {
        title: { text: `Anterior (${prevTitle}) · Total: ${prevTotal}`, font: { size: 13, color: "#373A36" } },
        height: 340,
        margin: { l: 10, r: 10, t: 40, b: 30 },
        legend: { orientation: "h", y: -0.1 },
        font: { family: "Open Sans, Arial, sans-serif", color: "#373A36" },
      },
      PLOT_CFG
    ).then((gd) => {
      if (!tableWrapId) return;
      gd.on("plotly_click", (ev) => {
        const pt = ev && ev.points && ev.points[0];
        if (!pt || pt.label == null) return;
        applyCrossFilter(tableWrapId, pt.label, "prev", { fromChart: true });
      });
    });
  } else {
    document.getElementById("chart-eg-prev").classList.add("hidden");
  }

  Plotly.newPlot(
    "chart-eg-curr",
    [
      {
        type: "pie",
        labels,
        values: dataset.curr_values,
        hole: 0.4,
        textinfo: "value+percent",
        marker: { colors },
      },
    ],
    {
      title: { text: `Actual (${currTitle}) · Total: ${currTotal}`, font: { size: 13, color: "#373A36" } },
      height: 340,
      margin: { l: 10, r: 10, t: 40, b: 30 },
      legend: { orientation: "h", y: -0.1 },
      font: { family: "Open Sans, Arial, sans-serif", color: "#373A36" },
    },
    PLOT_CFG
  ).then((gd) => {
    if (!tableWrapId) return;
    gd.on("plotly_click", (ev) => {
      const pt = ev && ev.points && ev.points[0];
      if (!pt || pt.label == null) return;
      applyCrossFilter(tableWrapId, pt.label, "curr", { fromChart: true });
    });
  });
}

// Dashboard control listeners
document.getElementById("btn-portafolio-dropdown").addEventListener("click", (e) => {
  e.stopPropagation();
  toggleEstadoMenu(false);
  togglePortafolioMenu();
});

document.getElementById("select-mode").addEventListener("change", (e) => {
  state.mode = e.target.value;
  state.prevKey = null;
  state.currKey = null;
  loadDashboard();
});

document.getElementById("select-prev").addEventListener("change", (e) => {
  state.prevKey = e.target.value;
  loadDashboard();
});
document.getElementById("select-curr").addEventListener("change", (e) => {
  state.currKey = e.target.value;
  loadDashboard();
});
document.getElementById("btn-estado-dropdown").addEventListener("click", (e) => {
  e.stopPropagation();
  toggleEstadoMenu();
});
document.getElementById("select-tipo").addEventListener("change", (e) => {
  state.tipoTrabajo = e.target.value;
  loadDashboard();
});

document.getElementById("btn-toggle-all-tables").addEventListener("click", (e) => {
  state.allTablesVisible = !state.allTablesVisible;
  e.target.textContent = state.allTablesVisible
    ? "📊 Ocultar todas las tablas"
    : "📋 Mostrar todas las tablas";
  document.querySelectorAll(".pivot-table-wrap").forEach((el) => {
    el.classList.toggle("hidden", !state.allTablesVisible);
  });
  document.querySelectorAll(".btn-toggle-table").forEach((btn) => {
    if (btn.dataset.table === "tbl-va-matriz") {
      btn.textContent = state.allTablesVisible ? "📊 Ocultar matriz de proyectos" : "🧩 Ver matriz por proyecto";
    } else {
      btn.textContent = state.allTablesVisible ? "📊 Ocultar tabla" : "📋 Mostrar tabla";
    }
  });
});

function applySectionFilter() {
  document.querySelectorAll(".report-card").forEach((card) => {
    const show = state.activeSection === "all" || card.id === state.activeSection;
    card.classList.toggle("hidden", !show);
  });
  const quickBtn = document.getElementById("btn-quick-export");
  if (quickBtn) {
    const subEl = quickBtn.querySelector(".export-menu-sub");
    if (state.activeSection === "all") {
      if (subEl) subEl.textContent = "Descarga inmediata de todas las vistas visibles";
    } else {
      const activeMeta = VIEW_EXPORT_CATALOG.find((v) => v.id === state.activeSection);
      if (subEl) {
        subEl.textContent = activeMeta
          ? `Descarga inmediata: ${formatViewTitle(activeMeta.title)}`
          : "Descarga inmediata de la vista activa";
      }
    }
  }
  // Trigger Plotly relayout on visible charts
  window.dispatchEvent(new Event("resize"));
}

document.querySelectorAll(".section-pill").forEach((pill) => {
  pill.addEventListener("click", () => {
    document.querySelectorAll(".section-pill").forEach((p) => p.classList.remove("active"));
    pill.classList.add("active");
    state.activeSection = pill.dataset.target;
    applySectionFilter();
  });
});

// ==================== EXPORT TO POWERPOINT ====================

function formatExportTotalText(dataset, hasPrev, suffix = "registros") {
  if (!dataset) return "";
  const prevTotal = dataset.prev_total ?? 0;
  const currTotal = dataset.curr_total ?? 0;
  return hasPrev ? `${prevTotal} → ${currTotal} ${suffix}` : `Total: ${currTotal} ${suffix}`;
}

function formatExportCurrTotalText(dataset, suffix = "registros") {
  if (!dataset) return "";
  return `Total: ${dataset.curr_total ?? 0} ${suffix}`;
}

function getInforme31dSummary(rows, transitions = []) {
  let alDia = 0;
  let vencido = 0;
  let sinFecha = 0;
  let imprecisa = 0;
  let clara = 0;
  buildInformeEligiblePool(rows, transitions).forEach((r) => {
    if (r.informe_estado === "al_dia") alDia += 1;
    else if (r.informe_estado === "vencido") vencido += 1;
    else if (r.informe_estado === "sin_fecha") sinFecha += 1;
    if (r.desc_general_estado === "imprecisa") imprecisa += 1;
    else if (r.desc_general_estado === "clara") clara += 1;
  });
  return { alDia, vencido, sinFecha, imprecisa, clara };
}

function formatInforme31dCell(row) {
  if (row && row.informe_estado === "no_aplica") return "No aplica";
  let base;
  if (row && row.dias_ultimo_informe != null) {
    base = `${row.dias_ultimo_informe} d`;
  } else if (row && row.informe_estado === "al_dia") {
    base = "Al día";
  } else if (row && row.informe_estado === "vencido") {
    base = ">31 d";
  } else {
    base = "Sin fecha";
  }
  if (row && row.desc_general_estado === "imprecisa") {
    const chars = row.desc_general_len != null ? row.desc_general_len : 0;
    return `${base} · ⚠ ${chars}c`;
  }
  if (row && row.desc_general_estado === "clara") {
    const chars = row.desc_general_len != null ? row.desc_general_len : 0;
    return `${base} · ${chars}c`;
  }
  return base;
}

const VIEW_EXPORT_CATALOG = [
  {
    id: "sec-pais",
    title: "1. Distribución de Clientes por Área Geográfica (PAÍS)",
    subtitle: (p, c, d, hasPrev) =>
      `Recuento distinto de Cliente por País · ${hasPrev ? `${p} vs ${c}` : c} · ${formatExportTotalText(d.views.pais, hasPrev, "clientes")}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-pais-map",
        caption: (d) => `Mapa Geográfico (${formatExportCurrTotalText(d.views.pais, "clientes")})`,
        w: 860,
        h: 720,
      },
      {
        elId: "chart-pais-bar",
        caption: (d, _p, _c, hasPrev) => `Comparativa por País (${formatExportTotalText(d.views.pais, hasPrev, "clientes")})`,
        w: 860,
        h: 720,
      },
    ],
    tables: (d, p, c) => [buildTablePayload(d.views.pais, p, c, "Clientes por País")],
  },
  {
    id: "sec-spp-pais",
    title: "2. Proyectos y Servicios por Área Geográfica (SPP PAÍS)",
    subtitle: (p, c, d, hasPrev) =>
      `Recuento distinto de Proyecto por País · ${hasPrev ? `${p} vs ${c}` : c} · ${formatExportTotalText(d.views.spp_pais, hasPrev)}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-spp-pais-map",
        caption: (d) => `Mapa Geográfico (${formatExportCurrTotalText(d.views.spp_pais)})`,
        w: 860,
        h: 720,
      },
      {
        elId: "chart-spp-pais-bar",
        caption: (d, _p, _c, hasPrev) => `Comparativa por País (${formatExportTotalText(d.views.spp_pais, hasPrev)})`,
        w: 860,
        h: 720,
      },
    ],
    tables: (d, p, c) => [buildTablePayload(d.views.spp_pais, p, c, "SPP por País")],
  },
  {
    id: "sec-segmentos",
    title: "3. Segmentos de Nuestros Clientes",
    subtitle: (p, c, d, hasPrev) =>
      `Recuento distinto de Cliente por Tipo de Cliente · ${hasPrev ? `${p} vs ${c}` : c} · ${formatExportTotalText(d.views.segmentos, hasPrev, "clientes")}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-segmentos-donut",
        caption: (d) => `Distribución Actual (${formatExportCurrTotalText(d.views.segmentos, "clientes")})`,
        w: 820,
        h: 700,
      },
      {
        elId: "chart-segmentos-bar",
        caption: (d, _p, _c, hasPrev) => `Comparativa por Segmento (${formatExportTotalText(d.views.segmentos, hasPrev, "clientes")})`,
        w: 860,
        h: 700,
      },
    ],
    tables: (d, p, c) => [buildTablePayload(d.views.segmentos, p, c, "Segmentos de Clientes")],
  },
  {
    id: "sec-contratacion",
    title: "4. Tipo de Contratación de Proyectos y Servicios",
    subtitle: (p, c, d, hasPrev) =>
      `Recuento SPP (${formatExportTotalText(d.views.tipo_contratacion, hasPrev)}) · Esfuerzo Invertido (${formatHours(d.views.tipo_contratacion.esfuerzo?.curr_total ?? 0, { decimals: 0 })}) · ${hasPrev ? `${p} vs ${c}` : c}`,
    layout: "grid_2x2",
    charts: [
      {
        elId: "chart-contratacion-pie",
        caption: (d) => `SPP Distribución Actual (${formatExportCurrTotalText(d.views.tipo_contratacion)})`,
        w: 820,
        h: 460,
      },
      {
        elId: "chart-contratacion-bar",
        caption: (d, _p, _c, hasPrev) => `SPP Comparativa (${formatExportTotalText(d.views.tipo_contratacion, hasPrev)})`,
        w: 860,
        h: 460,
      },
      {
        elId: "chart-contratacion-esfuerzo-pie",
        caption: (d) => `Esfuerzo Invertido Actual (${formatHours(d.views.tipo_contratacion.esfuerzo?.curr_total ?? 0, { decimals: 0 })})`,
        w: 820,
        h: 460,
        optional: true,
      },
      {
        elId: "chart-contratacion-esfuerzo-bar",
        caption: (d, _p, _c, hasPrev) => {
          const esf = d.views.tipo_contratacion.esfuerzo;
          if (!esf) return "Esfuerzo Invertido";
          return hasPrev
            ? `Esfuerzo Invertido (${formatHours(esf.prev_total, { decimals: 0 })} → ${formatHours(esf.curr_total, { decimals: 0 })})`
            : `Esfuerzo Invertido (${formatHours(esf.curr_total, { decimals: 0 })})`;
        },
        w: 860,
        h: 460,
        optional: true,
      },
    ],
    tables: (d, p, c) => [
      buildTablePayload(d.views.tipo_contratacion, p, c, "Tipo de Contratación (SPP)"),
      ...(d.views.tipo_contratacion.esfuerzo
        ? [buildTablePayload(d.views.tipo_contratacion.esfuerzo, p, c, "Esfuerzo Invertido (h) por Contratación")]
        : []),
    ],
  },
  {
    id: "sec-esfuerzo-invertido",
    title: "5. Esfuerzo Invertido por Periodo",
    chartTitle: () =>
      state.esfuerzoChartMode === "top10"
        ? "5. Top 10 · Esfuerzo Invertido por Periodo"
        : "5. Esfuerzo Invertido por Periodo",
    subtitle: (p, c, d) => getEsfuerzoSubtitle(d.views.esfuerzo_invertido, p, c),
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-esfuerzo-proy",
        caption: (d, _p, _c, hasPrev) => {
          const g = d.views.esfuerzo_invertido?.proyectos || {};
          const topTag = state.esfuerzoChartMode === "top10" ? " · Top 10" : "";
          return hasPrev
            ? `Proyectos${topTag} · ${formatSignedHours(g.total_delta_horas || 0)} (${g.con_incremento_count || 0}/${g.total_count || 0} con incremento)`
            : `Proyectos${topTag} · Esfuerzo Acumulado (${formatHours(g.total_horas_curr || 0)})`;
        },
        w: 880,
        h: 720,
        optional: true,
      },
      {
        elId: "chart-esfuerzo-serv",
        caption: (d, _p, _c, hasPrev) => {
          const g = d.views.esfuerzo_invertido?.servicios || {};
          const topTag = state.esfuerzoChartMode === "top10" ? " · Top 10" : "";
          return hasPrev
            ? `Servicios${topTag} · ${formatSignedHours(g.total_delta_horas || 0)} (${g.con_incremento_count || 0}/${g.total_count || 0} con incremento)`
            : `Servicios${topTag} · Esfuerzo Acumulado (${formatHours(g.total_horas_curr || 0)})`;
        },
        w: 880,
        h: 720,
        optional: true,
      },
    ],
    tables: () => [],
    detailTables: (d, p, c) => buildEsfuerzoExportTables(d.views.esfuerzo_invertido, p, c),
  },
  {
    id: "sec-categorias",
    title: "6. Distribución de Categorías de Servicios por Clientes",
    subtitle: (p, c, d, hasPrev) =>
      `Recuento distinto de Categoría por Cliente · ${hasPrev ? `${p} vs ${c}` : c} · ${formatExportTotalText(d.views.categorias, hasPrev, "categorías")}`,
    layout: "single",
    charts: [
      {
        elId: "chart-categorias",
        caption: (d, _p, _c, hasPrev) => `Categorías por Cliente (${formatExportTotalText(d.views.categorias, hasPrev, "categorías")})`,
        w: 1320,
        h: 720,
      },
    ],
    tables: (d, p, c) => [buildTablePayload(d.views.categorias, p, c, "Categorías por Cliente")],
  },
  {
    id: "sec-clientes",
    title: "7. Distribución de Clientes por Categorías de Servicios",
    subtitle: (p, c, d, hasPrev) =>
      `Recuento distinto de Cliente por Categoría · ${hasPrev ? `${p} vs ${c}` : c} · ${formatExportTotalText(d.views.clientes, hasPrev, "clientes")}`,
    layout: "single",
    charts: [
      {
        elId: "chart-clientes",
        caption: (d, _p, _c, hasPrev) => `Clientes por Categoría (${formatExportTotalText(d.views.clientes, hasPrev, "clientes")})`,
        w: 1320,
        h: 720,
      },
    ],
    tables: (d, p, c) => [buildTablePayload(d.views.clientes, p, c, "Clientes por Categoría")],
  },
  {
    id: "sec-spp-categorias",
    title: "8. Distribución de Proyectos y Servicios por Categorías (SPP CATEGORÍAS)",
    subtitle: (p, c, _d, hasPrev) => `Comparativa separada por Tipo de trabajo · ${hasPrev ? `${p} vs ${c}` : c}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-spp-cat-proy",
        caption: (d, _p, _c, hasPrev) => `Proyectos por Categoría (${formatExportTotalText(d.views.spp_categorias.proyectos, hasPrev)})`,
        w: 860,
        h: 720,
      },
      {
        elId: "chart-spp-cat-serv",
        caption: (d, _p, _c, hasPrev) => `Servicios por Categoría (${formatExportTotalText(d.views.spp_categorias.servicios, hasPrev)})`,
        w: 860,
        h: 720,
      },
    ],
    tables: (d, p, c) => [
      buildTablePayload(d.views.spp_categorias.proyectos, p, c, "Proyectos por Categoría"),
      buildTablePayload(d.views.spp_categorias.servicios, p, c, "Servicios por Categoría"),
    ],
  },
  {
    id: "sec-embajadores",
    title: "9. Embajadores de Cuenta",
    subtitle: (p, c, _d, hasPrev) => `Recuento distinto de Proyecto por Embajador · ${hasPrev ? `${p} vs ${c}` : c}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-emb-proy",
        caption: (d, _p, _c, hasPrev) => `Embajadores · Proyectos (${formatExportTotalText(d.views.embajadores.proyectos, hasPrev)})`,
        w: 860,
        h: 720,
      },
      {
        elId: "chart-emb-serv",
        caption: (d, _p, _c, hasPrev) => `Embajadores · Servicios (${formatExportTotalText(d.views.embajadores.servicios, hasPrev)})`,
        w: 860,
        h: 720,
      },
    ],
    tables: (d, p, c) => [
      buildTablePayload(d.views.embajadores.proyectos, p, c, "Embajadores · Proyectos"),
      buildTablePayload(d.views.embajadores.servicios, p, c, "Embajadores · Servicios"),
    ],
  },
  {
    id: "sec-responsables",
    title: "10. Responsables Funcionales",
    subtitle: (p, c, _d, hasPrev) => `Recuento distinto de Proyecto por Responsable Funcional · ${hasPrev ? `${p} vs ${c}` : c}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-resp-proy",
        caption: (d, _p, _c, hasPrev) => `Responsables · Proyectos (${formatExportTotalText(d.views.responsables_funcionales.proyectos, hasPrev)})`,
        w: 860,
        h: 700,
      },
      {
        elId: "chart-resp-serv",
        caption: (d, _p, _c, hasPrev) => `Responsables · Servicios (${formatExportTotalText(d.views.responsables_funcionales.servicios, hasPrev)})`,
        w: 860,
        h: 700,
      },
    ],
    tables: (d, p, c) => [
      buildTablePayload(d.views.responsables_funcionales.proyectos, p, c, "Responsables · Proyectos"),
      buildTablePayload(d.views.responsables_funcionales.servicios, p, c, "Responsables · Servicios"),
    ],
  },
  {
    id: "sec-lideres",
    title: "11. Líderes de Proyectos y Coordinadores de Servicios",
    subtitle: (p, c, _d, hasPrev) => `Recuento distinto de Proyecto por Project Manager · ${hasPrev ? `${p} vs ${c}` : c}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-lid-proy",
        caption: (d, _p, _c, hasPrev) => `Líderes de Proyectos (${formatExportTotalText(d.views.lideres_proyectos.proyectos, hasPrev)})`,
        w: 860,
        h: 720,
      },
      {
        elId: "chart-lid-serv",
        caption: (d, _p, _c, hasPrev) => `Coordinadores de Servicios (${formatExportTotalText(d.views.lideres_proyectos.servicios, hasPrev)})`,
        w: 860,
        h: 720,
      },
    ],
    tables: (d, p, c) => [
      buildTablePayload(d.views.lideres_proyectos.proyectos, p, c, "Líderes de Proyectos"),
      buildTablePayload(d.views.lideres_proyectos.servicios, p, c, "Coordinadores de Servicios"),
    ],
  },
  {
    id: "sec-valor-agregado",
    title: "12. Valor Agregado (CSM y Accountability Management)",
    subtitle: (p, c, d, hasPrev) =>
      `Especialistas AC / CSM (${d.views.valor_agregado.specialists.length}) · ${hasPrev ? `${p} vs ${c}` : c}`,
    layout: "side_by_side",
    charts: [
      {
        elId: "chart-va-proy",
        caption: (d, _p, _c, hasPrev) => `CSM y AC · Proyectos (${formatExportTotalText(d.views.valor_agregado.proyectos, hasPrev)})`,
        w: 860,
        h: 720,
      },
      {
        elId: "chart-va-serv",
        caption: (d, _p, _c, hasPrev) => `CSM y AC · Servicios (${formatExportTotalText(d.views.valor_agregado.servicios, hasPrev)})`,
        w: 860,
        h: 720,
      },
    ],
    tables: (d, p, c) => [
      buildTablePayload(d.views.valor_agregado.proyectos, p, c, "CSM y AC · Proyectos"),
      buildTablePayload(d.views.valor_agregado.servicios, p, c, "CSM y AC · Servicios"),
    ],
  },
  {
    id: "sec-estado-general",
    title: "13. Estado General y Estado de Inversión",
    subtitle: (p, c, d, hasPrev) => {
      const det = d.views.estado_general.detalle || {};
      const items = Array.isArray(det) ? det : det.items || [];
      const transitions = Array.isArray(det) ? [] : det.transiciones_estado || [];
      const inf = getInforme31dSummary(items, transitions);
      return `Semáforos y Estado · ${hasPrev ? `${p} vs ${c}` : c} · Informe ≤31d: ${inf.alDia} · >31d: ${inf.vencido} · Desc <100c: ${inf.imprecisa}`;
    },
    layout: "estado_general",
    charts: [
      {
        elId: "chart-eg-prev",
        caption: (d) => `Estado General Anterior (Total: ${d.views.estado_general.cumplimiento.prev_total ?? 0})`,
        w: 540,
        h: 580,
        optional: true,
      },
      {
        elId: "chart-eg-curr",
        caption: (d) => `Estado General Actual (Total: ${d.views.estado_general.cumplimiento.curr_total ?? 0})`,
        w: 540,
        h: 580,
      },
      {
        elId: "chart-estado-inv",
        caption: (d, _p, _c, hasPrev) => `Distribución por Estado (${formatExportTotalText(d.views.estado_general.estados_inversion, hasPrev)})`,
        w: 820,
        h: 680,
      },
    ],
    tables: (d, p, c) => [
      buildTablePayload(d.views.estado_general.cumplimiento, p, c, "Estado General"),
      buildTablePayload(d.views.estado_general.estados_inversion, p, c, "Distribución por Estado"),
    ],
    detailTables: (d, p, c) => buildEstadoGeneralDetailExportPayload(d.views.estado_general.detalle || {}, p, c),
  },
];

function buildEsfuerzoExportTables(esf, prevTitle, currTitle) {
  if (!esf) return [];
  const hasPrev = Boolean(esf.has_prev);
  const out = [];

  const proyItems = ((esf.proyectos && esf.proyectos.items) || []).map((r) => ({ ...r, _tipo: "Proyecto" }));
  const servItems = ((esf.servicios && esf.servicios.items) || []).map((r) => ({ ...r, _tipo: "Servicio" }));
  const combined = [...proyItems, ...servItems].sort(
    (a, b) => (b.delta_horas - a.delta_horas) || (b.horas_curr - a.horas_curr) || (a.proyecto || "").localeCompare(b.proyecto || "")
  );

  if (combined.length) {
    const totalPrev = (esf.proyectos?.total_horas_prev || 0) + (esf.servicios?.total_horas_prev || 0);
    const totalCurr = (esf.proyectos?.total_horas_curr || 0) + (esf.servicios?.total_horas_curr || 0);
    const totalDelta = (esf.proyectos?.total_delta_horas || 0) + (esf.servicios?.total_delta_horas || 0);

    const fmtPresupuesto = (r) =>
      r.presupuesto > 0 ? `${formatHours(r.presupuesto)} (${r.pct_presupuesto}%)` : "—";

    if (hasPrev) {
      out.push({
        title: `Detalle completo de Esfuerzo Invertido · ${prevTitle} vs ${currTitle} (${combined.length} frentes)`,
        kind: "esfuerzo_detail",
        num_cols: [0, 5, 6, 7, 8, 9],
        restante_col: 10,
        headers: [
          "#",
          "Tipo",
          "Proyecto / Servicio",
          "Cliente",
          "Contratación",
          `Ant. (${prevTitle})`,
          `Act. (${currTitle})`,
          "Δ (h)",
          "% Δ",
          "Presupuesto (% cons.)",
          "Estimado restante",
        ],
        col_widths_pct: [0.030, 0.068, 0.215, 0.145, 0.115, 0.072, 0.072, 0.068, 0.045, 0.085, 0.085],
        rows: combined.map((r, idx) => [
          String(idx + 1),
          r._tipo,
          r.proyecto || "",
          r.cliente || "—",
          r.tipo_contratacion || "—",
          formatHours(r.horas_prev),
          formatHours(r.horas_curr),
          formatSignedHours(r.delta_horas),
          r.delta_horas > 0 ? `${r.pct_del_incremento}%` : "—",
          fmtPresupuesto(r),
          formatEsfuerzoRestante(r).text,
        ]),
        footer: [
          "",
          "Total",
          `${combined.length} frentes`,
          "—",
          "—",
          formatHours(totalPrev),
          formatHours(totalCurr),
          formatSignedHours(totalDelta),
          "—",
          "—",
          "—",
        ],
      });
    } else {
      out.push({
        title: `Detalle completo de Esfuerzo Invertido · ${currTitle} (${combined.length} frentes)`,
        kind: "esfuerzo_detail",
        num_cols: [0, 5, 6],
        restante_col: 7,
        headers: [
          "#",
          "Tipo",
          "Proyecto / Servicio",
          "Cliente",
          "Contratación",
          `Esfuerzo (${currTitle})`,
          "Presupuesto (% cons.)",
          "Estimado restante",
        ],
        col_widths_pct: [0.035, 0.075, 0.260, 0.175, 0.135, 0.095, 0.115, 0.110],
        rows: combined.map((r, idx) => [
          String(idx + 1),
          r._tipo,
          r.proyecto || "",
          r.cliente || "—",
          r.tipo_contratacion || "—",
          formatHours(r.horas_curr),
          fmtPresupuesto(r),
          formatEsfuerzoRestante(r).text,
        ]),
        footer: [
          "",
          "Total",
          `${combined.length} frentes`,
          "—",
          "—",
          formatHours(totalCurr),
          "—",
          "—",
        ],
      });
    }
  }

  const sinBase = esf.sin_base_previa || {};
  const newItems = [
    ...(sinBase.proyectos || []).map((r) => ({ ...r, _tipo: "Proyecto" })),
    ...(sinBase.servicios || []).map((r) => ({ ...r, _tipo: "Servicio" })),
  ];
  if (hasPrev && newItems.length) {
    out.push({
      title: `Ingresos nuevos / sin base previa en ${prevTitle} (${newItems.length})`,
      kind: "esfuerzo_detail",
      num_cols: [0, 6, 7],
      headers: ["#", "Tipo", "Proyecto / Servicio", "Cliente", "Contratación", "Motivo", `Esfuerzo (${currTitle})`, "Presupuesto (h)"],
      col_widths_pct: [0.032, 0.075, 0.235, 0.160, 0.140, 0.158, 0.100, 0.100],
      rows: newItems.map((r, idx) => [
        String(idx + 1),
        r._tipo,
        r.proyecto || "",
        r.cliente || "—",
        r.tipo_contratacion || "—",
        r.motivo || "Nuevo en el corte",
        formatHours(r.horas_curr),
        r.presupuesto > 0 ? formatHours(r.presupuesto) : "—",
      ]),
    });
  }
  return out;
}

function formatEstadoInvCell(r, hasPrev) {
  const curr = r.estado_inv_actual || "—";
  const prev = r.estado_inv_anterior || "";
  if (hasPrev && prev && curr && prev !== curr) {
    return `${prev} → ${curr}`;
  }
  return curr;
}

function formatCambioExportCell(r, fallback = "➖ No presente") {
  if (!r) return fallback;
  if (r.cambio === "sin_cambio") return "➖ Sin cambio";
  if (r.cambio === "nuevo" || r.cambio === "salio") return "➖ No presente";
  return r.cambio_label || fallback;
}

function buildEstadoGeneralDetailExportPayload(detalleObj, prevTitle, currTitle) {
  const isLegacyArray = Array.isArray(detalleObj);
  const rows = isLegacyArray ? detalleObj : detalleObj.items || [];
  const exited = isLegacyArray ? [] : detalleObj.salieron || [];
  const transitions = isLegacyArray ? [] : detalleObj.transiciones_estado || [];
  const hasPrev = !isLegacyArray && Boolean(detalleObj.has_prev);
  const out = [];

  if (rows.length) {
    const inf = getInforme31dSummary(rows, transitions);
    const infText = `Informe ≤31d: ${inf.alDia} · >31d: ${inf.vencido}${inf.sinFecha ? ` · Sin fecha: ${inf.sinFecha}` : ""} · Desc <100c: ${inf.imprecisa}`;
    if (hasPrev) {
      out.push({
        title: `Listado completo por Estado General · ${prevTitle} vs ${currTitle} (${rows.length} activos · ${infText})`,
        kind: "estado_general_detail",
        status_cols: [1, 2],
        change_col: 3,
        informe_col: 12,
        headers: ["#", `Anterior (${prevTitle})`, `Actual (${currTitle})`, "Cambio", "Estado", "País", "Cliente", "Segmento", "Proyecto / Servicio", "Tipo", "Categoría", "Líder / PL", "Informe (31d)"],
        col_widths_pct: [0.026, 0.086, 0.086, 0.070, 0.088, 0.044, 0.098, 0.068, 0.146, 0.054, 0.086, 0.064, 0.084],
        rows: rows.map((r, idx) => [
          String(idx + 1),
          r.estado_anterior || "No presente",
          r.estado_general || "",
          formatCambioExportCell(r),
          formatEstadoInvCell(r, true),
          r.pais_iso2 || r.pais_iso3 || "—",
          r.cliente || "—",
          r.segmento || "—",
          r.proyecto || "",
          r.tipo_trabajo || "—",
          r.categoria || "—",
          r.project_manager || "—",
          formatInforme31dCell(r),
        ]),
      });
    } else {
      out.push({
        title: `Listado completo por Estado General · ${currTitle} (${rows.length} registros · ${infText})`,
        kind: "estado_general_detail",
        status_cols: [1],
        informe_col: 10,
        headers: ["#", "Estado General", "Estado", "País", "Cliente", "Segmento", "Proyecto / Servicio", "Tipo", "Categoría", "Líder / PL", "Informe (31d)"],
        col_widths_pct: [0.032, 0.108, 0.080, 0.048, 0.116, 0.076, 0.184, 0.060, 0.110, 0.086, 0.100],
        rows: rows.map((r, idx) => [
          String(idx + 1),
          r.estado_general || "",
          formatEstadoInvCell(r, false),
          r.pais_iso2 || r.pais_iso3 || "—",
          r.cliente || "—",
          r.segmento || "—",
          r.proyecto || "",
          r.tipo_trabajo || "—",
          r.categoria || "—",
          r.project_manager || "—",
          formatInforme31dCell(r),
        ]),
      });
    }
  }

  if (hasPrev && exited.length) {
    out.push({
      title: `Registros que salieron del corte actual · ${prevTitle} → ${currTitle} (${exited.length})`,
      kind: "estado_general_detail",
      status_cols: [1, 2],
      change_col: 3,
      informe_col: 12,
      headers: ["#", `Anterior (${prevTitle})`, `Actual (${currTitle})`, "Cambio", "Estado", "País", "Cliente", "Segmento", "Proyecto / Servicio", "Tipo", "Categoría", "Líder / PL", "Informe (31d)"],
      col_widths_pct: [0.026, 0.086, 0.086, 0.070, 0.088, 0.044, 0.098, 0.068, 0.146, 0.054, 0.086, 0.064, 0.084],
      rows: exited.map((r, idx) => [
        String(idx + 1),
        r.estado_anterior || "",
        r.estado_general || "No presente",
        formatCambioExportCell(r),
        formatEstadoInvCell(r, true),
        r.pais_iso2 || r.pais_iso3 || "—",
        r.cliente || "—",
        r.segmento || "—",
        r.proyecto || "",
        r.tipo_trabajo || "—",
        r.categoria || "—",
        r.project_manager || "—",
        formatInforme31dCell(r),
      ]),
    });
  }

  return out;
}

function initPptOrderState() {
  if (!state.pptOrder) {
    state.pptOrder = VIEW_EXPORT_CATALOG.map((v) => v.id);
  }
  if (!state.pptSelected) {
    state.pptSelected = new Set(VIEW_EXPORT_CATALOG.map((v) => v.id));
  }
}

function buildTablePayload(dataset, prevTitle, currTitle, title) {
  const headers = ["Etiqueta", prevTitle, currTitle, "Δ", "Δ %"];

  const rows = (dataset.rows || []).map((r) => {
    const ds = r.delta > 0 ? `+${r.delta}` : `${r.delta}`;
    const dp = `${r.delta_pct > 0 ? "+" : ""}${r.delta_pct}%`;
    return [r.label, String(r.prev), String(r.curr), ds, dp];
  });

  const td = dataset.total_delta;
  const tds = td > 0 ? `+${td}` : `${td}`;
  const tdp = `${dataset.total_delta_pct > 0 ? "+" : ""}${dataset.total_delta_pct}%`;
  const footer = ["Total general", String(dataset.prev_total), String(dataset.curr_total), tds, tdp];

  return { title, headers, rows, footer };
}

async function captureChartPng(elId, targetW, targetH) {
  const srcEl = document.getElementById(elId);
  if (!srcEl || !Array.isArray(srcEl.data) || !srcEl.layout) {
    return null;
  }

  const clonedData = JSON.parse(JSON.stringify(srcEl.data));
  const clonedLayout = JSON.parse(JSON.stringify(srcEl.layout));

  const isHorizontal = clonedData.some((t) => t.orientation === "h");
  const effH = isHorizontal
    ? Math.max(targetH, Math.min(1250, srcEl.layout.height || targetH))
    : targetH;

  clonedLayout.width = targetW;
  clonedLayout.height = effH;
  clonedLayout.paper_bgcolor = "#FFFFFF";
  clonedLayout.plot_bgcolor = "#FFFFFF";
  clonedLayout.autosize = false;
  clonedLayout.margin = clonedLayout.margin || {};
  if (clonedLayout.showlegend !== false && clonedLayout.legend && clonedLayout.legend.orientation === "h") {
    if (typeof clonedLayout.legend.y === "number" && clonedLayout.legend.y > 1) {
      clonedLayout.margin.t = Math.max(clonedLayout.margin.t || 48, 62);
      clonedLayout.legend.y = 1 + 8 / effH;
    } else if (typeof clonedLayout.legend.y === "number" && clonedLayout.legend.y < 0) {
      clonedLayout.margin.b = Math.max(clonedLayout.margin.b || 20, 56);
    }
  }

  const tmp = document.createElement("div");
  tmp.style.cssText = `position:fixed;left:-12000px;top:0;width:${targetW}px;height:${effH}px;pointer-events:none;opacity:0;`;
  document.body.appendChild(tmp);

  try {
    await Plotly.newPlot(tmp, clonedData, clonedLayout, {
      staticPlot: true,
      displayModeBar: false,
      responsive: false,
    });
    return await Plotly.toImage(tmp, {
      format: "png",
      width: targetW,
      height: effH,
      scale: 2,
    });
  } finally {
    Plotly.purge(tmp);
    tmp.remove();
  }
}

async function exportViewsToPpt(viewIds, { includeCover = true, includeTables = false, triggerBtn = null, statusEl = null } = {}) {
  const data = state.dashboard;
  if (!data || !data.has_data) {
    alert("No hay datos cargados para exportar.");
    return;
  }
  if (!viewIds.length) {
    if (statusEl) {
      statusEl.textContent = "Selecciona al menos una vista para exportar.";
      statusEl.className = "feedback err";
      statusEl.classList.remove("hidden");
    }
    return;
  }

  const origText = triggerBtn ? triggerBtn.textContent : "";
  if (triggerBtn) {
    triggerBtn.disabled = true;
    triggerBtn.textContent = "⏳ Generando PPT...";
  }
  if (statusEl) {
    statusEl.textContent = `Capturando gráficas de ${viewIds.length} vista(s)...`;
    statusEl.className = "feedback info";
    statusEl.classList.remove("hidden");
  }

  try {
    const prevTitle = data.prev_period ? data.prev_period.fecha_corte : "Sin anterior";
    const currTitle = data.curr_period.fecha_corte;
    const hasPrev = Boolean(data.prev_period);
    const portafolio = data.filters.portafolio || "__ALL__";
    const slides = [];

    for (let i = 0; i < viewIds.length; i++) {
      const meta = VIEW_EXPORT_CATALOG.find((v) => v.id === viewIds[i]);
      if (!meta) continue;
      const viewTitle = formatExportViewTitle(meta.title, portafolio);

      if (statusEl) {
        statusEl.textContent = `Procesando vista ${i + 1} de ${viewIds.length}: ${viewTitle}...`;
      }

      const images = [];
      for (const ch of meta.charts) {
        const srcEl = document.getElementById(ch.elId);
        if (ch.optional && (!srcEl || srcEl.classList.contains("hidden") || !srcEl.data)) {
          continue;
        }
        const dataUrl = await captureChartPng(ch.elId, ch.w, ch.h);
        if (dataUrl) {
          const cap =
            typeof ch.caption === "function"
              ? ch.caption(data, prevTitle, currTitle, hasPrev)
              : ch.caption;
          images.push({ caption: cap, data_url: dataUrl });
        }
      }

      if (!images.length) continue;

      const chartTitle = meta.chartTitle ? formatExportViewTitle(meta.chartTitle(), portafolio) : viewTitle;
      slides.push({
        id: meta.id,
        title: viewTitle,
        chart_title: chartTitle,
        subtitle: meta.subtitle(prevTitle, currTitle, data, hasPrev),
        layout: meta.layout,
        images,
        tables: includeTables ? meta.tables(data, prevTitle, currTitle) : [],
        detail_tables: meta.detailTables ? meta.detailTables(data, prevTitle, currTitle) : [],
      });
    }

    if (!slides.length) {
      throw new Error("No se pudieron capturar gráficas para las vistas seleccionadas.");
    }

    if (statusEl) {
      statusEl.textContent = "Construyendo archivo PowerPoint (.pptx)...";
    }

    const portTag = getPortafolioFileTag(data.filters.portafolio || "__ALL__");
    const suffix = viewIds.length === 1 ? `_${viewIds[0].replace("sec-", "")}` : "";
    const filename = `SybFuture_VSA_Portafolio${portTag}_${currTitle}${suffix}.pptx`;

    const res = await fetch("/api/export/pptx", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        filename,
        mode: data.mode,
        portafolio: data.filters.portafolio || "__ALL__",
        prev_label: prevTitle,
        curr_label: currTitle,
        estado: data.filters.estado,
        tipo_trabajo: data.filters.tipo_trabajo,
        include_cover: includeCover,
        include_tables: includeTables,
        kpis: data.kpis,
        slides,
      }),
    });

    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      throw new Error(errData.detail || "No se pudo generar el PowerPoint.");
    }

    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);

    if (statusEl) {
      statusEl.textContent = `PowerPoint descargado: ${filename}`;
      statusEl.className = "feedback ok";
    }
    return true;
  } catch (err) {
    if (statusEl) {
      statusEl.textContent = err.message || "Error al exportar a PowerPoint.";
      statusEl.className = "feedback err";
      statusEl.classList.remove("hidden");
    } else {
      alert(err.message || "Error al exportar a PowerPoint.");
    }
    return false;
  } finally {
    if (triggerBtn) {
      triggerBtn.disabled = false;
      triggerBtn.textContent = origText;
    }
  }
}

let draggedPptId = null;

function renderPptOrderList() {
  initPptOrderState();
  const listEl = document.getElementById("ppt-order-list");
  const countEl = document.getElementById("ppt-selected-count");
  countEl.textContent = `${state.pptSelected.size} de ${state.pptOrder.length} vistas seleccionadas`;

  listEl.innerHTML = state.pptOrder
    .map((id, idx) => {
      const meta = VIEW_EXPORT_CATALOG.find((v) => v.id === id);
      const checked = state.pptSelected.has(id) ? "checked" : "";
      return `
        <li class="ppt-order-item" draggable="true" data-id="${id}">
          <label class="ppt-order-left" style="cursor:pointer;">
            <input type="checkbox" class="chk-ppt-view" data-id="${id}" ${checked} />
            <span class="ppt-order-idx">${idx + 1}</span>
            <span class="ppt-order-title">${escapeHtml(meta ? formatViewTitle(meta.title) : id)}</span>
          </label>
          <div class="ppt-order-btns">
            <button type="button" class="btn-icon btn-move-up" data-idx="${idx}" ${idx === 0 ? "disabled" : ""} title="Subir">↑</button>
            <button type="button" class="btn-icon btn-move-down" data-idx="${idx}" ${idx === state.pptOrder.length - 1 ? "disabled" : ""} title="Bajar">↓</button>
          </div>
        </li>
      `;
    })
    .join("");

  listEl.querySelectorAll(".chk-ppt-view").forEach((chk) => {
    chk.addEventListener("change", () => {
      if (chk.checked) state.pptSelected.add(chk.dataset.id);
      else state.pptSelected.delete(chk.dataset.id);
      countEl.textContent = `${state.pptSelected.size} de ${state.pptOrder.length} vistas seleccionadas`;
    });
  });

  listEl.querySelectorAll(".btn-move-up").forEach((btn) => {
    btn.addEventListener("click", () => {
      const i = Number(btn.dataset.idx);
      if (i > 0) {
        [state.pptOrder[i - 1], state.pptOrder[i]] = [state.pptOrder[i], state.pptOrder[i - 1]];
        renderPptOrderList();
      }
    });
  });

  listEl.querySelectorAll(".btn-move-down").forEach((btn) => {
    btn.addEventListener("click", () => {
      const i = Number(btn.dataset.idx);
      if (i < state.pptOrder.length - 1) {
        [state.pptOrder[i], state.pptOrder[i + 1]] = [state.pptOrder[i + 1], state.pptOrder[i]];
        renderPptOrderList();
      }
    });
  });

  listEl.querySelectorAll(".ppt-order-item").forEach((item) => {
    item.addEventListener("dragstart", () => {
      draggedPptId = item.dataset.id;
      item.classList.add("dragging");
    });
    item.addEventListener("dragend", () => {
      draggedPptId = null;
      item.classList.remove("dragging");
    });
    item.addEventListener("dragover", (e) => e.preventDefault());
    item.addEventListener("drop", (e) => {
      e.preventDefault();
      const targetId = item.dataset.id;
      if (!draggedPptId || draggedPptId === targetId) return;
      const fromIdx = state.pptOrder.indexOf(draggedPptId);
      const toIdx = state.pptOrder.indexOf(targetId);
      if (fromIdx < 0 || toIdx < 0) return;
      const [moved] = state.pptOrder.splice(fromIdx, 1);
      state.pptOrder.splice(toIdx, 0, moved);
      renderPptOrderList();
    });
  });
}

function openPptModal() {
  initPptOrderState();
  renderPptOrderList();
  document.getElementById("ppt-export-status").classList.add("hidden");
  document.getElementById("ppt-modal").classList.remove("hidden");
}

function closePptModal() {
  document.getElementById("ppt-modal").classList.add("hidden");
}

function toggleExportMenu(forceOpen = null) {
  const menu = document.getElementById("export-report-menu");
  const btn = document.getElementById("btn-export-report");
  if (!menu || !btn) return;
  const shouldOpen = forceOpen === null ? menu.classList.contains("hidden") : Boolean(forceOpen);
  menu.classList.toggle("hidden", !shouldOpen);
  btn.setAttribute("aria-expanded", shouldOpen ? "true" : "false");
}

document.getElementById("btn-export-report").addEventListener("click", (e) => {
  e.stopPropagation();
  toggleExportMenu();
});

document.addEventListener("click", (e) => {
  const dropdown = document.getElementById("export-dropdown");
  if (dropdown && !dropdown.contains(e.target)) {
    toggleExportMenu(false);
  }
  const estadoDropdown = document.getElementById("estado-dropdown");
  if (estadoDropdown && !estadoDropdown.contains(e.target)) {
    toggleEstadoMenu(false);
  }
  const portafolioDropdown = document.getElementById("portafolio-dropdown");
  if (portafolioDropdown && !portafolioDropdown.contains(e.target)) {
    togglePortafolioMenu(false);
  }
});

document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    toggleExportMenu(false);
    toggleEstadoMenu(false);
    togglePortafolioMenu(false);
    closeSurveyModal();
  }
});

document.getElementById("btn-edit-export").addEventListener("click", () => {
  toggleExportMenu(false);
  openPptModal();
});

document.getElementById("btn-close-ppt-modal").addEventListener("click", closePptModal);
document.getElementById("btn-cancel-ppt-modal").addEventListener("click", closePptModal);
document.getElementById("ppt-modal").addEventListener("click", (e) => {
  if (e.target.id === "ppt-modal") closePptModal();
});

document.getElementById("btn-ppt-select-all").addEventListener("click", () => {
  state.pptSelected = new Set(state.pptOrder);
  renderPptOrderList();
});

document.getElementById("btn-ppt-select-none").addEventListener("click", () => {
  state.pptSelected = new Set();
  renderPptOrderList();
});

document.getElementById("btn-ppt-reset-order").addEventListener("click", () => {
  state.pptOrder = VIEW_EXPORT_CATALOG.map((v) => v.id);
  state.pptSelected = new Set(state.pptOrder);
  renderPptOrderList();
});

document.getElementById("btn-confirm-ppt-export").addEventListener("click", async (e) => {
  initPptOrderState();
  const chosenIds = state.pptOrder.filter((id) => state.pptSelected.has(id));
  const includeCover = document.getElementById("chk-ppt-cover").checked;
  const includeTables = document.getElementById("chk-ppt-tables").checked;
  const statusEl = document.getElementById("ppt-export-status");

  const ok = await exportViewsToPpt(chosenIds, {
    includeCover,
    includeTables,
    triggerBtn: e.currentTarget,
    statusEl,
  });
  if (ok) {
    setTimeout(() => closePptModal(), 900);
  }
});

document.getElementById("btn-quick-export").addEventListener("click", () => {
  toggleExportMenu(false);
  initPptOrderState();
  const mainBtn = document.getElementById("btn-export-report");
  if (state.activeSection === "all") {
    const chosenIds = state.pptOrder.filter((id) => state.pptSelected.has(id));
    const targetIds = chosenIds.length ? chosenIds : VIEW_EXPORT_CATALOG.map((v) => v.id);
    exportViewsToPpt(targetIds, {
      includeCover: true,
      includeTables: false,
      triggerBtn: mainBtn,
    });
  } else {
    exportViewsToPpt([state.activeSection], {
      includeCover: false,
      includeTables: false,
      triggerBtn: mainBtn,
    });
  }
});

// ==================== UPLOAD & HISTORY ====================

const dropzone = document.getElementById("dropzone");
const inputFile = document.getElementById("input-archivo");
const inputFecha = document.getElementById("input-fecha-corte");
const selectSheet = document.getElementById("select-xlsx-sheet");

inputFecha.value = new Date().toISOString().slice(0, 10);

dropzone.addEventListener("click", () => inputFile.click());
dropzone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropzone.classList.add("dragover");
});
dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
dropzone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropzone.classList.remove("dragover");
  if (e.dataTransfer.files.length) {
    handleFileSelection(e.dataTransfer.files[0]);
  }
});
inputFile.addEventListener("change", () => {
  if (inputFile.files.length) {
    handleFileSelection(inputFile.files[0]);
  }
});
inputFecha.addEventListener("change", () => {
  if (state.selectedFile) previewSelectedFile();
});
selectSheet.addEventListener("change", () => {
  if (state.selectedFile) previewSelectedFile(selectSheet.value);
});

function handleFileSelection(file) {
  state.selectedFile = file;
  document.getElementById("dropzone-label").textContent = `Archivo seleccionado: ${file.name}`;
  previewSelectedFile();
}

async function previewSelectedFile(sheetName = null) {
  if (!state.selectedFile) return;
  const fd = new FormData();
  fd.append("archivo", state.selectedFile);
  fd.append("fecha_corte", inputFecha.value || "");
  if (sheetName) fd.append("sheet_name", sheetName);

  const previewBox = document.getElementById("preview-box");
  const replaceRow = document.getElementById("replace-row");
  const feedback = document.getElementById("upload-feedback");
  const btnSubmit = document.getElementById("btn-submit-upload");
  const sheetRow = document.getElementById("xlsx-sheet-row");

  feedback.classList.add("hidden");

  const res = await fetch("/api/cortes/preview", { method: "POST", body: fd });
  const data = await res.json();

  if (!res.ok) {
    previewBox.classList.add("hidden");
    btnSubmit.disabled = true;
    showFeedback(data.detail || "No se pudo leer el archivo", false);
    return;
  }

  if (data.meta && data.meta.hojas_disponibles) {
    sheetRow.classList.remove("hidden");
    selectSheet.innerHTML = data.meta.hojas_disponibles
      .map((s) => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`)
      .join("");
    selectSheet.value = data.meta.hoja;
  } else {
    sheetRow.classList.add("hidden");
  }

  const nuevasHtml = (data.nuevas_cols_vs_ultimo || []).length
    ? `<div style="margin-top:6px;"><strong>Columnas nuevas vs corte previo:</strong> ${data.nuevas_cols_vs_ultimo
        .map((c) => `<span class="badge-tag badge-new">+ ${escapeHtml(c)}</span>`)
        .join("")}</div>`
    : "";

  const ausentesHtml = (data.ausentes_cols_vs_ultimo || []).length
    ? `<div style="margin-top:6px;"><strong>Columnas no presentes vs corte previo:</strong> ${data.ausentes_cols_vs_ultimo
        .map((c) => `<span class="badge-tag badge-warn">${escapeHtml(c)}</span>`)
        .join("")}</div>`
    : "";

  const reqHtml = (data.missing_required || []).length
    ? `<div style="margin-top:6px; color:#dc2626;"><strong>Faltan obligatorias:</strong> ${data.missing_required.join(", ")}</div>`
    : "";

  previewBox.innerHTML = `
    <div><strong>Vista previa:</strong> ${data.total_filas} filas · ${data.total_columnas} columnas</div>
    <div style="margin-top:4px;">
      <span class="badge-tag badge-info">Formato: ${(data.meta.formato || "csv").toUpperCase()}</span>
      ${data.meta.delimitador ? `<span class="badge-tag badge-info">Separador: "${escapeHtml(data.meta.delimitador)}"</span>` : ""}
      <span class="badge-tag badge-info">AC/CSM detectados: ${data.ac_csm_cols.length}</span>
    </div>
    ${nuevasHtml}
    ${ausentesHtml}
    ${reqHtml}
  `;
  previewBox.classList.remove("hidden");

  replaceRow.classList.toggle("hidden", !data.fecha_existe);
  document.getElementById("chk-reemplazar").checked = false;
  btnSubmit.disabled = (data.missing_required || []).length > 0;
}

document.getElementById("upload-form").addEventListener("submit", async (e) => {
  e.preventDefault();
  if (!state.selectedFile) return;

  const fd = new FormData();
  fd.append("archivo", state.selectedFile);
  fd.append("fecha_corte", inputFecha.value);
  fd.append("reemplazar", document.getElementById("chk-reemplazar").checked ? "true" : "false");
  if (!document.getElementById("xlsx-sheet-row").classList.contains("hidden")) {
    fd.append("sheet_name", selectSheet.value);
  }

  const btn = document.getElementById("btn-submit-upload");
  btn.disabled = true;
  btn.textContent = "Guardando...";

  try {
    const res = await fetch("/api/cortes", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) {
      showFeedback(data.detail || "Error al guardar el corte.", false);
    } else {
      showFeedback(
        `Corte ${data.fecha_corte} guardado (${data.total_filas} filas, ${data.total_columnas} columnas).`,
        true
      );
      state.selectedFile = null;
      inputFile.value = "";
      document.getElementById("dropzone-label").textContent = "Arrastra tu CSV aquí o haz clic para seleccionar";
      document.getElementById("preview-box").classList.add("hidden");
      document.getElementById("replace-row").classList.add("hidden");
      state.prevKey = null;
      state.currKey = null;
      await loadHistory();
    }
  } finally {
    btn.textContent = "Guardar corte en BD local";
  }
});

function showFeedback(msg, ok) {
  const el = document.getElementById("upload-feedback");
  el.textContent = msg;
  el.className = `feedback ${ok ? "ok" : "err"}`;
  el.classList.remove("hidden");
}

function showHistoryFeedback(msg, ok) {
  const el = document.getElementById("history-feedback");
  if (!el) return;
  el.textContent = msg;
  el.className = `feedback ${ok ? "ok" : "err"}`;
  el.classList.remove("hidden");
}

async function loadHistory() {
  const res = await fetch("/api/cortes");
  const data = await res.json();
  const cortes = data.cortes || [];
  document.getElementById("cortes-count-badge").textContent = cortes.length;

  const tbody = document.getElementById("history-tbody");
  if (!cortes.length) {
    tbody.innerHTML = `<tr><td colspan="7" class="muted" style="text-align:center; padding:24px;">No hay cortes guardados aún.</td></tr>`;
    return;
  }

  tbody.innerHTML = cortes
    .map((c) => {
      const isEditing = state.editingCorteId === c.id;
      const fechaCell = isEditing
        ? `<input type="date" class="inline-date-input" id="edit-fecha-${c.id}" value="${escapeHtml(c.fecha_corte)}" />`
        : `<strong>${escapeHtml(c.fecha_corte)}</strong>`;
      const actionCell = isEditing
        ? `<div class="history-actions">
             <button class="btn btn-primary btn-sm" onclick="saveEditFecha(${c.id})">Guardar</button>
             <button class="btn btn-secondary btn-sm" onclick="cancelEditFecha()">Cancelar</button>
           </div>`
        : `<div class="history-actions">
             <button class="btn btn-secondary btn-sm" onclick="startEditFecha(${c.id})">✏️ Editar fecha</button>
             <button class="btn btn-danger btn-sm" onclick="removeCorte(${c.id}, '${escapeHtml(c.fecha_corte)}')">Eliminar</button>
           </div>`;
      return `
      <tr>
        <td>${fechaCell}</td>
        <td>${escapeHtml(c.nombre_archivo)}</td>
        <td class="num">${c.total_filas}</td>
        <td class="num">${c.total_columnas}</td>
        <td class="num">${(c.ac_csm_cols || []).length}</td>
        <td>${escapeHtml(c.fecha_subida)}</td>
        <td>${actionCell}</td>
      </tr>
    `;
    })
    .join("");
}

function startEditFecha(id) {
  state.editingCorteId = id;
  document.getElementById("history-feedback").classList.add("hidden");
  loadHistory();
}

function cancelEditFecha() {
  state.editingCorteId = null;
  loadHistory();
}

async function saveEditFecha(id) {
  const input = document.getElementById(`edit-fecha-${id}`);
  const nuevaFecha = input ? input.value.trim() : "";
  if (!nuevaFecha) {
    showHistoryFeedback("Debes seleccionar una fecha de corte válida.", false);
    return;
  }
  const res = await fetch(`/api/cortes/${id}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ fecha_corte: nuevaFecha }),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    showHistoryFeedback(data.detail || "No se pudo actualizar la fecha de corte.", false);
    return;
  }
  state.editingCorteId = null;
  state.prevKey = null;
  state.currKey = null;
  showHistoryFeedback(`Fecha de corte actualizada a ${data.corte.fecha_corte}.`, true);
  await loadHistory();
}

async function removeCorte(id, fecha) {
  if (!confirm(`¿Eliminar el corte del ${fecha} y todas sus filas? Esta acción no se puede deshacer.`)) {
    return;
  }
  const res = await fetch(`/api/cortes/${id}`, { method: "DELETE" });
  if (res.ok) {
    state.prevKey = null;
    state.currKey = null;
    await loadHistory();
  }
}

document.getElementById("btn-delete-latest").addEventListener("click", async () => {
  if (!confirm("¿Eliminar el último ingreso subido a BD local?")) return;
  const res = await fetch("/api/cortes/ultimo", { method: "DELETE" });
  const data = await res.json();
  if (!res.ok) {
    alert(data.detail || "No hay cortes para eliminar.");
    return;
  }
  showFeedback(`Se eliminó el último ingreso (${data.deleted.fecha_corte} · ${data.deleted.nombre_archivo}).`, true);
  state.prevKey = null;
  state.currKey = null;
  await loadHistory();
});

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const SURVEY_PORTFOLIO_ORDER = [
  { key: "clients", label: "01 Clients Projects" },
  { key: "sap", label: "02 SAP Projects" },
  { key: "staffing", label: "03 Staffing Services" },
  { key: "inhouse", label: "04 HH In-house Projects" },
  { key: "cell", label: "05 Cell Initiatives" },
  { key: "__ALL__", label: "Portafolio Completo (Todos)" },
];

let surveyLinksDraft = {};

function showSurveyLinksFeedback(message, isOk) {
  const el = document.getElementById("survey-links-feedback");
  if (!el) return;
  el.textContent = message;
  el.className = `feedback ${isOk ? "ok" : "err"}`;
  el.classList.remove("hidden");
}

function renderSurveyLinksList() {
  const listEl = document.getElementById("survey-links-list");
  if (!listEl) return;
  listEl.innerHTML = SURVEY_PORTFOLIO_ORDER.map(({ key, label }) => {
    const val = surveyLinksDraft[key] || "";
    return `
      <div class="survey-link-row">
        <label class="survey-link-label" title="${escapeHtml(label)}">${escapeHtml(label)}</label>
        <input type="url" class="survey-url-input" data-key="${escapeHtml(key)}" value="${escapeHtml(val)}" placeholder="https://..." />
      </div>
    `;
  }).join("");

  listEl.querySelectorAll(".survey-url-input").forEach((inp) => {
    inp.addEventListener("input", (ev) => {
      const k = ev.target.dataset.key;
      if (k) surveyLinksDraft[k] = ev.target.value;
    });
  });
}

async function loadSurveyLinks() {
  try {
    const res = await fetch("/api/survey-links");
    if (!res.ok) return;
    const data = await res.json();
    surveyLinksDraft = { ...(data.links || {}) };
    renderSurveyLinksList();
  } catch {
    // Non-blocking on initial load
  }
}

function openSurveyModal() {
  const modal = document.getElementById("survey-modal");
  if (!modal) return;
  const fb = document.getElementById("survey-links-feedback");
  if (fb) fb.classList.add("hidden");
  loadSurveyLinks().then(() => {
    modal.classList.remove("hidden");
  });
}

function closeSurveyModal() {
  const modal = document.getElementById("survey-modal");
  if (modal) modal.classList.add("hidden");
}

document.getElementById("btn-open-survey-modal")?.addEventListener("click", openSurveyModal);
document.getElementById("btn-close-survey-modal")?.addEventListener("click", closeSurveyModal);
document.getElementById("btn-cancel-survey-modal")?.addEventListener("click", closeSurveyModal);
document.getElementById("survey-modal")?.addEventListener("click", (e) => {
  if (e.target.id === "survey-modal") closeSurveyModal();
});

const surveyForm = document.getElementById("survey-links-form");
if (surveyForm) {
  surveyForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const cleaned = {};
    SURVEY_PORTFOLIO_ORDER.forEach(({ key }) => {
      cleaned[key] = String(surveyLinksDraft[key] || "").trim();
    });
    const res = await fetch("/api/survey-links", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ links: cleaned }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      showSurveyLinksFeedback(data.detail || "No se pudieron guardar los enlaces.", false);
      return;
    }
    surveyLinksDraft = { ...(data.links || {}) };
    renderSurveyLinksList();
    showSurveyLinksFeedback("Enlaces guardados correctamente.", true);
  });
}

// Initial load
(async function init() {
  await loadHistory();
  await loadSurveyLinks();
  await loadDashboard();
})();
