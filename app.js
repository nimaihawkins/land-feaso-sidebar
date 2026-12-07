/* ============================================================================
 * Land Feaso — Context-Sensitive Office.js Sidebar (v0.4)
 * Fast (<1-2s) deterministic updates, instant bottom-tab auto-switching,
 * typeable steppers, Populate Lots from Revenue, and full Setup controls.
 * ============================================================================ */

let inExcel = false;
let isV19Decoupled = true;
let isV20LinkedLots = true;
let activeSheetName = "Setup";
let sheetIdToName = new Map();
let pendingDeal = null;
let pendingFileName = "";
let selectedHorizon = 120;
let selectedMode = "FEASIBILITY";
let calcTimer = null;
let busy = false;
let currentSelectors = {};
let currentNStages = 10;
let currentNSuper = 0;
let currentNLoans = 0;

const $ = (id) => document.getElementById(id);

const COST_SECTIONS = {
  prof:  { label: "Professional", gCell: "C68",   rCell: "C69",   rStart: 71,   maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  notesCol: "V", fundCol: "Q", gKey: "prof_g",  rKey: "prof_r",  gLbl: "Global" },
  civil: { label: "Civil",        gCell: "C375",  rCell: "C376",  rStart: 378,  maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  notesCol: "V", fundCol: "Q", gKey: "civil_g", rKey: "civil_r", gLbl: "Global" },
  stat:  { label: "Statutory",    gCell: "C682",  rCell: "C683",  rStart: 685,  maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  notesCol: "V", fundCol: "Q", gKey: "stat_g",  rKey: "stat_r",  gLbl: "Global" },
  bond:  { label: "Bonds",        gCell: "C1062", rCell: "C1063", rStart: 1065, maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  notesCol: "V", fundCol: "Q", gKey: "bond_g",  rKey: "bond_r",  gLbl: "Global" },
  land:  { label: "Land Tranches",gCell: "C8",    rCell: null,    rStart: 10,   maxRows: 20,  multiStage: false, minG: 1, maxG: 20,  notesCol: null,fundCol: null,gKey: "land",    rKey: null,      gLbl: "Tranches" },
  acq:   { label: "Acquisition",  gCell: "C35",   rCell: null,    rStart: 37,   maxRows: 20,  multiStage: false, minG: 2, maxG: 20,  notesCol: "Q", fundCol: null,gKey: "acq",     rKey: null,      gLbl: "Rows" },
  mkt:   { label: "Marketing",    gCell: "C989",  rCell: null,    rStart: 991,  maxRows: 30,  multiStage: false, minG: 2, maxG: 30,  notesCol: "V", fundCol: "Q", gKey: "mkt",     rKey: null,      gLbl: "Rows" },
  hold:  { label: "Holding",      gCell: "C1025", rCell: null,    rStart: 1027, maxRows: 30,  multiStage: false, minG: 4, maxG: 30,  notesCol: "V", fundCol: "Q", gKey: "hold",    rKey: null,      gLbl: "Rows" },
};

// ---------- Boot Initialization ----------

Office.onReady((info) => {
  inExcel = info.host === Office.HostType.Excel;
  wireUI();

  if (inExcel) {
    refreshDashboard();
    attachWorkbookListeners();
    window.addEventListener("focus", () => syncActiveTabQuick());
  } else {
    $("preview-banner").classList.remove("hidden");
    $("project-subtitle").textContent = "Standalone preview (not inside Excel)";
    renderPreviewSample();
    setActiveContext("Setup");
  }
});

function wireUI() {
  $("btn-refresh").addEventListener("click", () => refreshDashboard());
  $("btn-solve-rlv-setup").addEventListener("click", () => solveRLV());
  $("btn-solve-rlv-def").addEventListener("click", () => solveRLV());

  $("health-toggle").addEventListener("click", () => {
    const list = $("health-list");
    const open = list.classList.toggle("hidden") === false;
    $("health-toggle").setAttribute("aria-expanded", String(open));
    $("health-chevron").classList.toggle("open", open);
  });

  // Setup: Export / Import JSON
  $("btn-export").addEventListener("click", () => exportDealJSON());

  const dz = $("dropzone");
  const fi = $("file-input");
  dz.addEventListener("click", () => fi.click());
  dz.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fi.click(); }
  });
  dz.addEventListener("dragover", (e) => { e.preventDefault(); dz.classList.add("dragover"); });
  dz.addEventListener("dragleave", () => dz.classList.remove("dragover"));
  dz.addEventListener("drop", (e) => {
    e.preventDefault();
    dz.classList.remove("dragover");
    if (e.dataTransfer.files && e.dataTransfer.files[0]) stageImportFile(e.dataTransfer.files[0]);
  });
  fi.addEventListener("change", (e) => {
    if (e.target.files && e.target.files[0]) {
      stageImportFile(e.target.files[0]);
      fi.value = "";
    }
  });

  $("btn-confirm-import").addEventListener("click", () => {
    if (pendingDeal) importDealJSON(pendingDeal);
  });
  $("btn-cancel-import").addEventListener("click", () => {
    pendingDeal = null;
    pendingFileName = "";
    $("import-confirm").classList.add("hidden");
    $("diff-box").classList.add("hidden");
  });

  // Setup: Structure, Mode & Contingency
  $("btn-stg-minus").addEventListener("click", () => nudgeInput("in-stages", -1, 1, 50));
  $("btn-stg-plus").addEventListener("click", () => nudgeInput("in-stages", +1, 1, 50));
  $("in-stages").addEventListener("keydown", (e) => { if (e.key === "Enter") applyStructure(); });
  $("btn-h120").addEventListener("click", () => setHorizonToggle(120));
  $("btn-h240").addEventListener("click", () => setHorizonToggle(240));
  $("btn-mode-feas").addEventListener("click", () => setModeToggle("FEASIBILITY"));
  $("btn-mode-live").addEventListener("click", () => setModeToggle("LIVE"));
  $("btn-apply-struct").addEventListener("click", () => applyStructure());

  // Costs: Cost Line Manager (typeable inputs + -/+ buttons + Apply)
  $("sel-cost-sec").addEventListener("change", () => renderCostMgrState());
  $("btn-g-minus").addEventListener("click", () => {
    const sp = COST_SECTIONS[$("sel-cost-sec").value];
    nudgeInput("in-g-cnt", -1, sp.minG, sp.maxG);
    applyCostLinesFromInputs();
  });
  $("btn-g-plus").addEventListener("click", () => {
    const sp = COST_SECTIONS[$("sel-cost-sec").value];
    nudgeInput("in-g-cnt", +1, sp.minG, sp.maxG);
    applyCostLinesFromInputs();
  });
  $("btn-r-minus").addEventListener("click", () => {
    const maxR = Math.floor(250 / Math.max(1, currentNStages));
    nudgeInput("in-r-cnt", -1, 0, maxR);
    applyCostLinesFromInputs();
  });
  $("btn-r-plus").addEventListener("click", () => {
    const maxR = Math.floor(250 / Math.max(1, currentNStages));
    nudgeInput("in-r-cnt", +1, 0, maxR);
    applyCostLinesFromInputs();
  });
  $("in-g-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applyCostLinesFromInputs(); });
  $("in-r-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applyCostLinesFromInputs(); });
  $("btn-apply-cost-lines").addEventListener("click", () => applyCostLinesFromInputs());
  $("btn-sync-costs").addEventListener("click", () => syncSingleSheet("Costs"));

  // Costs: Critical Path Timing
  $("btn-timing-costs").addEventListener("click", () => $("confirm-timing-costs").classList.toggle("hidden"));
  $("btn-timing-costs-no").addEventListener("click", () => $("confirm-timing-costs").classList.add("hidden"));
  $("btn-timing-costs-yes").addEventListener("click", () => {
    $("confirm-timing-costs").classList.add("hidden");
    linkTimingFromCriticalPath("all");
  });

  // Critical Path Tab
  $("btn-timing-cp").addEventListener("click", () => $("confirm-timing-cp").classList.toggle("hidden"));
  $("btn-timing-cp-no").addEventListener("click", () => $("confirm-timing-cp").classList.add("hidden"));
  $("btn-timing-cp-yes").addEventListener("click", () => {
    $("confirm-timing-cp").classList.add("hidden");
    linkTimingFromCriticalPath("all");
  });
  $("btn-sync-cp").addEventListener("click", () => syncSingleSheet("Critical Path"));

  // Revenue Tab (typeable Superlots + -/+ + Apply)
  $("btn-sup-minus").addEventListener("click", () => { nudgeInput("in-sup-cnt", -1, 0, 50); applySuperlots($("in-sup-cnt").value); });
  $("btn-sup-plus").addEventListener("click", () => { nudgeInput("in-sup-cnt", +1, 0, 50); applySuperlots($("in-sup-cnt").value); });
  $("in-sup-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applySuperlots($("in-sup-cnt").value); });
  $("btn-apply-sup").addEventListener("click", () => applySuperlots($("in-sup-cnt").value));
  $("btn-pop-rev-lots").addEventListener("click", () => populateRevenueFromLots());
  $("btn-timing-rev").addEventListener("click", () => linkTimingFromCriticalPath("revenue"));

  // Loans Tab (typeable Facilities + -/+ + Apply)
  $("btn-ln-minus").addEventListener("click", () => { nudgeInput("in-ln-cnt", -1, 0, 20); applyLoans($("in-ln-cnt").value); });
  $("btn-ln-plus").addEventListener("click", () => { nudgeInput("in-ln-cnt", +1, 0, 20); applyLoans($("in-ln-cnt").value); });
  $("in-ln-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applyLoans($("in-ln-cnt").value); });
  $("btn-apply-ln").addEventListener("click", () => applyLoans($("in-ln-cnt").value));
  $("btn-sync-loans").addEventListener("click", () => syncLayoutOnly());

  // Lots Tab (Native Filter Reset + Populate Lots from Revenue)
  $("btn-clear-lots-filter").addEventListener("click", () => clearSheetAutoFilter("Lots"));
  $("btn-pop-lots-rev").addEventListener("click", () => $("confirm-pop-lots").classList.toggle("hidden"));
  $("btn-pop-lots-no").addEventListener("click", () => $("confirm-pop-lots").classList.add("hidden"));
  $("btn-pop-lots-yes").addEventListener("click", () => {
    $("confirm-pop-lots").classList.add("hidden");
    populateLotsFromRevenue();
  });

  // Actuals Tab
  $("btn-clear-act-filter").addEventListener("click", () => clearSheetAutoFilter("Actuals"));

  // Default Panel
  $("btn-sync-layout-def").addEventListener("click", () => syncLayoutOnly());
  $("btn-goto-setup").addEventListener("click", () => jumpToSheet("Setup"));

  // Jump To Tab Grid
  $("nav-grid").addEventListener("click", (e) => {
    const btn = e.target.closest(".nav-btn");
    if (btn && btn.dataset.sheet) jumpToSheet(btn.dataset.sheet);
  });
}

function nudgeInput(id, delta, minV, maxV) {
  const el = $(id);
  const cur = parseInt(el.value, 10);
  const base = Number.isFinite(cur) ? cur : minV;
  const next = Math.max(minV, Math.min(maxV, base + delta));
  el.value = String(next);
  return next;
}

// ---------- FIXED: RELIABLE BOTTOM-TAB AUTO-SWITCHING ----------

async function attachWorkbookListeners() {
  // 1. Register worksheets.onActivated in its OWN isolated block so nothing can block it!
  try {
    await Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load("items/id,items/name");
      sheets.onActivated.add(handleSheetActivated);
      await ctx.sync();
      sheetIdToName.clear();
      for (const s of sheets.items) sheetIdToName.set(s.id, s.name);
    });
  } catch (_) {}

  // 2. Register worksheets.onCalculated (on WorksheetCollection, NOT Workbook!) in its own block
  try {
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.onCalculated.add(() => {
        if (busy) return;
        clearTimeout(calcTimer);
        calcTimer = setTimeout(() => refreshKpisOnly(), 700);
      });
      await ctx.sync();
    });
  } catch (_) {}
}

async function handleSheetActivated(eventArgs) {
  if (eventArgs && eventArgs.worksheetId) {
    const cachedName = sheetIdToName.get(eventArgs.worksheetId);
    if (cachedName) {
      setActiveContext(cachedName);
      return;
    }
    try {
      await Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(eventArgs.worksheetId);
        ws.load("id,name");
        await ctx.sync();
        sheetIdToName.set(ws.id, ws.name);
        setActiveContext(ws.name);
      });
      return;
    } catch (_) {}
  }
  syncActiveTabQuick();
}

async function syncActiveTabQuick() {
  if (!inExcel || busy) return;
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getActiveWorksheet();
      ws.load("id,name");
      await ctx.sync();
      sheetIdToName.set(ws.id, ws.name);
      if (ws.name !== activeSheetName) setActiveContext(ws.name);
    });
  } catch (_) {}
}

function setActiveContext(sheetName) {
  activeSheetName = sheetName || "Setup";
  $("active-tab-pill").textContent = activeSheetName;

  for (const id of ["ctx-setup", "ctx-costs", "ctx-cp", "ctx-revenue", "ctx-loans", "ctx-lots", "ctx-actuals", "ctx-default"]) {
    $(id).classList.add("hidden");
  }

  const map = {
    "Setup": "ctx-setup",
    "Costs": "ctx-costs",
    "Critical Path": "ctx-cp",
    "Revenue": "ctx-revenue",
    "Loans": "ctx-loans",
    "Lots": "ctx-lots",
    "Actuals": "ctx-actuals",
  };
  const targetId = map[activeSheetName] || "ctx-default";
  $(targetId).classList.remove("hidden");
  if (targetId === "ctx-default") $("ctx-default-sheet").textContent = activeSheetName;

  for (const btn of $("nav-grid").querySelectorAll(".nav-btn")) {
    btn.classList.toggle("active", btn.dataset.sheet === activeSheetName);
  }
}

// ---------- Formatting, Error & Formula Helpers ----------

function friendlyErr(err) {
  const msg = String((err && err.message) || err || "Unknown error");
  if (msg.toLowerCase().includes("cell-editing") || msg.includes("InvalidOperationInCellEditMode")) {
    return "Excel is still editing a cell — press Enter or Esc in the grid, then try again.";
  }
  return msg;
}

function fmtCurrency(v) {
  if (v === null || v === undefined || v === "" || typeof v === "string") return v || "—";
  const n = Number(v);
  if (!Number.isFinite(n)) return "—";
  const abs = Math.abs(n);
  const sign = n < 0 ? "-" : "";
  if (abs >= 1e6) return `${sign}$${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}$${(abs / 1e3).toFixed(0)}k`;
  return `${sign}$${Math.round(abs).toLocaleString("en-AU")}`;
}

function fmtSignedCurrency(v) {
  const n = Number(v);
  if (!Number.isFinite(n) || Math.abs(n) < 1) return "$0";
  return (n > 0 ? "+" : "") + fmtCurrency(n);
}

function fmtPercent(v) {
  if (v === null || v === undefined || v === "" || typeof v === "string") return v || "—";
  const n = Number(v);
  if (!Number.isFinite(n)) return "—";
  return `${(n * 100).toFixed(1)}%`;
}

function excelSerialToIso(ser) {
  if (ser === null || ser === undefined || ser === "" || typeof ser !== "number") return null;
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(ser) * 86400000);
  return d.toISOString().slice(0, 10);
}

function isoToExcelSerial(iso) {
  if (!iso || typeof iso !== "string" || iso.length < 10) return "";
  const [y, m, d] = iso.slice(0, 10).split("-").map(Number);
  if (!y || !m || !d) return "";
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
}

function nowExcelSerial() {
  const now = new Date();
  const localMs = now.getTime() - now.getTimezoneOffset() * 60000;
  return (localMs - Date.UTC(1899, 11, 30)) / 86400000;
}

function idxToCol(n) {
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function sanitizeFileName(name) {
  return (name || "Deal_Export")
    .replace(/[\\/:*?"<>|,]/g, "")
    .trim()
    .replace(/\s+/g, "_")
    .replace(/_+/g, "_") || "Deal_Export";
}

function isBlank(v) {
  return v === null || v === undefined || v === "";
}

function normRowFormula(val, rn) {
  if (typeof val !== "string" || !val.startsWith("=")) return val;
  const parts = val.split(/("[^"]*")/);
  const pat = new RegExp(`(?<![A-Za-z0-9_!])(\\$?[A-Z]{1,2})${rn}\\b`, "g");
  for (let i = 0; i < parts.length; i += 2) {
    parts[i] = parts[i].replace(pat, "$1{R}");
  }
  return parts.join("");
}

function expandRowFormula(val, rn) {
  if (val === null || val === undefined) return "";
  if (typeof val === "string" && val.startsWith("=") && rn > 0) {
    return val.replace(/\{R\}/g, String(rn));
  }
  return val;
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
}

function setStatus(msg, tone = "") {
  const el = $("status-bar");
  el.className = "status" + (tone ? ` ${tone}` : "");
  $("status-text").textContent = msg;
  el.classList.remove("hidden");
}

function setHorizonToggle(h) {
  selectedHorizon = Number(h) >= 240 ? 240 : 120;
  $("btn-h120").classList.toggle("active", selectedHorizon === 120);
  $("btn-h240").classList.toggle("active", selectedHorizon === 240);
}

function setModeToggle(m) {
  selectedMode = String(m || "FEASIBILITY").toUpperCase() === "LIVE" ? "LIVE" : "FEASIBILITY";
  $("btn-mode-feas").classList.toggle("active", selectedMode === "FEASIBILITY");
  $("btn-mode-live").classList.toggle("active", selectedMode === "LIVE");
}

function safeSuspend(app) {
  try { app.suspendScreenUpdatingUntilNextSync(); } catch (_) {}
  try { app.suspendApiCalculationUntilNextSync(); } catch (_) {}
}

function protectOptsFor(sheetName) {
  const isFilter = sheetName === "Lots" || sheetName === "Actuals";
  return {
    allowFormatColumns: true,
    allowFormatRows: true,
    allowEditObjects: true,
    allowAutoFilter: isFilter,
    allowSort: isFilter,
  };
}

async function unprotectSheets(ctx, sheetNames) {
  const sheets = sheetNames.map((nm) => {
    const s = ctx.workbook.worksheets.getItem(nm);
    s.load("name");
    s.protection.load("protected");
    return s;
  });
  await ctx.sync();
  const reprot = [];
  for (const s of sheets) {
    if (s.protection.protected) {
      reprot.push(s);
      try { s.protection.unprotect(); } catch (_) {}
    }
  }
  await ctx.sync();
  return reprot;
}

async function reprotectSheets(ctx, sheets) {
  for (const s of sheets) {
    try {
      s.protection.protect(protectOptsFor(s.name));
    } catch (_) {
      try { s.protection.protect({ allowFormatColumns: true, allowFormatRows: true }); } catch (__) {}
    }
  }
  await ctx.sync();
}

// Fast deterministic row-hiding helper (avoids forcing calc & reading U2:U1376!)
function hideBlockRange(ws, rStart, activeCount, capacity) {
  const act = Math.max(0, Math.min(capacity, activeCount));
  if (act > 0) ws.getRange(`${rStart}:${rStart + act - 1}`).rowHidden = false;
  if (act < capacity) ws.getRange(`${rStart + act}:${rStart + capacity - 1}`).rowHidden = true;
}

// ---------- 1. LIVE DASHBOARD & ULTRA-LIGHT KPI REFRESH ----------

async function refreshKpisOnly() {
  if (!inExcel || busy) return;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const wsRLV = ctx.workbook.worksheets.getItem("RLV");

      const rChecksLbl = wsSet.getRange("F5:F14").load("values");
      const rChecksVal = wsSet.getRange("L5:L15").load("values");
      const rLots = wsSum.getRange("E19").load("values");
      const rKpiMain = wsSum.getRange("H41:H44").load("values");
      const rPeakEq = wsSum.getRange("I48").load("values");
      const rPeakDebt = wsSum.getRange("I52").load("values");
      const rRlvStatus = wsRLV.getRange("E15").load("values");
      await ctx.sync();

      renderKpisAndChecks(
        Number(rLots.values[0][0]) || 0,
        rKpiMain.values,
        rPeakEq.values[0][0],
        rPeakDebt.values[0][0],
        String(rRlvStatus.values[0][0] || ""),
        rChecksLbl.values,
        rChecksVal.values
      );
    });
  } catch (_) {}
}

function renderKpisAndChecks(lots, kpiMain, peakEq, peakDebt, rlvSt, checksLbl, checksVal) {
  $("meta-pills").textContent = `${lots.toLocaleString("en-AU")} lots · ${currentNStages} stg · ${selectedHorizon}m`;
  $("kpi-profit").textContent = fmtCurrency(kpiMain[0][0]);
  $("kpi-margin").textContent = fmtPercent(kpiMain[1][0]);
  $("kpi-rlv").textContent = fmtCurrency(kpiMain[2][0]);
  $("kpi-irr").textContent = fmtPercent(kpiMain[3][0]);
  $("kpi-equity").textContent = fmtCurrency(peakEq);
  $("kpi-debt").textContent = fmtCurrency(peakDebt);

  $("rlv-flag").textContent = rlvSt.toLowerCase().includes("out of date")
    ? "STALE"
    : rlvSt.toLowerCase().includes("not solved")
      ? "UNSOLVED"
      : "";

  let passed = 0;
  const items = [];
  for (let i = 0; i < 10; i++) {
    const label = String(checksLbl[i][0] || `Check ${i + 1}`);
    const ok = checksVal[i][0] === true || checksVal[i][0] === 1;
    if (ok) passed++;
    items.push({ label, ok });
  }
  const overall = String(checksVal[10][0] || (passed === 10 ? "OK" : "REVIEW")).toUpperCase();
  const allOk = passed === 10 && overall === "OK";

  $("health-dot").className = `dot ${allOk ? "dot-ok" : "dot-warn"}`;
  $("health-badge").className = `badge ${allOk ? "badge-ok" : "badge-warn"}`;
  $("health-badge").textContent = `${passed}/10 ${allOk ? "OK" : "REVIEW"}`;

  const listEl = $("health-list");
  listEl.innerHTML = "";
  for (const it of items) {
    const row = document.createElement("div");
    row.className = "check-item" + (it.ok ? "" : " fail");
    const dot = document.createElement("span");
    dot.className = "dot " + (it.ok ? "dot-ok" : "dot-warn");
    const txt = document.createElement("span");
    txt.textContent = it.label;
    row.appendChild(dot);
    row.appendChild(txt);
    listEl.appendChild(row);
  }
}

async function refreshDashboard(silent = false) {
  if (!inExcel) return;
  try {
    await Excel.run(async (ctx) => {
      const wsActive = ctx.workbook.worksheets.getActiveWorksheet().load("id,name");
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsLn = ctx.workbook.worksheets.getItem("Loans");
      const wsRLV = ctx.workbook.worksheets.getItem("RLV");

      const rProbeC = wsC.getRange("S121").load("formulas");
      const rProbeR = wsR.getRange("E7").load("formulas");
      const rName = wsSet.getRange("C5").load("values");
      const rStages = wsSet.getRange("H20").load("values");
      const rHoriz = wsSet.getRange("C17").load("values");
      const rMode = wsSet.getRange("C20").load("values");
      const rContMeth = wsSet.getRange("C38").load("values");
      const rChecksLbl = wsSet.getRange("F5:F14").load("values");
      const rChecksVal = wsSet.getRange("L5:L15").load("values");

      const rSuper = wsR.getRange("F60").load("values");
      const rLoans = wsLn.getRange("D4").load("values");
      const rLots = wsSum.getRange("E19").load("values");
      const rKpiMain = wsSum.getRange("H41:H44").load("values");
      const rPeakEq = wsSum.getRange("I48").load("values");
      const rPeakDebt = wsSum.getRange("I52").load("values");
      const rRlvStatus = wsRLV.getRange("E15").load("values");

      const selCells = {
        land: wsC.getRange("C8").load("values"),
        acq: wsC.getRange("C35").load("values"),
        prof_g: wsC.getRange("C68").load("values"),
        prof_r: wsC.getRange("C69").load("values"),
        civil_g: wsC.getRange("C375").load("values"),
        civil_r: wsC.getRange("C376").load("values"),
        stat_g: wsC.getRange("C682").load("values"),
        stat_r: wsC.getRange("C683").load("values"),
        mkt: wsC.getRange("C989").load("values"),
        hold: wsC.getRange("C1025").load("values"),
        bond_g: wsC.getRange("C1062").load("values"),
        bond_r: wsC.getRange("C1063").load("values"),
      };

      await ctx.sync();

      sheetIdToName.set(wsActive.id, wsActive.name);
      setActiveContext(wsActive.name);

      const f121 = String(rProbeC.formulas[0][0] || "");
      const fE7 = String(rProbeR.formulas[0][0] || "");
      isV19Decoupled = f121.includes("$C$69") && !f121.includes("$C$68");
      isV20LinkedLots = fE7.startsWith("=") && fE7.toUpperCase().includes("SETUP!L22");
      $("tpl-ver").textContent = isV20LinkedLots ? "v20" : isV19Decoupled ? "v19" : "v18";

      const projName = String(rName.values[0][0] || "").trim();
      const nStages = Number(rStages.values[0][0]) || 10;
      const horizon = Number(rHoriz.values[0][0]) || 120;
      const mode = String(rMode.values[0][0] || "FEASIBILITY");
      const contMeth = String(rContMeth.values[0][0] || "% of project costs (excl. land)");
      const nSuper = Number(rSuper.values[0][0]) || 0;
      const nLoans = Number(rLoans.values[0][0]) || 0;

      currentNStages = nStages;
      currentNSuper = nSuper;
      currentNLoans = nLoans;
      currentSelectors = {};
      for (const [k, rg] of Object.entries(selCells)) {
        currentSelectors[k] = Number(rg.values[0][0]) || 0;
      }
      renderCostMgrState();
      $("in-sup-cnt").value = String(nSuper);
      $("in-ln-cnt").value = String(nLoans);
      $("in-stages").value = String(nStages);
      setHorizonToggle(horizon);
      setModeToggle(mode);
      const selCM = $("sel-cont-meth");
      if ([...selCM.options].some((o) => o.value === contMeth)) selCM.value = contMeth;

      $("project-subtitle").textContent = projName || "Blank Template";

      renderKpisAndChecks(
        Number(rLots.values[0][0]) || 0,
        rKpiMain.values,
        rPeakEq.values[0][0],
        rPeakDebt.values[0][0],
        String(rRlvStatus.values[0][0] || ""),
        rChecksLbl.values,
        rChecksVal.values
      );
    });
  } catch (err) {
    if (!silent) setStatus(`Refresh warning: ${friendlyErr(err)}`, "err");
  }
}

function renderCostMgrState() {
  const key = $("sel-cost-sec").value;
  const spec = COST_SECTIONS[key];
  const gVal = currentSelectors[spec.gKey] ?? 0;
  $("lbl-g-stepper").textContent = spec.gLbl || "Global";
  const inG = $("in-g-cnt");
  inG.min = String(spec.minG);
  inG.max = String(spec.maxG);
  inG.value = String(gVal);

  const inR = $("in-r-cnt");
  if (spec.multiStage) {
    const rVal = currentSelectors[spec.rKey] ?? 0;
    const maxR = Math.floor(250 / Math.max(1, currentNStages));
    inR.min = "0";
    inR.max = String(maxR);
    inR.value = String(rVal);
    inR.disabled = false;
    $("stage-stepper").classList.remove("disabled");
    const used = gVal + currentNStages * rVal;
    $("cost-sec-meta").textContent = `${used}/300 rows`;
  } else {
    inR.value = "";
    inR.placeholder = "—";
    inR.disabled = true;
    $("stage-stepper").classList.add("disabled");
    $("cost-sec-meta").textContent = `${gVal}/${spec.maxG}`;
  }
}

function renderPreviewSample() {
  $("tpl-ver").textContent = "v20";
  $("health-dot").className = "dot dot-ok";
  $("health-badge").className = "badge badge-ok";
  $("health-badge").textContent = "10/10 OK";
  $("meta-pills").textContent = "Preview · 10 stg · 120m";
  $("kpi-profit").textContent = "$0";
  $("kpi-margin").textContent = "0.0%";
  $("kpi-irr").textContent = "n/a";
  $("kpi-rlv").textContent = "Not solved";
  $("kpi-equity").textContent = "$0";
  $("kpi-debt").textContent = "$0";
  $("in-stages").value = "10";
  currentSelectors = { land: 2, acq: 5, prof_g: 10, prof_r: 6, civil_g: 6, civil_r: 5, stat_g: 0, stat_r: 6, mkt: 6, hold: 6, bond_g: 2, bond_r: 2 };
  currentNStages = 10;
  currentNSuper = 0;
  currentNLoans = 11;
  $("in-sup-cnt").value = "0";
  $("in-ln-cnt").value = "11";
  renderCostMgrState();
  setHorizonToggle(120);
  setModeToggle("FEASIBILITY");
}

// ---------- 2. FAST (<1-2s) COST LINE MANAGER ----------

async function applyCostLinesFromInputs() {
  if (!inExcel) { setStatus("Open inside Excel to update cost rows.", "err"); return; }
  if (busy) return;

  const key = $("sel-cost-sec").value;
  const spec = COST_SECTIONS[key];
  const reqG = parseInt($("in-g-cnt").value, 10);
  const reqR = spec.multiStage ? parseInt($("in-r-cnt").value, 10) : 0;

  if (!Number.isFinite(reqG) || reqG < spec.minG || reqG > spec.maxG) {
    setStatus(`${spec.gLbl} count must be between ${spec.minG} and ${spec.maxG}.`, "err");
    return;
  }
  if (spec.multiStage && (!Number.isFinite(reqR) || reqR < 0 || currentNStages * reqR > 250)) {
    setStatus(`Per-stage rows must be 0–${Math.floor(250 / Math.max(1, currentNStages))} for ${currentNStages} stages.`, "err");
    return;
  }

  busy = true;
  const t0 = performance.now();
  setStatus(`Updating ${spec.label}...`);

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");

      // Fast Path A: non-staged section OR v19/v20 decoupled Global-only change -> 1 single sync, <0.5s!
      const oldG = currentSelectors[spec.gKey] ?? 0;
      const oldR = spec.multiStage ? (currentSelectors[spec.rKey] ?? 0) : 0;

      if (!spec.multiStage || (isV19Decoupled && reqR === oldR)) {
        safeSuspend(app);
        try { wsC.protection.unprotect(); } catch (_) {}
        wsC.getRange(spec.gCell).values = [[reqG]];
        const cap = spec.multiStage ? 50 : spec.maxRows;
        hideBlockRange(wsC, spec.rStart, reqG, cap);
        try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
        await ctx.sync();

        // Incremental recalc of ONLY dirty dependents
        app.calculate(Excel.CalculationType.recalculate);
        await ctx.sync();
        return;
      }

      // Fast Path B: Stage row count changed (or legacy v18 packed layout)
      // Read ONLY the rows we actually need to shift!
      const rNStg = wsSet.getRange("H20").load("values");
      const rGCell = wsC.getRange(spec.gCell).load("values");
      const rRCell = wsC.getRange(spec.rCell).load("values");
      await ctx.sync();

      const nStages = Number(rNStg.values[0][0]) || 10;
      currentNStages = nStages;
      const curG = Number(rGCell.values[0][0]) || 0;
      const curR = Number(rRCell.values[0][0]) || 0;
      if (nStages * reqR > 250) {
        throw new Error(`Capacity exceeded: max ${Math.floor(250 / Math.max(1, nStages))} rows/stage for ${nStages} stages.`);
      }

      const rStart = spec.rStart;
      // On v19/v20 decoupled, NEVER read or overwrite Global rows (0..49)! Only touch Stage rows!
      const readStartOffset = isV19Decoupled ? 50 : 0;
      const oldSpan = isV19Decoupled ? (nStages * curR) : (curG + nStages * curR);
      const newSpan = isV19Decoupled ? (nStages * reqR) : (reqG + nStages * reqR);
      const touchCount = Math.min(300 - readStartOffset, Math.max(oldSpan, newSpan));

      if (touchCount > 0) {
        const wR1 = rStart + readStartOffset;
        const wR2 = wR1 + touchCount - 1;
        const rgB = wsC.getRange(`B${wR1}:B${wR2}`).load("formulas");
        const rgDG = wsC.getRange(`D${wR1}:G${wR2}`).load("formulas");
        const rgIL = wsC.getRange(`I${wR1}:L${wR2}`).load("formulas");
        const rgQ = wsC.getRange(`Q${wR1}:Q${wR2}`).load("formulas");
        const rgV = wsC.getRange(`V${wR1}:V${wR2}`).load("formulas");
        await ctx.sync();

        const extractRow = (idx0) => {
          const rn = wR1 + idx0;
          return {
            b: normRowFormula(rgB.formulas[idx0][0], rn),
            dg: rgDG.formulas[idx0].map((v) => normRowFormula(v, rn)),
            il: rgIL.formulas[idx0].map((v) => normRowFormula(v, rn)),
            q: normRowFormula(rgQ.formulas[idx0][0], rn),
            v: normRowFormula(rgV.formulas[idx0][0], rn),
          };
        };
        const emptyRow = () => ({ b: "", dg: ["", "", "", ""], il: ["", "", "N", "Y"], q: "", v: "" });

        const globals = [];
        if (!isV19Decoupled) {
          for (let i = 0; i < curG; i++) globals.push(i < touchCount ? extractRow(i) : emptyRow());
        }
        const stgBaseOld = isV19Decoupled ? 0 : curG;
        const stagesData = [];
        for (let s = 0; s < nStages; s++) {
          const arr = [];
          for (let k = 0; k < curR; k++) {
            const idx0 = stgBaseOld + s * curR + k;
            arr.push(idx0 < touchCount ? extractRow(idx0) : emptyRow());
          }
          stagesData.push(arr);
        }

        const outB = Array.from({ length: touchCount }, () => [""]);
        const outDG = Array.from({ length: touchCount }, () => ["", "", "", ""]);
        const outIL = Array.from({ length: touchCount }, () => ["", "", "N", "Y"]);
        const outQ = Array.from({ length: touchCount }, () => [""]);
        const outV = Array.from({ length: touchCount }, () => [""]);

        const putRow = (idx0, obj) => {
          if (idx0 < 0 || idx0 >= touchCount) return;
          const rn = wR1 + idx0;
          outB[idx0][0] = expandRowFormula(obj.b, rn);
          outDG[idx0] = obj.dg.map((v) => expandRowFormula(v, rn));
          outIL[idx0] = obj.il.map((v) => expandRowFormula(v, rn));
          outQ[idx0][0] = expandRowFormula(obj.q, rn);
          outV[idx0][0] = expandRowFormula(obj.v, rn);
        };

        if (!isV19Decoupled) {
          for (let i = 0; i < reqG; i++) putRow(i, i < globals.length ? globals[i] : emptyRow());
        }
        const stgBaseNew = isV19Decoupled ? 0 : reqG;
        for (let s = 0; s < nStages; s++) {
          for (let k = 0; k < reqR; k++) {
            putRow(stgBaseNew + s * reqR + k, k < stagesData[s].length ? stagesData[s][k] : emptyRow());
          }
        }

        safeSuspend(app);
        try { wsC.protection.unprotect(); } catch (_) {}
        wsC.getRange(spec.gCell).values = [[reqG]];
        wsC.getRange(spec.rCell).values = [[reqR]];
        wsC.getRange(`B${wR1}:B${wR2}`).formulas = outB;
        wsC.getRange(`D${wR1}:G${wR2}`).formulas = outDG;
        wsC.getRange(`I${wR1}:L${wR2}`).formulas = outIL;
        wsC.getRange(`Q${wR1}:Q${wR2}`).formulas = outQ;
        wsC.getRange(`V${wR1}:V${wR2}`).formulas = outV;
      } else {
        safeSuspend(app);
        try { wsC.protection.unprotect(); } catch (_) {}
        wsC.getRange(spec.gCell).values = [[reqG]];
        wsC.getRange(spec.rCell).values = [[reqR]];
      }

      // Deterministic show/hide — zero U2:U1376 read!
      if (isV19Decoupled) {
        hideBlockRange(wsC, rStart, reqG, 50);
        hideBlockRange(wsC, rStart + 50, nStages * reqR, 250);
      } else {
        hideBlockRange(wsC, rStart, reqG + nStages * reqR, 300);
      }
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();

      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    currentSelectors[spec.gKey] = reqG;
    if (spec.multiStage) currentSelectors[spec.rKey] = reqR;
    renderCostMgrState();
    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(`${spec.label} updated (${spec.multiStage ? `${reqG}G / ${reqR} per stg` : `${reqG} rows`}) in ${sec}s`, "ok");
  } catch (err) {
    setStatus(`Cost update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 3. FAST (<1s) SUPERLOTS & LOANS MANAGERS ----------

async function applySuperlots(rawVal) {
  if (!inExcel) { setStatus("Open inside Excel to change Superlots.", "err"); return; }
  if (busy) return;
  const nextVal = parseInt(rawVal, 10);
  if (!Number.isFinite(nextVal) || nextVal < 0 || nextVal > 50) {
    setStatus("Superlots must be between 0 and 50.", "err");
    return;
  }
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting Superlots to ${nextVal}...`);
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      safeSuspend(app);
      try { wsR.protection.unprotect(); } catch (_) {}
      wsR.getRange("F60").values = [[nextVal]];
      hideBlockRange(wsR, 62, nextVal, 50);
      try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
      await ctx.sync();
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });
    currentNSuper = nextVal;
    $("in-sup-cnt").value = String(nextVal);
    setStatus(`Superlots set to ${nextVal} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
  } catch (err) {
    setStatus(`Superlots update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyLoans(rawVal) {
  if (!inExcel) { setStatus("Open inside Excel to change debt facilities.", "err"); return; }
  if (busy) return;
  const nextVal = parseInt(rawVal, 10);
  if (!Number.isFinite(nextVal) || nextVal < 0 || nextVal > 20) {
    setStatus("Debt facilities must be between 0 and 20.", "err");
    return;
  }
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting debt facilities to ${nextVal}...`);
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      safeSuspend(app);
      try { wsL.protection.unprotect(); } catch (_) {}
      wsL.getRange("D4").values = [[nextVal]];
      for (const base of [14, 39, 66, 91]) hideBlockRange(wsL, base, nextVal, 20);
      try { wsL.protection.protect(protectOptsFor("Loans")); } catch (_) {}
      await ctx.sync();
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });
    currentNLoans = nextVal;
    $("in-ln-cnt").value = String(nextVal);
    setStatus(`Debt facilities set to ${nextVal} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
  } catch (err) {
    setStatus(`Loans update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 4. LOTS TAB: POPULATE LOTS FROM REVENUE (INITIAL RAPID SETUP) ----------

async function populateLotsFromRevenue() {
  if (!inExcel) { setStatus("Open inside Excel to populate Lots.", "err"); return; }
  if (busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Populating Lots schedule from Revenue averages...");

  try {
    let totalCreated = 0;
    let stagesPop = 0;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const rNStg = wsSet.getRange("H20").load("values");
      const rNames = wsSet.getRange("H22:H71").load("values");
      const rRev = wsR.getRange("E7:G56").load("values");
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));
      let rowsNeeded = 0;
      let stagesWithLots = 0;
      const stageCounts = [];
      for (let s = 0; s < nStages; s++) {
        const cnt = Math.max(0, Math.round(Number(rRev.values[s][0]) || 0));
        stageCounts.push(cnt);
        if (cnt > 0) {
          rowsNeeded += cnt;
          stagesWithLots++;
        }
      }
      if (rowsNeeded <= 0) throw new Error("Revenue / Setup has 0 residential lots. Enter stage lot counts first.");
      if (rowsNeeded + Math.max(0, stagesWithLots - 1) > 1500) {
        throw new Error(`Needs ${rowsNeeded + stagesWithLots - 1} rows, but the Lots schedule holds 1,500 rows max.`);
      }

      // Build bulk 2D arrays matching OreanaModel.PopulateLots (blank separator row between stages)
      const aBF = Array.from({ length: 1500 }, () => ["", "", "", "", ""]);
      const aH = Array.from({ length: 1500 }, () => [""]);
      const aJK = Array.from({ length: 1500 }, () => ["", ""]);

      let p = 0;
      for (let s = 0; s < nStages; s++) {
        const cnt = stageCounts[s];
        if (cnt <= 0) continue;
        const stgName = String(rNames.values[s][0] || `Stage ${s + 1}`).trim();
        const avgSize = isBlank(rRev.values[s][1]) ? "" : rRev.values[s][1];
        const avgPrice = isBlank(rRev.values[s][2]) ? "" : rRev.values[s][2];
        stagesPop++;
        for (let i = 1; i <= cnt; i++) {
          const lotNo = (s + 1) * 1000 + i;
          aBF[p] = [stgName, "", lotNo, avgSize, avgPrice];
          aJK[p] = ["Unsold", ""];
          p++;
          totalCreated++;
        }
        if (p < 1500) p++; // blank spacer row between stages
      }

      safeSuspend(app);
      try { wsLo.protection.unprotect(); } catch (_) {}
      try {
        wsLo.autoFilter.load("enabled");
        await ctx.sync();
        if (wsLo.autoFilter.enabled) wsLo.autoFilter.clearCriteria();
      } catch (_) {}
      safeSuspend(app);
      wsLo.getRange("10:1509").rowHidden = false;
      wsLo.getRange("B10:F1509").values = aBF;
      wsLo.getRange("H10:H1509").values = aH;
      wsLo.getRange("J10:K1509").values = aJK;
      try { wsLo.protection.protect(protectOptsFor("Lots")); } catch (_) {}
      await ctx.sync();

      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(`Populated ${totalCreated.toLocaleString("en-AU")} lots across ${stagesPop} stages in ${sec}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Populate Lots failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function populateRevenueFromLots() {
  if (!inExcel) { setStatus("Open inside Excel to populate from Lots.", "err"); return; }
  if (busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Summarising Lots schedule into Setup & Revenue...");

  try {
    let updatedStages = 0;
    let totalLots = 0;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const rNStg = wsSet.getRange("H20").load("values");
      const rNames = wsSet.getRange("H22:H71").load("values");
      const rSetupLots = wsSet.getRange("L22:L71").load("values");
      const rRevEFG = wsR.getRange("E7:G56").load("formulas");
      const rLots = wsLo.getRange("B10:I1509").load("values");
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));
      const stats = new Map();
      for (const row of rLots.values) {
        const stgName = String(row[0] || "").trim().toLowerCase();
        if (!stgName) continue;
        if (!stats.has(stgName)) stats.set(stgName, { count: 0, areaSum: 0, areaN: 0, priceSum: 0, priceN: 0 });
        const st = stats.get(stgName);
        st.count++;
        const area = Number(row[3]);
        const net = Number(row[7]);
        if (Number.isFinite(area) && area > 0) { st.areaSum += area; st.areaN++; }
        if (Number.isFinite(net) && net > 0) { st.priceSum += net; st.priceN++; }
      }
      if (stats.size === 0) throw new Error("The Lots table is empty.");

      const outSetupL = rSetupLots.values.map((r) => [r[0]]);
      const outRevE = rRevEFG.formulas.map((r) => [r[0]]);
      const outRevFG = rRevEFG.formulas.map((r) => [r[1], r[2]]);

      for (let i = 0; i < nStages; i++) {
        const nm = String(rNames.values[i][0] || `Stage ${i + 1}`).trim().toLowerCase();
        const st = stats.get(nm);
        if (st && st.count > 0) {
          outSetupL[i][0] = st.count;
          outRevE[i][0] = st.count;
          if (st.areaN > 0) outRevFG[i][0] = Math.round(st.areaSum / st.areaN);
          if (st.priceN > 0) outRevFG[i][1] = Math.round(st.priceSum / st.priceN);
          updatedStages++;
          totalLots += st.count;
        }
      }

      safeSuspend(app);
      try { wsSet.protection.unprotect(); } catch (_) {}
      try { wsR.protection.unprotect(); } catch (_) {}
      wsSet.getRange("L22:L71").values = outSetupL;
      if (!isV20LinkedLots) wsR.getRange("E7:E56").formulas = outRevE;
      wsR.getRange("F7:G56").formulas = outRevFG;
      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
      await ctx.sync();

      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    setStatus(`Updated ${updatedStages} stages (${totalLots.toLocaleString("en-AU")} lots) in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Populate failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 5. COMPLETE SETUP STRUCTURE, LIVE MODE & CONTINGENCY APPLY ----------

async function applyStructure() {
  if (!inExcel || busy) return;
  const nStages = parseInt($("in-stages").value, 10);
  if (!Number.isFinite(nStages) || nStages < 1 || nStages > 50) {
    setStatus("No. of stages must be between 1 and 50.", "err");
    return;
  }
  const horizon = selectedHorizon;
  const mode = selectedMode;
  const contMeth = $("sel-cont-meth").value;
  const isLive = mode === "LIVE";
  const isManualCont = contMeth === "Manual";

  busy = true;
  const t0 = performance.now();
  setStatus("Applying Setup changes & syncing sheets...");

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const wsSS = ctx.workbook.worksheets.getItem("Stage Summary");
      const wsAct = ctx.workbook.worksheets.getItem("Actuals");
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");

      // Check staged cost capacity & read current Costs!G64 value for contingency mode toggle
      const rSel = [
        wsC.getRange("C68").load("values"), wsC.getRange("C69").load("values"),
        wsC.getRange("C375").load("values"), wsC.getRange("C376").load("values"),
        wsC.getRange("C682").load("values"), wsC.getRange("C683").load("values"),
        wsC.getRange("C1062").load("values"), wsC.getRange("C1063").load("values"),
      ];
      const rContCell = wsC.getRange("G64").load(["values", "formulas"]);
      await ctx.sync();

      const sel = {
        prof_g: Number(rSel[0].values[0][0]) || 0, prof_r: Number(rSel[1].values[0][0]) || 0,
        civil_g: Number(rSel[2].values[0][0]) || 0, civil_r: Number(rSel[3].values[0][0]) || 0,
        stat_g: Number(rSel[4].values[0][0]) || 0, stat_r: Number(rSel[5].values[0][0]) || 0,
        bond_g: Number(rSel[6].values[0][0]) || 0, bond_r: Number(rSel[7].values[0][0]) || 0,
      };
      for (const [nm, rVal] of [["Professional", sel.prof_r], ["Civil", sel.civil_r], ["Statutory", sel.stat_r], ["Bonds", sel.bond_r]]) {
        if (nStages * rVal > 250) {
          throw new Error(`${nm} rows/stage (${rVal}) × ${nStages} stages exceeds 250 capacity. Reduce ${nm} per-stage rows on Costs first.`);
        }
      }

      const monthSheets = [
        { ws: ctx.workbook.worksheets.getItem("Calc"), nm: "Calc", firstCol: 11 },
        { ws: ctx.workbook.worksheets.getItem("Funding"), nm: "Funding", firstCol: 11 },
        { ws: ctx.workbook.worksheets.getItem("Cashflow"), nm: "Cashflow", firstCol: 11 },
        { ws: ctx.workbook.worksheets.getItem("Loans"), nm: "Loans", firstCol: 11 },
        { ws: ctx.workbook.worksheets.getItem("Gantt"), nm: "Gantt", firstCol: 8 },
      ];

      safeSuspend(app);
      for (const s of [wsSet, wsC, wsR, wsCP, wsSS, ...monthSheets.map((m) => m.ws)]) {
        try { s.protection.unprotect(); } catch (_) {}
      }

      // 1. Write Setup values
      wsSet.getRange("H20").values = [[nStages]];
      wsSet.getRange("C17").values = [[horizon]];
      wsSet.getRange("C20").values = [[mode]];
      wsSet.getRange("C38").values = [[contMeth]];

      // 2. Toggle Live mode columns (Costs!O:P) & Actuals / Cost Report sheet visibility
      wsC.getRange("O:P").columnHidden = !isLive;
      wsAct.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      wsCR.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;

      // 3. Apply Contingency mode (Manual unlocks Costs!G64 as editable value; % restores =Cont_Auto)
      const g64 = wsC.getRange("G64");
      const curF = String(rContCell.formulas[0][0] || "");
      if (isManualCont) {
        if (curF.startsWith("=")) g64.values = [[Number(rContCell.values[0][0]) || 0]];
        g64.format.protection.locked = false;
      } else {
        if (!curF.startsWith("=")) g64.formulas = [["=Cont_Auto"]];
        g64.format.protection.locked = true;
      }

      // 4. Deterministically hide/show stage rows across Costs, Revenue, Critical Path, Stage Summary
      if (isV19Decoupled) {
        hideBlockRange(wsC, 121, nStages * sel.prof_r, 250);
        hideBlockRange(wsC, 428, nStages * sel.civil_r, 250);
        hideBlockRange(wsC, 735, nStages * sel.stat_r, 250);
        hideBlockRange(wsC, 1115, nStages * sel.bond_r, 250);
      }
      hideBlockRange(wsR, 7, nStages, 50);
      hideBlockRange(wsCP, 19, nStages, 50);
      hideBlockRange(wsSS, 6, Math.min(12, nStages), 12);

      // 5. Horizon columns (120m vs 240m)
      const h = Math.max(1, Math.min(240, horizon));
      for (const ms of monthSheets) {
        ms.ws.getRange(`${idxToCol(ms.firstCol)}:${idxToCol(ms.firstCol + h - 1)}`).columnHidden = false;
        if (h < 240) {
          ms.ws.getRange(`${idxToCol(ms.firstCol + h)}:${idxToCol(ms.firstCol + 239)}`).columnHidden = true;
        }
      }

      // Re-protect cleanly in the same batch
      for (const [s, nm] of [
        [wsSet, "Setup"], [wsC, "Costs"], [wsR, "Revenue"], [wsCP, "Critical Path"], [wsSS, "Stage Summary"],
        ...monthSheets.map((m) => [m.ws, m.nm])
      ]) {
        try { s.protection.protect(protectOptsFor(nm)); } catch (_) {}
      }
      await ctx.sync();

      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    currentNStages = nStages;
    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(`Applied (${nStages} stg · ${horizon}m · ${mode}) in ${sec}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Setup update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 6. JS SECANT RLV SOLVER (INCREMENTAL RECALC) ----------

async function solveRLV() {
  if (!inExcel) { setStatus("Open inside Excel to solve RLV.", "err"); return; }
  if (busy) return;
  busy = true;
  $("btn-solve-rlv-setup").disabled = true;
  $("btn-solve-rlv-def").disabled = true;
  const t0 = performance.now();
  setStatus("Solving Residual Land Value (secant solver)...");

  try {
    let resultMsg = "";
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsF = ctx.workbook.worksheets.getItem("Funding");
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsRLV = ctx.workbook.worksheets.getItem("RLV");

      const reprot = await unprotectSheets(ctx, ["Costs", "RLV"]);

      const rPx = wsC.getRange("C4");
      const rPxEx = wsC.getRange("R4");
      const rTgt = wsSet.getRange("C16");
      const rSlope = wsRLV.getRange("E6");
      const rGap = wsF.getRange("E20");
      const rMargin = wsF.getRange("E19");
      const rRev = wsF.getRange("E9");
      const rDevCost = wsF.getRange("E14");

      rPx.load(["formulas", "values"]);
      rPxEx.load("values");
      rTgt.load("values");
      rSlope.load("values");
      rGap.load("values");
      await ctx.sync();

      const origFormula = rPx.formulas[0][0];
      const origNum = Number(rPx.values[0][0]) || 0;
      const tgt = Number(rTgt.values[0][0]) || 0.2;
      let p0 = Number(rPxEx.values[0][0]) || 0;
      const ratio = (p0 > 0 && origNum > 0) ? (origNum / p0) : 1;

      app.calculate(Excel.CalculationType.recalculate);
      rGap.load("values");
      rSlope.load("values");
      await ctx.sync();

      let g0 = Number(rGap.values[0][0]) || 0;
      let slope = Number(rSlope.values[0][0]) || -1.2;
      if (slope >= -0.01) slope = -1.2;

      let runs = 1;
      let p1 = Math.max(0, p0 - g0 / slope);
      let g1 = g0;

      const evalPrice = async (priceEx) => {
        rPx.values = [[priceEx * ratio]];
        app.calculate(Excel.CalculationType.recalculate);
        rGap.load("values");
        rMargin.load("values");
        await ctx.sync();
        runs++;
        return { gap: Number(rGap.values[0][0]) || 0, margin: Number(rMargin.values[0][0]) || 0 };
      };

      try {
        let ev = await evalPrice(p1);
        g1 = ev.gap;
        let m = ev.margin;

        while (Math.abs(g1) >= 500 && runs < 12) {
          if (Math.abs(g1 - g0) < 1) break;
          const p2 = Math.max(0, p1 - g1 * (p1 - p0) / (g1 - g0));
          if (p1 === 0 && p2 === 0) break;
          p0 = p1; g0 = g1; p1 = p2;
          ev = await evalPrice(p1);
          g1 = ev.gap;
          m = ev.margin;
        }

        let stText = "";
        if (p1 <= 0 && m < tgt - 0.0005) {
          stText = "Target margin not achievable even at nil land cost";
        } else if (Math.abs(m - tgt) < 0.001) {
          stText = "Converged (within 0.1% of target)";
        } else {
          stText = `Approximate - margin ${(m * 100).toFixed(1)}% vs target ${(tgt * 100).toFixed(1)}%`;
        }

        wsRLV.getRange("E13").values = [[m]];
        wsRLV.getRange("E14").values = [[p1]];
        wsRLV.getRange("E18").values = [[stText]];
        wsRLV.getRange("E22").values = [[runs]];

        resultMsg = `RLV solved: ${fmtCurrency(p1)} ex GST (${runs} runs · ${((performance.now() - t0) / 1000).toFixed(1)}s)`;
      } finally {
        rPx.formulas = [[origFormula]];
        app.calculate(Excel.CalculationType.recalculate);
        rRev.load("values");
        rDevCost.load("values");
        await ctx.sync();

        wsRLV.getRange("E19").values = [[Number(rRev.values[0][0]) || 0]];
        wsRLV.getRange("E20").values = [[Number(rDevCost.values[0][0]) || 0]];
        wsRLV.getRange("E21").values = [[tgt]];
        wsRLV.getRange("E17").values = [[nowExcelSerial()]];
        await ctx.sync();
        await reprotectSheets(ctx, reprot);
      }
    });

    setStatus(resultMsg || "RLV solved.", "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`RLV solve failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
    $("btn-solve-rlv-setup").disabled = false;
    $("btn-solve-rlv-def").disabled = false;
  }
}

// ---------- 7. LINK TIMING FROM CRITICAL PATH ----------

async function linkTimingFromCriticalPath(scope = "all") {
  if (!inExcel) { setStatus("Open inside Excel to link Critical Path timing.", "err"); return; }
  if (busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Linking timing formulas to Critical Path...");

  try {
    let costCnt = 0;
    let revCnt = 0;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");

      const rNStg = wsSet.getRange("H20").load("values");
      let blocks = [];
      if (scope === "all") {
        blocks = [
          { key: "PROF",  rStart: 71,  rEnd: 370 },
          { key: "CIVIL", rStart: 378, rEnd: 677 },
          { key: "STAT",  rStart: 685, rEnd: 984 },
        ].map((b) => ({
          ...b,
          rgD: wsC.getRange(`D${b.rStart}:D${b.rEnd}`).load("values"),
          rgG: wsC.getRange(`G${b.rStart}:G${b.rEnd}`).load("values"),
          rgS: wsC.getRange(`S${b.rStart}:S${b.rEnd}`).load("values"),
          rgIJ: wsC.getRange(`I${b.rStart}:J${b.rEnd}`).load("formulas"),
        }));
      }
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));

      safeSuspend(app);
      if (scope === "all") { try { wsC.protection.unprotect(); } catch (_) {} }
      try { wsR.protection.unprotect(); } catch (_) {}

      if (scope === "all") {
        for (const blk of blocks) {
          const outIJ = blk.rgIJ.formulas.map((r) => [r[0], r[1]]);
          let dirty = false;
          for (let i = 0; i < outIJ.length; i++) {
            const rn = blk.rStart + i;
            const stg = Number(blk.rgS.values[i][0]);
            const hasContent = !isBlank(blk.rgD.values[i][0]) || !isBlank(blk.rgG.values[i][0]);
            if (!Number.isFinite(stg) || !hasContent) continue;

            if (stg >= 1) {
              if (blk.key === "PROF") {
                outIJ[i] = [`=N(INDEX(Prog_ProfStart,$S${rn}))`, `=N(INDEX(Prog_ProfSpan,$S${rn}))`];
              } else if (blk.key === "CIVIL") {
                outIJ[i] = [`=N(INDEX(Prog_CivStart,$S${rn}))`, `=N(INDEX(Prog_CivSpan,$S${rn}))`];
              } else {
                outIJ[i] = [`=N(INDEX(Prog_StatM,$S${rn}))`, 1];
              }
              dirty = true;
              costCnt++;
            } else if (stg === 0 && (blk.key === "PROF" || blk.key === "CIVIL")) {
              outIJ[i] = blk.key === "PROF"
                ? ["=INDEX(Prog_ProfStart,1)", "=INDEX(Prog_ProfSpan,1)"]
                : ["=INDEX(Prog_CivStart,1)", "=INDEX(Prog_CivSpan,1)"];
              dirty = true;
              costCnt++;
            }
          }
          if (dirty) wsC.getRange(`I${blk.rStart}:J${blk.rEnd}`).formulas = outIJ;
        }
      }

      const revJ = [], revL = [];
      for (let s = 1; s <= nStages; s++) {
        const rn = 6 + s;
        revJ.push([`=N(INDEX(Prog_PreSale,$B${rn}))`]);
        revL.push([`=N(INDEX(Prog_Settle,$B${rn}))`]);
        revCnt++;
      }
      wsR.getRange(`J7:J${6 + nStages}`).formulas = revJ;
      wsR.getRange(`L7:L${6 + nStages}`).formulas = revL;

      if (scope === "all") { try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {} }
      try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
      await ctx.sync();

      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(
      scope === "revenue"
        ? `Linked ${revCnt} Revenue stages to Critical Path in ${sec}s`
        : `Linked ${costCnt} cost rows & ${revCnt} Revenue stages in ${sec}s`,
      "ok"
    );
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Critical Path link failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 8. AUTOFILTER CLEAR ----------

async function clearSheetAutoFilter(sheetName) {
  if (!inExcel) { setStatus(`Preview: would clear AutoFilters on ${sheetName}.`); return; }
  if (busy) return;
  busy = true;
  setStatus(`Clearing filters on ${sheetName}...`);
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(sheetName);
      try { ws.protection.unprotect(); } catch (_) {}
      ws.autoFilter.load("enabled");
      await ctx.sync();
      if (ws.autoFilter.enabled) {
        ws.autoFilter.clearCriteria();
      } else {
        ws.autoFilter.apply(ws.getRange(sheetName === "Lots" ? "B9:K1509" : "B7:P5007"));
      }
      try { ws.protection.protect(protectOptsFor(sheetName)); } catch (_) {}
      await ctx.sync();
    });
    setStatus(`All ${sheetName} filters cleared.`, "ok");
  } catch (err) {
    setStatus(`Filter reset failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 9. SHARED WORKBOOK READER (EXPORT & PRE-IMPORT DIFF) ----------

async function readWorkbookDeal(ctx) {
  const wsSet = ctx.workbook.worksheets.getItem("Setup");
  const wsC = ctx.workbook.worksheets.getItem("Costs");
  const wsR = ctx.workbook.worksheets.getItem("Revenue");
  const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
  const wsL = ctx.workbook.worksheets.getItem("Loans");
  const wsLo = ctx.workbook.worksheets.getItem("Lots");
  const wsA = ctx.workbook.worksheets.getItem("Actuals");
  const wsCR = ctx.workbook.worksheets.getItem("Cost Report");

  const wbProps = ctx.workbook.load("name");
  const rProbe = wsC.getRange("S121").load("formulas");
  const sSetupCD = wsSet.getRange("C5:D58").load("formulas");
  const sSetupNStg = wsSet.getRange("H20").load("values");
  const sSetupStg = wsSet.getRange("H22:M71").load(["formulas", "values"]);
  const sActM = wsCR.getRange("D5").load("formulas");

  const cPrice = wsC.getRange("C4").load("formulas");
  const cSelCells = [
    wsC.getRange("C8"), wsC.getRange("C35"), wsC.getRange("C68"), wsC.getRange("C69"),
    wsC.getRange("C375"), wsC.getRange("C376"), wsC.getRange("C682"), wsC.getRange("C683"),
    wsC.getRange("C989"), wsC.getRange("C1025"), wsC.getRange("C1062"), wsC.getRange("C1063")
  ];
  cSelCells.forEach((r) => r.load("values"));

  const cLand = wsC.getRange("B10:H30").load("formulas");
  const cAcq = wsC.getRange("B37:Q56").load("formulas");
  const cCont = wsC.getRange("I64:Q64").load("formulas");
  const cProf = wsC.getRange("B71:V370").load("formulas");
  const cCiv = wsC.getRange("B378:V677").load("formulas");
  const cStat = wsC.getRange("B685:V984").load("formulas");
  const cMkt = wsC.getRange("B993:V1020").load("formulas");
  const cHoldOvr = wsC.getRange("G1028:G1030").load("formulas");
  const cHold = wsC.getRange("B1031:V1056").load("formulas");
  const cBond = wsC.getRange("B1065:V1364").load("formulas");

  const rRevStg = wsR.getRange("E7:R56").load(["formulas", "values"]);
  const rNSup = wsR.getRange("F60").load("values");
  const rRevSup = wsR.getRange("C62:R111").load("formulas");

  const rCPAssump = wsCP.getRange("G5:G14").load("formulas");
  const rCPOvr = wsCP.getRange("F19:G68").load("formulas");

  const rLnHead = wsL.getRange("D4:D6").load("formulas");
  const rLnBase = wsL.getRange("K9:IP9").load("formulas");
  const rLnTop = wsL.getRange("C14:S33").load("formulas");
  const rLnBot = wsL.getRange("D39:R58").load("formulas");
  const rLnUseOvr = wsL.getRange("D174").load("formulas");
  const rLnFinOvr = wsL.getRange("D177:E416").load("formulas");

  const rLots = wsLo.getRange("B10:K1509").load("values");
  const rAct = wsA.getRange("C8:I5007").load("values");

  await ctx.sync();

  const f121 = String(rProbe.formulas[0][0] || "");
  const decoupled = f121.includes("$C$69") && !f121.includes("$C$68");
  isV19Decoupled = decoupled;

  const clean = (v) => (isBlank(v) ? null : v);
  const getCD = (rn, colIdx = 0) => clean(sSetupCD.formulas[rn - 5][colIdx]);
  const nStages = Number(sSetupNStg.values[0][0]) || 10;
  const nSuper = Number(rNSup.values[0][0]) || 0;
  const nLoans = Number(rLnHead.formulas[0][0]) || 0;

  const sel = {
    land: Number(cSelCells[0].values[0][0]) || 2,
    acq: Number(cSelCells[1].values[0][0]) || 5,
    prof_g: Number(cSelCells[2].values[0][0]) || 0,
    prof_r: Number(cSelCells[3].values[0][0]) || 0,
    civil_g: Number(cSelCells[4].values[0][0]) || 0,
    civil_r: Number(cSelCells[5].values[0][0]) || 0,
    stat_g: Number(cSelCells[6].values[0][0]) || 0,
    stat_r: Number(cSelCells[7].values[0][0]) || 0,
    mkt: Number(cSelCells[8].values[0][0]) || 2,
    hold: Number(cSelCells[9].values[0][0]) || 4,
    bond_g: Number(cSelCells[10].values[0][0]) || 0,
    bond_r: Number(cSelCells[11].values[0][0]) || 0,
  };

  const stagesSetup = [];
  for (let i = 0; i < nStages; i++) {
    const item = { idx: i + 1, name: clean(sSetupStg.formulas[i][0]) };
    const lv = clean(sSetupStg.values[i][4]);
    if (lv !== null) item.lots = lv;
    const mFormula = sSetupStg.formulas[i][5];
    if (!isBlank(mFormula) && !(typeof mFormula === "string" && mFormula.startsWith("="))) {
      item.nda = mFormula;
    }
    stagesSetup.push(item);
  }

  const readSingleRow = (row, rn, idx, hasFund, notesIdx) => {
    const item = { idx };
    const pairs = [
      ["gl", 0], ["desc", 2], ["qty_basis", 3], ["qty", 4],
      ["amt", 5], ["start_m", 7], ["span", 8], ["scurve", 9], ["esc", 10]
    ];
    if (hasFund) pairs.push(["fund_stg", 15]);
    if (notesIdx !== null) pairs.push(["notes", notesIdx]);
    let any = false;
    for (const [k, ci] of pairs) {
      const v = normRowFormula(row[ci], rn);
      if (!isBlank(v)) { item[k] = v; any = true; }
    }
    return any ? item : null;
  };

  const readMultiCostRows = (mat, rStart, gCnt, rCnt) => {
    const out = [];
    for (let i = 0; i < gCnt; i++) {
      const item = readSingleRow(mat[i], rStart + i, i + 1, true, 20);
      if (item) out.push(item);
    }
    const stageCount = Math.min(250, nStages * rCnt);
    const stageOffset = decoupled ? 50 : gCnt;
    for (let j = 0; j < stageCount; j++) {
      const matIdx = stageOffset + j;
      if (matIdx >= mat.length) break;
      const item = readSingleRow(mat[matIdx], rStart + matIdx, gCnt + j + 1, true, 20);
      if (item) out.push(item);
    }
    return out;
  };

  const readSimpleCostRows = (mat, rStart, count, hasFund, notesIdx) => {
    const out = [];
    for (let i = 0; i < Math.min(count, mat.length); i++) {
      const item = readSingleRow(mat[i], rStart + i, i + 1, hasFund, notesIdx);
      if (item) out.push(item);
    }
    return out;
  };

  const landTranches = [];
  for (let i = 0; i < sel.land; i++) {
    const row = cLand.formulas[i];
    const t = { idx: i + 1 };
    for (const [k, ci] of [["gl", 0], ["desc", 2], ["type", 3], ["pct", 4], ["amt", 5], ["month", 6]]) {
      if (!isBlank(row[ci])) t[k] = row[ci];
    }
    landTranches.push(t);
  }
  const lbRow = cLand.formulas[20];

  const revStages = [];
  for (let i = 0; i < nStages; i++) {
    const rn = 7 + i;
    const rowF = rRevStg.formulas[i];
    const rowV = rRevStg.values[i];
    const st = { idx: i + 1 };
    if (!isBlank(rowV[0])) st.lots = rowV[0];
    for (const [k, ci] of [
      ["avg_size", 1], ["avg_price", 2], ["presale_m", 5],
      ["settle_m", 7], ["settle_span", 8], ["m1_settle_pct", 10], ["esc", 11], ["gl", 13]
    ]) {
      const v = normRowFormula(rowF[ci], rn);
      if (!isBlank(v)) st[k] = v;
    }
    revStages.push(st);
  }

  const revSuperlots = [];
  for (let i = 0; i < nSuper; i++) {
    const rn = 62 + i;
    const row = rRevSup.formulas[i];
    const sl = { idx: i + 1 };
    for (const [k, ci] of [
      ["name", 0], ["area_ha", 2], ["price_ex_gst", 4], ["presale_m", 7],
      ["settle_m", 9], ["settle_span", 10], ["m1_settle_pct", 12], ["esc", 13], ["gl", 15]
    ]) {
      const v = normRowFormula(row[ci], rn);
      if (!isBlank(v)) sl[k] = v;
    }
    revSuperlots.push(sl);
  }

  const cpAssump = {};
  for (const [k, ri] of [
    ["presale_m", 0], ["sales_rate", 1], ["presale_pct", 2], ["const_m", 3],
    ["da_m", 4], ["cs_m", 5], ["prof_pct", 7], ["stat_m_prior", 8], ["buf_m", 9]
  ]) {
    if (!isBlank(rCPAssump.formulas[ri][0])) cpAssump[k] = rCPAssump.formulas[ri][0];
  }
  const cpOvrs = [];
  for (let i = 0; i < nStages; i++) {
    const da = rCPOvr.formulas[i][0], co = rCPOvr.formulas[i][1];
    if (!isBlank(da) || !isBlank(co)) {
      const o = { idx: i + 1 };
      if (!isBlank(da)) o.da_ovr = da;
      if (!isBlank(co)) o.const_ovr = co;
      cpOvrs.push(o);
    }
  }

  const baseRateOvrs = {};
  for (let m = 0; m < 240; m++) {
    const v = rLnBase.formulas[0][m];
    if (!isBlank(v) && String(v).toUpperCase() !== "=$D$6") baseRateOvrs[String(m + 1)] = v;
  }

  const facilities = [];
  for (let i = 0; i < nLoans; i++) {
    const t = rLnTop.formulas[i], b = rLnBot.formulas[i];
    const fac = { idx: i + 1 };
    for (const [k, ci] of [
      ["name", 0], ["type", 1], ["security", 2], ["limit_test", 3],
      ["land_val_method", 4], ["manual_land_val", 5], ["esc_land", 6],
      ["lcr", 11], ["lvr", 14], ["fixed_limit", 16]
    ]) if (!isBlank(t[ci])) fac[k] = t[ci];
    for (const [k, ci] of [
      ["rate_basis", 0], ["margin", 1], ["line_fee", 3], ["estab_fee_pct", 4],
      ["estab_fee_fixed", 5], ["cap_int_fees", 6], ["eq_in_pct", 7],
      ["surplus_to_eq", 8], ["refi_head", 9], ["commence_m", 11],
      ["mature_m", 12], ["qps_cover", 13], ["qps_manual_m", 14]
    ]) if (!isBlank(b[ci])) fac[k] = b[ci];
    facilities.push(fac);
  }

  const finOvrs = [];
  for (let m = 0; m < 240; m++) {
    const iv = rLnFinOvr.formulas[m][0], fv = rLnFinOvr.formulas[m][1];
    if (!isBlank(iv) || !isBlank(fv)) {
      finOvrs.push({ month: m + 1, interest: isBlank(iv) ? 0 : iv, fees: isBlank(fv) ? 0 : fv });
    }
  }

  const lots = [];
  for (let i = 0; i < rLots.values.length; i++) {
    const r = rLots.values[i];
    const arr = [r[0], r[1], r[2], r[3], r[4], r[6], r[8], r[9]].map(clean);
    if (arr.some((x) => x !== null)) lots.push(arr);
  }

  const actuals = [];
  for (let i = 0; i < rAct.values.length; i++) {
    const r = rAct.values[i];
    const arr = r.slice(0, 7).map(clean);
    if (arr.some((x) => x !== null)) {
      if (typeof arr[1] === "number") arr[1] = excelSerialToIso(arr[1]);
      actuals.push(arr);
    }
  }

  return {
    meta: {
      schema_version: "1.0",
      exported_at: new Date().toISOString().slice(0, 19),
      source_workbook: wbProps.name || "Workbook.xlsx",
    },
    setup: {
      project_name: getCD(5), project_ref: getCD(6), state: getCD(7), address: getCD(8),
      project_type: getCD(9), option: getCD(10), status: getCD(11), prepared_by: getCD(12),
      start_date: excelSerialToIso(getCD(13)), site_area_ha: getCD(14), nda_ha: getCD(15),
      target_margin: getCD(16), horizon_months: getCD(17), project_mode: getCD(20),
      num_stages: nStages, actuals_to_month: clean(sActM.formulas[0][0]),
      cost_esc_rate: getCD(25), cost_esc_start_m: getCD(26), rev_esc_rate: getCD(27), rev_esc_start_m: getCD(28),
      gst_treatment: getCD(31), ms_val_override: getCD(33), gst_lag_months: getCD(34),
      cont_method: getCD(38), cont_rate: getCD(39), resi_comm_at: getCD(42, 0), resi_comm_rate: getCD(42, 1),
      super_comm_at: getCD(43, 0), super_comm_rate: getCD(43, 1), lt_val_override: getCD(47),
      wa_mrit: getCD(50), cr_val_override: getCD(56), cr_rate: getCD(58), stages: stagesSetup,
    },
    costs: {
      land_price_inc_gst: clean(cPrice.formulas[0][0]),
      selectors: sel,
      land_tranches: landTranches,
      land_balance: { gl: clean(lbRow[0]), desc: clean(lbRow[2]), month: clean(lbRow[6]) },
      acq_duty: {
        calc_start_m: clean(cAcq.formulas[0][7]),
        override_amt: clean(cAcq.formulas[1][5]),
        override_start_m: clean(cAcq.formulas[1][7]),
        override_notes: clean(cAcq.formulas[1][15]),
      },
      acq_rows: readSimpleCostRows(cAcq.formulas.slice(2), 39, Math.max(0, sel.acq - 2), false, 15),
      contingency: {
        start_m: clean(cCont.formulas[0][0]), span: clean(cCont.formulas[0][1]),
        scurve: clean(cCont.formulas[0][2]), esc: clean(cCont.formulas[0][3]), notes: clean(cCont.formulas[0][8]),
      },
      prof_rows: readMultiCostRows(cProf.formulas, 71, sel.prof_g, sel.prof_r),
      civil_rows: readMultiCostRows(cCiv.formulas, 378, sel.civil_g, sel.civil_r),
      stat_rows: readMultiCostRows(cStat.formulas, 685, sel.stat_g, sel.stat_r),
      mkt_rows: readSimpleCostRows(cMkt.formulas, 993, Math.max(0, sel.mkt - 2), true, 20),
      hold_overrides: { lt_override: clean(cHoldOvr.formulas[0][0]), cr_override: clean(cHoldOvr.formulas[2][0]) },
      hold_rows: readSimpleCostRows(cHold.formulas, 1031, Math.max(0, sel.hold - 4), true, 20),
      bond_rows: readMultiCostRows(cBond.formulas, 1065, sel.bond_g, sel.bond_r),
    },
    revenue: { stages: revStages, num_superlots: nSuper, superlots: revSuperlots },
    critical_path: { assumptions: cpAssump, overrides: cpOvrs },
    loans: {
      num_loans: nLoans, debt_preferred: clean(rLnHead.formulas[1][0]),
      default_base_rate: clean(rLnHead.formulas[2][0]), use_override: clean(rLnUseOvr.formulas[0][0]),
      base_rate_overrides: baseRateOvrs, facilities, finance_overrides: finOvrs,
    },
    lots,
    actuals,
  };
}

// ---------- 10. EXPORT & PRE-IMPORT DIFF / IMPORT DEAL JSON ----------

async function exportDealJSON() {
  if (!inExcel) { setStatus("Open inside Excel to export the active workbook.", "err"); return; }
  if (busy) return;
  busy = true;
  $("btn-export").disabled = true;
  setStatus("Reading deal inputs from workbook...");

  try {
    const deal = await Excel.run((ctx) => readWorkbookDeal(ctx));
    const jsonText = JSON.stringify(deal, null, 2);
    const fname = `${sanitizeFileName(deal.setup.project_name)}_Deal.json`;
    triggerDownload(fname, jsonText);
    setStatus(`Exported ${fname} (${(jsonText.length / 1024).toFixed(1)} KB · ${deal.setup.num_stages} stg · ${deal.lots.length} lots)`, "ok");
  } catch (err) {
    setStatus(`Export failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
    $("btn-export").disabled = false;
  }
}

function triggerDownload(filename, text) {
  const blob = new Blob([text], { type: "application/json;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function estimateCostBlockTotal(deal, rowsKey, gKey, rKey) {
  const rows = (deal.costs && deal.costs[rowsKey]) || [];
  const sel = (deal.costs && deal.costs.selectors) || {};
  const gCnt = Number(sel[gKey]) || 0;
  const rCnt = Number(sel[rKey]) || 0;
  const revStages = (deal.revenue && deal.revenue.stages) || [];
  const totLots = revStages.reduce((a, s) => a + (Number(s.lots) || 0), 0);

  let total = 0;
  for (const row of rows) {
    const amt = Number(row.amt);
    if (!Number.isFinite(amt)) continue;
    let qty = 1;
    if (String(row.qty_basis || "").toLowerCase() === "per lot") {
      if (gKey && rKey && Number(row.idx) > gCnt && rCnt > 0) {
        const stgIdx = Math.floor((Number(row.idx) - gCnt - 1) / rCnt);
        qty = Number((revStages[stgIdx] || {}).lots) || 0;
      } else {
        qty = totLots;
      }
    } else if (Number.isFinite(Number(row.qty))) {
      qty = Number(row.qty);
    }
    total += qty * amt;
  }
  return total;
}

function diffCostRows(curRows, newRows) {
  const norm = (r) => {
    const o = {};
    for (const k of ["gl", "desc", "qty_basis", "qty", "amt", "start_m", "span", "scurve", "esc", "fund_stg", "notes"]) {
      if (r[k] !== undefined && r[k] !== null && r[k] !== "") o[k] = r[k];
    }
    return JSON.stringify(o);
  };
  const m1 = new Map((curRows || []).filter((r) => r.desc || r.amt).map((r) => [r.idx, norm(r)]));
  const m2 = new Map((newRows || []).filter((r) => r.desc || r.amt).map((r) => [r.idx, norm(r)]));
  let added = 0, removed = 0, modified = 0;
  for (const [k, v] of m2) {
    if (!m1.has(k)) added++;
    else if (m1.get(k) !== v) modified++;
  }
  for (const k of m1.keys()) if (!m2.has(k)) removed++;
  return { added, removed, modified, totalChanges: added + removed + modified };
}

function computeDealDiff(curDeal, newDeal) {
  const rows = [];
  const sameJson = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

  let setupChg = 0;
  const s1 = curDeal.setup || {}, s2 = newDeal.setup || {};
  for (const k of new Set([...Object.keys(s1), ...Object.keys(s2)])) {
    if (!sameJson(s1[k], s2[k])) setupChg++;
  }
  rows.push({ sec: "Setup", changed: setupChg > 0, detail: setupChg ? `${setupChg} field${setupChg > 1 ? "s" : ""} changed` : "Unchanged" });

  const lp1 = Number(curDeal.costs?.land_price_inc_gst) || 0;
  const lp2 = Number(newDeal.costs?.land_price_inc_gst) || 0;
  const landSame = sameJson(curDeal.costs?.land_price_inc_gst, newDeal.costs?.land_price_inc_gst) &&
    sameJson(curDeal.costs?.land_tranches, newDeal.costs?.land_tranches) &&
    sameJson(curDeal.costs?.land_balance, newDeal.costs?.land_balance);
  rows.push({ sec: "Land Price", changed: !landSame, detail: landSame ? "Unchanged" : `${fmtSignedCurrency(lp2 - lp1)} (${fmtCurrency(lp2)})` });

  for (const [label, key, gKey, rKey] of [
    ["Professional", "prof_rows", "prof_g", "prof_r"],
    ["Civil", "civil_rows", "civil_g", "civil_r"],
    ["Statutory", "stat_rows", "stat_g", "stat_r"],
    ["Mkt / Hold / Acq", null, null, null],
    ["Bonds", "bond_rows", "bond_g", "bond_r"],
  ]) {
    if (key === null) {
      const tot = diffCostRows(curDeal.costs?.acq_rows, newDeal.costs?.acq_rows).totalChanges +
        diffCostRows(curDeal.costs?.mkt_rows, newDeal.costs?.mkt_rows).totalChanges +
        diffCostRows(curDeal.costs?.hold_rows, newDeal.costs?.hold_rows).totalChanges;
      rows.push({ sec: label, changed: tot > 0, detail: tot ? `${tot} line${tot > 1 ? "s" : ""} changed` : "Unchanged" });
      continue;
    }
    const d = diffCostRows(curDeal.costs?.[key], newDeal.costs?.[key]);
    const delta = estimateCostBlockTotal(newDeal, key, gKey, rKey) - estimateCostBlockTotal(curDeal, key, gKey, rKey);
    const parts = [];
    if (d.modified) parts.push(`${d.modified} mod`);
    if (d.added) parts.push(`+${d.added}`);
    if (d.removed) parts.push(`-${d.removed}`);
    if (Math.abs(delta) >= 1) parts.push(fmtSignedCurrency(delta));
    rows.push({ sec: label, changed: d.totalChanges > 0 || Math.abs(delta) >= 1, detail: parts.length ? parts.join(" · ") : "Unchanged" });
  }

  const revSame = sameJson(curDeal.revenue, newDeal.revenue);
  rows.push({ sec: "Revenue", changed: !revSame, detail: revSame ? "Unchanged" : `${(newDeal.revenue?.stages || []).length} stages updated` });

  const cpSame = sameJson(curDeal.critical_path, newDeal.critical_path);
  rows.push({ sec: "Critical Path", changed: !cpSame, detail: cpSame ? "Unchanged" : "Timing modified" });

  const lnSame = sameJson(curDeal.loans, newDeal.loans);
  rows.push({ sec: "Loans", changed: !lnSame, detail: lnSame ? "Unchanged" : `${newDeal.loans?.num_loans || 0} facilities` });

  const lotsSame = sameJson(curDeal.lots, newDeal.lots);
  const lotsDelta = (newDeal.lots || []).length - (curDeal.lots || []).length;
  rows.push({ sec: "Lots", changed: !lotsSame, detail: lotsSame ? "Unchanged" : `${(newDeal.lots || []).length} lots (${lotsDelta >= 0 ? "+" : ""}${lotsDelta})` });

  return rows;
}

async function stageImportFile(file) {
  const reader = new FileReader();
  reader.onload = async () => {
    try {
      const parsed = JSON.parse(String(reader.result || ""));
      if (!parsed || !parsed.setup || !parsed.costs || !parsed.revenue) {
        setStatus("Not a valid Land Feaso Deal JSON file (missing setup/costs/revenue).", "err");
        return;
      }
      pendingDeal = parsed;
      pendingFileName = file.name;
      const name = parsed.setup.project_name || "(Untitled Deal)";
      const stg = parsed.setup.num_stages || (parsed.setup.stages || []).length || 0;
      const lns = (parsed.loans && parsed.loans.num_loans) || 0;
      const lts = (parsed.lots || []).length;

      $("import-summary").innerHTML =
        `<strong>${escapeHtml(name)}</strong><br>` +
        `${stg} stages · ${lns} loans · ${lts.toLocaleString("en-AU")} lots · ${parsed.setup.horizon_months || 120}m`;
      $("import-confirm").classList.remove("hidden");

      const diffBox = $("diff-box");
      if (inExcel) {
        diffBox.innerHTML = `<div class="diff-title">Comparing against open workbook...</div>`;
        diffBox.classList.remove("hidden");
        try {
          const curDeal = await Excel.run((ctx) => readWorkbookDeal(ctx));
          const isBlankWb = !curDeal.setup.project_name && (curDeal.lots || []).length === 0;
          if (isBlankWb) {
            diffBox.innerHTML = `<div class="diff-title">Pre-Import Check</div>` +
              `<div class="diff-row"><span class="diff-sec">Target</span><span class="diff-detail same">Blank template (clean hydration)</span></div>`;
          } else {
            const diffRows = computeDealDiff(curDeal, parsed);
            const chgCnt = diffRows.filter((r) => r.changed).length;
            let html = `<div class="diff-title">Pre-Import Diff (${chgCnt} section${chgCnt === 1 ? "" : "s"} changed)</div>`;
            for (const r of diffRows) {
              html += `<div class="diff-row"><span class="diff-sec">${escapeHtml(r.sec)}</span>` +
                `<span class="diff-detail ${r.changed ? "changed" : "same"}">${escapeHtml(r.detail)}</span></div>`;
            }
            diffBox.innerHTML = html;
          }
        } catch (diffErr) {
          diffBox.innerHTML = `<div class="diff-title">Pre-Import Diff unavailable (${escapeHtml(friendlyErr(diffErr))})</div>`;
        }
      } else {
        diffBox.classList.add("hidden");
      }

      setStatus(`Review diff for ${file.name}, then click Load Into Workbook.`);
    } catch (err) {
      setStatus(`Could not parse JSON: ${err.message}`, "err");
    }
  };
  reader.readAsText(file, "utf-8");
}

async function importDealJSON(deal) {
  if (!inExcel || busy) return;
  busy = true;
  $("btn-confirm-import").disabled = true;
  const t0 = performance.now();

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      app.load("calculationMode");
      const allSheets = ctx.workbook.worksheets.load("items/name");
      await ctx.sync();
      const prevCalcMode = app.calculationMode;
      try { app.calculationMode = Excel.CalculationMode.manual; } catch (_) {}

      const protState = [];
      for (const sh of allSheets.items) sh.protection.load("protected");
      await ctx.sync();
      for (const sh of allSheets.items) {
        if (sh.protection.protected) {
          protState.push(sh);
          try { sh.protection.unprotect(); } catch (_) {}
        }
      }
      await ctx.sync();

      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");
      const wsA = ctx.workbook.worksheets.getItem("Actuals");
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");

      const pC = wsC.getRange("S121").load("formulas");
      const pR = wsR.getRange("E7").load("formulas");
      await ctx.sync();
      const decoupled = String(pC.formulas[0][0] || "").includes("$C$69") && !String(pC.formulas[0][0] || "").includes("$C$68");
      const linkedLots = String(pR.formulas[0][0] || "").toUpperCase().includes("SETUP!L22");
      isV19Decoupled = decoupled;
      isV20LinkedLots = linkedLots;

      const setOne = (ws, addr, val, rn = 0) => { ws.getRange(addr).formulas = [[expandRowFormula(val, rn)]]; };

      // 1. Setup
      setStatus("1/6 Importing Setup & Stages...");
      const st = deal.setup || {};
      const rv = deal.revenue || {};
      const nStages = Number(st.num_stages) || 10;
      const horizon = Number(st.horizon_months) || 120;
      const isLive = String(st.project_mode || "FEASIBILITY").toUpperCase() === "LIVE";

      for (const [addr, val] of [
        ["C5", st.project_name], ["C6", st.project_ref], ["C7", st.state || "QLD"],
        ["C8", st.address], ["C9", st.project_type || "Residential subdivision"],
        ["C10", st.option], ["C11", st.status || "Feasibility"], ["C12", st.prepared_by],
        ["C13", st.start_date ? isoToExcelSerial(st.start_date) : ""],
        ["C14", st.site_area_ha], ["C15", st.nda_ha], ["C16", st.target_margin ?? 0.2],
        ["C17", horizon], ["C20", st.project_mode || "FEASIBILITY"], ["H20", nStages],
        ["C25", st.cost_esc_rate], ["C26", st.cost_esc_start_m],
        ["C27", st.rev_esc_rate], ["C28", st.rev_esc_start_m],
        ["C31", st.gst_treatment], ["C33", st.ms_val_override], ["C34", st.gst_lag_months],
        ["C38", st.cont_method], ["C39", st.cont_rate],
        ["C42", st.resi_comm_at], ["D42", st.resi_comm_rate],
        ["C43", st.super_comm_at], ["D43", st.super_comm_rate],
        ["C47", st.lt_val_override], ["C50", st.wa_mrit],
        ["C56", st.cr_val_override], ["C58", st.cr_rate],
      ]) setOne(wsSet, addr, val);
      if (st.actuals_to_month !== undefined) setOne(wsCR, "D5", st.actuals_to_month);

      const lotsCol = Array.from({ length: 50 }, () => [""]);
      for (let i = 1; i <= 50; i++) setOne(wsSet, `H${21 + i}`, `Stage ${i}`);
      for (const item of st.stages || []) {
        const idx = Number(item.idx);
        if (idx >= 1 && idx <= 50) {
          if (item.name !== undefined) setOne(wsSet, `H${21 + idx}`, item.name);
          if (item.lots !== undefined && item.lots !== null) lotsCol[idx - 1][0] = item.lots;
          if (item.nda !== undefined && item.nda !== null) setOne(wsSet, `M${21 + idx}`, item.nda);
        }
      }
      for (const s of rv.stages || []) {
        const idx = Number(s.idx);
        if (idx >= 1 && idx <= 50 && isBlank(lotsCol[idx - 1][0]) && s.lots !== undefined && s.lots !== null) {
          lotsCol[idx - 1][0] = s.lots;
        }
      }
      wsSet.getRange("L22:L71").formulas = lotsCol;
      wsC.getRange("O:P").columnHidden = !isLive;
      wsA.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      wsCR.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      await ctx.sync();

      // 2. Critical Path & Revenue
      setStatus("2/6 Importing Critical Path & Revenue...");
      const cp = deal.critical_path || {};
      const cpa = cp.assumptions || {};
      for (const [addr, val] of [
        ["G5", cpa.presale_m], ["G6", cpa.sales_rate], ["G7", cpa.presale_pct],
        ["G8", cpa.const_m], ["G9", cpa.da_m], ["G10", cpa.cs_m],
        ["G12", cpa.prof_pct], ["G13", cpa.stat_m_prior], ["G14", cpa.buf_m],
      ]) if (val !== undefined) setOne(wsCP, addr, val);

      const cpMat = Array.from({ length: 50 }, () => ["", ""]);
      for (const o of cp.overrides || []) {
        const idx = Number(o.idx);
        if (idx >= 1 && idx <= 50) {
          if (o.da_ovr !== undefined) cpMat[idx - 1][0] = o.da_ovr;
          if (o.const_ovr !== undefined) cpMat[idx - 1][1] = o.const_ovr;
        }
      }
      wsCP.getRange("F19:G68").formulas = cpMat;

      const rvE = Array.from({ length: 50 }, () => [""]);
      const rvFG = Array.from({ length: 50 }, () => ["", ""]);
      for (const s of rv.stages || []) {
        const idx = Number(s.idx);
        if (idx >= 1 && idx <= 50) {
          const rn = 6 + idx;
          if (s.lots !== undefined) rvE[idx - 1][0] = expandRowFormula(s.lots, rn);
          if (s.avg_size !== undefined) rvFG[idx - 1][0] = expandRowFormula(s.avg_size, rn);
          if (s.avg_price !== undefined) rvFG[idx - 1][1] = expandRowFormula(s.avg_price, rn);
          if (s.presale_m !== undefined) setOne(wsR, `J${rn}`, s.presale_m, rn);
          if (s.settle_m !== undefined) setOne(wsR, `L${rn}`, s.settle_m, rn);
          if (s.settle_span !== undefined) setOne(wsR, `M${rn}`, s.settle_span, rn);
          if (s.m1_settle_pct !== undefined) setOne(wsR, `O${rn}`, s.m1_settle_pct, rn);
          if (s.esc !== undefined) setOne(wsR, `P${rn}`, s.esc, rn);
          if (s.gl !== undefined) setOne(wsR, `R${rn}`, s.gl, rn);
        }
      }
      if (!linkedLots) wsR.getRange("E7:E56").formulas = rvE;
      wsR.getRange("F7:G56").formulas = rvFG;

      const nSup = Number(rv.num_superlots) || 0;
      setOne(wsR, "F60", nSup);
      for (const col of ["E", "G", "J", "L", "O"]) {
        wsR.getRange(`${col}62:${col}111`).values = Array.from({ length: 50 }, () => [""]);
      }
      for (const sl of rv.superlots || []) {
        const idx = Number(sl.idx);
        if (idx >= 1 && idx <= 50) {
          const rn = 61 + idx;
          if (sl.name !== undefined) setOne(wsR, `C${rn}`, sl.name, rn);
          if (sl.area_ha !== undefined) setOne(wsR, `E${rn}`, sl.area_ha, rn);
          if (sl.price_ex_gst !== undefined) setOne(wsR, `G${rn}`, sl.price_ex_gst, rn);
          if (sl.presale_m !== undefined) setOne(wsR, `J${rn}`, sl.presale_m, rn);
          if (sl.settle_m !== undefined) setOne(wsR, `L${rn}`, sl.settle_m, rn);
          if (sl.settle_span !== undefined) setOne(wsR, `M${rn}`, sl.settle_span, rn);
          if (sl.m1_settle_pct !== undefined) setOne(wsR, `O${rn}`, sl.m1_settle_pct, rn);
          if (sl.esc !== undefined) setOne(wsR, `P${rn}`, sl.esc, rn);
          if (sl.gl !== undefined) setOne(wsR, `R${rn}`, sl.gl, rn);
        }
      }
      await ctx.sync();

      // 3. Costs
      setStatus("3/6 Importing Costs...");
      const cs = deal.costs || {};
      const sel = cs.selectors || {};
      setOne(wsC, "C4", cs.land_price_inc_gst);
      for (const [addr, val] of [
        ["C8", sel.land ?? 2], ["C35", sel.acq ?? 5],
        ["C68", sel.prof_g ?? 10], ["C69", sel.prof_r ?? 6],
        ["C375", sel.civil_g ?? 6], ["C376", sel.civil_r ?? 5],
        ["C682", sel.stat_g ?? 0], ["C683", sel.stat_r ?? 6],
        ["C989", sel.mkt ?? 6], ["C1025", sel.hold ?? 6],
        ["C1062", sel.bond_g ?? 2], ["C1063", sel.bond_r ?? 2],
      ]) setOne(wsC, addr, val);

      const ltB = Array.from({ length: 20 }, () => [""]);
      const ltDH = Array.from({ length: 20 }, () => ["", "", "", "", ""]);
      for (const t of cs.land_tranches || []) {
        const idx = Number(t.idx);
        if (idx >= 1 && idx <= 20) {
          if (t.gl !== undefined) ltB[idx - 1][0] = t.gl;
          if (t.desc !== undefined) ltDH[idx - 1][0] = t.desc;
          if (t.type !== undefined) ltDH[idx - 1][1] = t.type;
          if (t.pct !== undefined) ltDH[idx - 1][2] = t.pct;
          if (t.amt !== undefined) ltDH[idx - 1][3] = t.amt;
          if (t.month !== undefined) ltDH[idx - 1][4] = t.month;
        }
      }
      wsC.getRange("B10:B29").formulas = ltB;
      wsC.getRange("D10:H29").formulas = ltDH;

      const lb = cs.land_balance || {};
      if (lb.gl !== undefined) setOne(wsC, "B30", lb.gl);
      if (lb.desc !== undefined) setOne(wsC, "D30", lb.desc);
      setOne(wsC, "H30", lb.month);

      const ad = cs.acq_duty || {};
      setOne(wsC, "I37", ad.calc_start_m);
      setOne(wsC, "G38", ad.override_amt);
      if (ad.override_start_m !== undefined) setOne(wsC, "I38", ad.override_start_m);
      setOne(wsC, "Q38", ad.override_notes);

      const writeCostBlock = (rStart, maxRows, rowsArr, notesCol, fundCol, gCntForDecouple = null) => {
        const rEnd = rStart + maxRows - 1;
        const mB = Array.from({ length: maxRows }, () => [""]);
        const mDG = Array.from({ length: maxRows }, () => ["", "", "", ""]);
        const mIL = Array.from({ length: maxRows }, () => ["", "", "", ""]);
        const mF = fundCol ? Array.from({ length: maxRows }, () => [""]) : null;
        const mN = notesCol ? Array.from({ length: maxRows }, () => [""]) : null;

        for (const item of rowsArr || []) {
          const rawIdx = Number(item.idx);
          if (rawIdx < 1) continue;
          let slot = rawIdx - 1;
          if (decoupled && gCntForDecouple !== null) {
            slot = rawIdx <= gCntForDecouple ? (rawIdx - 1) : (50 + (rawIdx - gCntForDecouple - 1));
          }
          if (slot < 0 || slot >= maxRows) continue;
          const rn = rStart + slot;
          if (item.gl !== undefined) mB[slot][0] = expandRowFormula(item.gl, rn);
          if (item.desc !== undefined) mDG[slot][0] = expandRowFormula(item.desc, rn);
          if (item.qty_basis !== undefined) mDG[slot][1] = expandRowFormula(item.qty_basis, rn);
          if (item.qty !== undefined) mDG[slot][2] = expandRowFormula(item.qty, rn);
          if (item.amt !== undefined) mDG[slot][3] = expandRowFormula(item.amt, rn);
          if (item.start_m !== undefined) mIL[slot][0] = expandRowFormula(item.start_m, rn);
          if (item.span !== undefined) mIL[slot][1] = expandRowFormula(item.span, rn);
          if (item.scurve !== undefined) mIL[slot][2] = expandRowFormula(item.scurve, rn);
          if (item.esc !== undefined) mIL[slot][3] = expandRowFormula(item.esc, rn);
          if (mF && item.fund_stg !== undefined) mF[slot][0] = expandRowFormula(item.fund_stg, rn);
          if (mN && item.notes !== undefined) mN[slot][0] = expandRowFormula(item.notes, rn);
        }
        wsC.getRange(`B${rStart}:B${rEnd}`).formulas = mB;
        wsC.getRange(`D${rStart}:G${rEnd}`).formulas = mDG;
        wsC.getRange(`I${rStart}:L${rEnd}`).formulas = mIL;
        if (mF) wsC.getRange(`${fundCol}${rStart}:${fundCol}${rEnd}`).formulas = mF;
        if (mN) wsC.getRange(`${notesCol}${rStart}:${notesCol}${rEnd}`).formulas = mN;
      };

      writeCostBlock(39, 18, cs.acq_rows, "Q", null);
      const cg = cs.contingency || {};
      setOne(wsC, "I64", cg.start_m);
      setOne(wsC, "J64", cg.span);
      setOne(wsC, "K64", cg.scurve || "N");
      setOne(wsC, "L64", cg.esc || "N");
      setOne(wsC, "Q64", cg.notes);

      writeCostBlock(71, 300, cs.prof_rows, "V", "Q", Number(sel.prof_g) || 0);
      writeCostBlock(378, 300, cs.civil_rows, "V", "Q", Number(sel.civil_g) || 0);
      writeCostBlock(685, 300, cs.stat_rows, "V", "Q", Number(sel.stat_g) || 0);
      writeCostBlock(993, 28, cs.mkt_rows, "V", "Q");
      const ho = cs.hold_overrides || {};
      setOne(wsC, "G1028", ho.lt_override);
      setOne(wsC, "G1030", ho.cr_override);
      writeCostBlock(1031, 26, cs.hold_rows, "V", "Q");
      writeCostBlock(1065, 300, cs.bond_rows, "V", "Q", Number(sel.bond_g) || 0);
      await ctx.sync();

      // 4. Loans
      setStatus("4/6 Importing Loans...");
      const ln = deal.loans || {};
      const nLoans = Number(ln.num_loans) || 0;
      setOne(wsL, "D4", nLoans);
      setOne(wsL, "D5", ln.debt_preferred || "Y");
      setOne(wsL, "D6", ln.default_base_rate ?? 0.0485);
      setOne(wsL, "D174", ln.use_override || "N");

      wsL.getRange("K9:IP9").formulas = [Array.from({ length: 240 }, (_, i) => {
        const ov = (ln.base_rate_overrides || {})[String(i + 1)];
        return ov !== undefined && ov !== null ? ov : "=$D$6";
      })];

      const lnCI = Array.from({ length: 20 }, () => ["", "", "", "", "", "", ""]);
      const lnN = Array.from({ length: 20 }, () => [""]);
      const lnQ = Array.from({ length: 20 }, () => [""]);
      const lnS = Array.from({ length: 20 }, () => [""]);
      const lnDE = Array.from({ length: 20 }, () => ["", ""]);
      const lnGM = Array.from({ length: 20 }, () => ["", "", "", "", "", "", ""]);
      const lnOR = Array.from({ length: 20 }, () => ["", "", "", ""]);

      for (const f of ln.facilities || []) {
        const idx = Number(f.idx);
        if (idx < 1 || idx > 20) continue;
        const i = idx - 1;
        if (f.name !== undefined) lnCI[i][0] = f.name;
        if (f.type !== undefined) lnCI[i][1] = f.type;
        if (f.security !== undefined) lnCI[i][2] = f.security;
        if (f.limit_test !== undefined) lnCI[i][3] = f.limit_test;
        if (f.land_val_method !== undefined) lnCI[i][4] = f.land_val_method;
        if (f.manual_land_val !== undefined) lnCI[i][5] = f.manual_land_val;
        if (f.esc_land !== undefined) lnCI[i][6] = f.esc_land;
        if (f.lcr !== undefined) lnN[i][0] = f.lcr;
        if (f.lvr !== undefined) lnQ[i][0] = f.lvr;
        if (f.fixed_limit !== undefined) lnS[i][0] = f.fixed_limit;
        if (f.rate_basis !== undefined) lnDE[i][0] = f.rate_basis;
        if (f.margin !== undefined) lnDE[i][1] = f.margin;
        if (f.line_fee !== undefined) lnGM[i][0] = f.line_fee;
        if (f.estab_fee_pct !== undefined) lnGM[i][1] = f.estab_fee_pct;
        if (f.estab_fee_fixed !== undefined) lnGM[i][2] = f.estab_fee_fixed;
        if (f.cap_int_fees !== undefined) lnGM[i][3] = f.cap_int_fees;
        if (f.eq_in_pct !== undefined) lnGM[i][4] = f.eq_in_pct;
        if (f.surplus_to_eq !== undefined) lnGM[i][5] = f.surplus_to_eq;
        if (f.refi_head !== undefined) lnGM[i][6] = f.refi_head;
        if (f.commence_m !== undefined) lnOR[i][0] = f.commence_m;
        if (f.mature_m !== undefined) lnOR[i][1] = f.mature_m;
        if (f.qps_cover !== undefined) lnOR[i][2] = f.qps_cover;
        if (f.qps_manual_m !== undefined) lnOR[i][3] = f.qps_manual_m;
      }
      wsL.getRange("C14:I33").formulas = lnCI;
      wsL.getRange("N14:N33").formulas = lnN;
      wsL.getRange("Q14:Q33").formulas = lnQ;
      wsL.getRange("S14:S33").formulas = lnS;
      wsL.getRange("D39:E58").formulas = lnDE;
      wsL.getRange("G39:M58").formulas = lnGM;
      wsL.getRange("O39:R58").formulas = lnOR;

      const finMat = Array.from({ length: 240 }, () => ["", ""]);
      for (const fo of ln.finance_overrides || []) {
        const m = Number(fo.month);
        if (m >= 1 && m <= 240) {
          finMat[m - 1][0] = fo.interest ?? "";
          finMat[m - 1][1] = fo.fees ?? "";
        }
      }
      wsL.getRange("D177:E416").formulas = finMat;
      await ctx.sync();

      // 5. Lots & Actuals
      setStatus("5/6 Importing Lots & Actuals...");
      const lotsArr = deal.lots || [];
      const aBF = Array.from({ length: 1500 }, () => ["", "", "", "", ""]);
      const aH = Array.from({ length: 1500 }, () => [""]);
      const aJK = Array.from({ length: 1500 }, () => ["", ""]);
      for (let i = 0; i < Math.min(1500, lotsArr.length); i++) {
        const r = lotsArr[i];
        aBF[i] = [r[0] ?? "", r[1] ?? "", r[2] ?? "", r[3] ?? "", r[4] ?? ""];
        aH[i][0] = r[5] ?? "";
        aJK[i] = [r[6] ?? "", r[7] ?? ""];
      }
      wsLo.getRange("B10:F1509").values = aBF;
      wsLo.getRange("H10:H1509").values = aH;
      wsLo.getRange("J10:K1509").values = aJK;

      const actArr = deal.actuals || [];
      const aAct = Array.from({ length: 5000 }, () => ["", "", "", "", "", "", ""]);
      for (let i = 0; i < Math.min(5000, actArr.length); i++) {
        const r = actArr[i];
        const dt = typeof r[1] === "string" && /^\d{4}-\d{2}-\d{2}/.test(r[1]) ? isoToExcelSerial(r[1]) : (r[1] ?? "");
        aAct[i] = [r[0] ?? "", dt, r[2] ?? "", r[3] ?? "", r[4] ?? "", r[5] ?? "", r[6] ?? ""];
      }
      wsA.getRange("C8:I5007").values = aAct;
      await ctx.sync();

      // 6. Recalc & Deterministic Visibility Sync
      setStatus("6/6 Recalculating & syncing layout...");
      try { app.calculationMode = prevCalcMode || Excel.CalculationMode.automatic; } catch (_) {}
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();

      await syncVisibilityInContext(ctx, nStages, nLoans, horizon);
      await reprotectSheets(ctx, protState);
    });

    pendingDeal = null;
    $("import-confirm").classList.add("hidden");
    $("diff-box").classList.add("hidden");
    await refreshDashboard(true);
    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(`Imported ${pendingFileName || "deal"} cleanly in ${sec}s`, "ok");
  } catch (err) {
    setStatus(`Import failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
    $("btn-confirm-import").disabled = false;
  }
}

// ---------- 11. ROW & HORIZON VISIBILITY SYNC ----------

function applyHideRuns(ws, vals, startRow) {
  let runStart = null;
  let runHide = null;
  const flush = (endIdx) => {
    if (runStart === null || runHide === null) return;
    ws.getRange(`${startRow + runStart}:${startRow + endIdx}`).rowHidden = runHide;
  };
  for (let i = 0; i < vals.length; i++) {
    const flag = String(vals[i][0] || "").trim().toLowerCase();
    const want = flag === "hide" ? true : flag === "show" ? false : null;
    if (want !== runHide) {
      flush(i - 1);
      runStart = want === null ? null : i;
      runHide = want;
    }
  }
  flush(vals.length - 1);
}

async function syncSingleSheet(sheetName) {
  if (!inExcel || busy) return;
  const specMap = {
    "Costs": { range: "U2:U1376", startRow: 2 },
    "Revenue": { range: "S7:S112", startRow: 7 },
    "Critical Path": { range: "W1:W75", startRow: 1 },
  };
  const sp = specMap[sheetName];
  if (!sp) return syncLayoutOnly();

  busy = true;
  const t0 = performance.now();
  setStatus(`Syncing ${sheetName} rows...`);
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const ws = ctx.workbook.worksheets.getItem(sheetName);
      const rg = ws.getRange(sp.range).load("values");
      await ctx.sync();
      safeSuspend(app);
      try { ws.protection.unprotect(); } catch (_) {}
      applyHideRuns(ws, rg.values, sp.startRow);
      try { ws.protection.protect(protectOptsFor(sheetName)); } catch (_) {}
      await ctx.sync();
    });
    setStatus(`${sheetName} rows synced in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
  } catch (err) {
    setStatus(`Sync failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function syncVisibilityInContext(ctx, nStages, nLoans, horizon) {
  const app = ctx.workbook.application;
  const hideSpecs = [
    { sheet: "Costs", range: "U2:U1376", startRow: 2 },
    { sheet: "Revenue", range: "S7:S112", startRow: 7 },
    { sheet: "Critical Path", range: "W1:W75", startRow: 1 },
    { sheet: "Cost Report", range: "M12:M212", startRow: 12 },
    { sheet: "Gantt", range: "IN7:IN265", startRow: 7 },
  ];

  const loaded = hideSpecs.map((sp) => {
    const ws = ctx.workbook.worksheets.getItem(sp.sheet);
    const rg = ws.getRange(sp.range).load("values");
    return { ...sp, ws, rg };
  });
  await ctx.sync();

  safeSuspend(app);
  for (const item of loaded) applyHideRuns(item.ws, item.rg.values, item.startRow);

  const wsL = ctx.workbook.worksheets.getItem("Loans");
  for (const base of [14, 39, 66, 91]) hideBlockRange(wsL, base, nLoans, 20);

  const wsSS = ctx.workbook.worksheets.getItem("Stage Summary");
  hideBlockRange(wsSS, 6, Math.max(1, Math.min(12, nStages)), 12);

  const monthSheets = [
    { sheet: "Calc", firstCol: 11 },
    { sheet: "Funding", firstCol: 11 },
    { sheet: "Cashflow", firstCol: 11 },
    { sheet: "Loans", firstCol: 11 },
    { sheet: "Gantt", firstCol: 8 },
  ];
  const h = Math.max(1, Math.min(240, Number(horizon) || 120));
  for (const ms of monthSheets) {
    const ws = ctx.workbook.worksheets.getItem(ms.sheet);
    ws.getRange(`${idxToCol(ms.firstCol)}:${idxToCol(ms.firstCol + h - 1)}`).columnHidden = false;
    if (h < 240) {
      ws.getRange(`${idxToCol(ms.firstCol + h)}:${idxToCol(ms.firstCol + 239)}`).columnHidden = true;
    }
  }
  await ctx.sync();
}

async function syncLayoutOnly() {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Syncing hidden rows & month columns...");
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const rS = wsSet.getRange("H20").load("values");
      const rH = wsSet.getRange("C17").load("values");
      const rN = wsL.getRange("D4").load("values");
      await ctx.sync();

      const targets = ["Costs", "Revenue", "Critical Path", "Cost Report", "Gantt", "Loans", "Stage Summary", "Calc", "Funding", "Cashflow"];
      const reprot = await unprotectSheets(ctx, targets);
      await syncVisibilityInContext(
        ctx,
        Number(rS.values[0][0]) || 10,
        Number(rN.values[0][0]) || 0,
        Number(rH.values[0][0]) || 120
      );
      await reprotectSheets(ctx, reprot);
    });
    setStatus(`Full layout synced in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Sync failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 12. QUICK TAB NAVIGATION ----------

async function jumpToSheet(sheetName) {
  if (!inExcel) {
    setActiveContext(sheetName);
    setStatus(`Preview: switched sidebar context to "${sheetName}".`);
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(sheetName);
      ws.activate();
      await ctx.sync();
    });
    setActiveContext(sheetName);
  } catch (err) {
    setStatus(`Jump failed: ${friendlyErr(err)}`, "err");
  }
}
