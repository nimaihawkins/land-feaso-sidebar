/* ============================================================================
 * xFEASO — Context-Sensitive Office.js Sidebar (v0.24)
 * - 5 Key Metrics: NRV, Costs, Net Profit, Dev Margin, Equity IRR
 * - DF Purple (Feasibility) / DM Pink (Live) Project Mode Bar
 * - Horizon in Years (1-20) + Auto-Expand, 10-Yr Complex Escalation & Escalate (N/S/R)
 * - Critical Path Engine: Basic/Detailed, Global/By Year/By Stage Sales Rate, Loans QPS Auto Equity Nexus
 * - Cashflow Views (Above Funding): Category | GL | Line (grouped by Stage & Category, blank zeros) + Stage Breakdown
 * - Settings Dialog: Model, Land, Cost Entry GST Basis, Templates & Links, Data & Sync
 * - Cost Line Manager in exact Costs tab order (1. Land -> 9. Bonds) + Row Manager
 * - Save-As dialog for Export Deal JSON (v1.8 + backwards compatible to v1.0)
 * - Lots Row-8 dropdown filtering + Smart incremental Lot syncing
 * - Scenario Snapshots (up to 4) + Live Mode Actuals/Cost Report/Cashflow panels
 * ============================================================================ */

const SIDEBAR_VERSION = "0.33";

function parseTemplateVersion(rawTag) {
  const m = String(rawTag || "").trim().match(/^v(\d+)$/i);
  return m ? parseInt(m[1], 10) : 0;
}

function cmpSemVer(a, b) {
  const pa = String(a || "1.0").split(".").map((n) => parseInt(n, 10) || 0);
  const pb = String(b || "1.0").split(".").map((n) => parseInt(n, 10) || 0);
  const len = Math.max(pa.length, pb.length);
  for (let i = 0; i < len; i++) {
    const va = pa[i] || 0;
    const vb = pb[i] || 0;
    if (va !== vb) return va < vb ? -1 : 1;
  }
  return 0;
}
let lastStageMoveUndo = null;
let snapClearArmed = false;
let snapClearTimer = null;
let cmdMatches = [];
let cmdSelIdx = 0;

let inExcel = false;
let isV19Decoupled = true;
let isV20LinkedLots = true;
let isV22OverrideCont = true;
let isV23ProtoA = true;
let isV23ContOnCosts = true;
let isV24CostGST = true;
let isV25MarginCol = true;
let isV26MultiLand = true;
let isV27InlineLand = true;
let isV28Polish = true;
let isV29StdFees = true;
let isV30Lots5k = true;
let isV31SpreadFreq = true;
let isV32Lga = true;
let isV33EscNSR = true;
let isV34CritPath = true;
let isV35Cashflow = true;
let isV36CfLayout = true;
let isV39 = true;
let isV40 = true;
let isV42 = true;
let isV43 = true;
let isV44 = true;
let isV45 = true;
let isV46 = true;
let isV47 = true;
let currentState = "QLD";
let currentModuleVis = { Lots: true, "Standard Fees": true, Sensitivity: true, Gantt: true };
let selectedLoanIdx = 1;
let cachedLoanList = [];
let goalSeekPreviewText = "";
let currentJvVisible = false;
let currentDebtPreferred = "Y";
let currentBaseRate = 0.0485;
let currentFinOverride = "N";
let currentLoanCostScope = { prof: true, civ: true, cont: true, stat: true, mkt: true, hold: true, bond: true, cust: true };
let baselineSnapId = localStorage.getItem("xfeaso_snap_base_id") || "";
function getLoanCtrl(v46 = isV46) {
  return v46
    ? { nLoans: "AI4", refi: "AJ4", baseRate: "D9", baseRef: "=$D$9", scopeRange: "AA4:AH4" }
    : { nLoans: "D4",  refi: "D5",  baseRate: "D6", baseRef: "=$D$6", scopeRange: null };
}
let custSections = [
  { idx: 1, name: "Custom Section 1", rows: 0, stageRows: 0, gstBasis: "Ex GST" },
  { idx: 2, name: "Custom Section 2", rows: 0, stageRows: 0, gstBasis: "Ex GST" },
  { idx: 3, name: "Custom Section 3", rows: 0, stageRows: 0, gstBasis: "Ex GST" },
];
const CUST_BASES = [1574, 1640, 1706];
const CUST_BASES_V44 = [1574, 1619, 1664];
const SF_CUST_BASES = [815, 884, 953];
const SF_CUST_BASES_V44 = [815, 860, 905];
function getCustBases(v45 = isV45) { return v45 ? CUST_BASES : CUST_BASES_V44; }
function getSfCustBases(v45 = isV45) { return v45 ? SF_CUST_BASES : SF_CUST_BASES_V44; }
function getSumRows(v45 = isV45) {
  return v45
    ? { lots: "E19", nrv: "H24", totCosts: "H40", kpiMain: "H43:H46", profit: "H43", margin: "H44", rlv: "H45", eqIrr: "H46", more: "H60:H64" }
    : { lots: "E19", nrv: "H24", totCosts: "H38", kpiMain: "H41:H44", profit: "H41", margin: "H42", rlv: "H43", eqIrr: "H44", more: "H58:H62" };
}
let currentDiscRate = 0.2;
let currentTargetIrr = 0.2;
let currentRlvIrrBasis = "Project IRR";
let currentContMethod = "% of project costs (excl. land)";
let currentContCustomCats = { prof: true, civ: true, stat: true, mkt: false, hold: false };
let currentContCivRate = 0;
let currentResiCommAt = "Settlement";
let currentResiCommPrePct = 0.5;
let pendingGoalSeek = null;
let isWelcomeMode = false;
let pendingCsvData = null;
let csvImportMode = "append";
let currentCfView = "GL";
let cpMode = "Basic";
let cpSalesMode = "Global";
let cpQpsLink = "N";
let cpQpsLeadMode = "Auto";
let autoExpandHorizon = localStorage.getItem("xfeaso_auto_horiz") !== "0";
let lastKpis = { lots: 0, nrv: 0, costs: 0, profit: 0, margin: 0, irr: null };
let scenarioSnaps = (() => { try { return JSON.parse(localStorage.getItem("xfeaso_snaps") || "[]") || []; } catch (_) { return []; } })();
let lotsMaxRows = 5000;
const lotsEndRow = () => 9 + lotsMaxRows;
let isRevenueTiedToLots = false;
let settingsOpen = false;
let prefDialog = null;
let selectedSfScope = "both";
let currentTargetMargin = 0.2;
let cachedParcelNames = Array.from({ length: 8 }, (_, i) => `Parcel ${i + 1}`);
let cachedParcelsSnapshot = [];
let selectedEscMode = "Simple";
let selectedLandMode = "Simple";
let activeSheetName = "Setup";
let sheetIdToName = new Map();
let pendingDeal = null;
let pendingFileName = "";
let pendingExportText = "";
let pendingLotSyncPlan = null;
let selectedStageIdx = 1;
let cachedStageList = [];
let setupSelTimer = null;
let setupStageRenameTimer = null;
let pendingStageRename = false;
let costsParcelTimer = null;
let pendingParcelRename = false;
let pendingRemoveStageIdx = null;
let selectedCostRow = null;
let costSelTimer = null;
let pendingRemoveCostRow = null;
let selectedHorizon = 120;
let selectedMode = "FEASIBILITY";
let calcTimer = null;
let setupLotsTimer = null;
let lotsFilterTimer = null;
let busy = false;
let currentSelectors = {};
let currentNStages = 10;
let currentNSuper = 0;
let currentNLoans = 0;
let currentNParcels = 2;
let currentDutyAgg = "N";
let currentGstBasis = { land: "Inc GST", acq: "Ex GST", prof: "Ex GST", civil: "Ex GST", stat: "Ex GST", mkt: "Ex GST", hold: "Ex GST", bond: "Ex GST" };
let currentGstTreat = "Taxable Supply (Full GST)";
let currentGstRate = 0.1;

const $ = (id) => document.getElementById(id);

const GST_CATEGORY_KEYS = ["land", "acq", "prof", "civil", "stat", "mkt", "hold", "bond"];

// Exact top-to-bottom order of the Costs tab
const BASE_COST_SECTIONS = {
  land:  { label: "1. Land Purchase",        gCell: "C8",    rCell: null,    rStart: 10,   maxRows: 20,  multiStage: false, minG: 1, maxG: 20,  gKey: "land",    rKey: null,      gLbl: "Tranches", gstBasisCell: "G3",    defaultGst: null },
  acq:   { label: "2. Land Acquisition",     gCell: "C35",   rCell: null,    rStart: 37,   maxRows: 20,  multiStage: false, minG: 2, maxG: 20,  gKey: "acq",     rKey: null,      gLbl: "Rows",     gstBasisCell: "G34",   defaultGst: "Y"  },
  prof:  { label: "4. Professional Fees",    gCell: "C68",   rCell: "C69",   rStart: 71,   maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "prof_g",  rKey: "prof_r",  gLbl: "Global",   gstBasisCell: "G67",   defaultGst: "Y"  },
  civil: { label: "5. Civil & Landscaping",  gCell: "C375",  rCell: "C376",  rStart: 378,  maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "civil_g", rKey: "civil_r", gLbl: "Global",   gstBasisCell: "G374",  defaultGst: "Y"  },
  stat:  { label: "6. Statutory Fees",       gCell: "C682",  rCell: "C683",  rStart: 685,  maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "stat_g",  rKey: "stat_r",  gLbl: "Global",   gstBasisCell: "G681",  defaultGst: "N"  },
  mkt:   { label: "7. Marketing & Selling",  gCell: "C989",  rCell: null,    rStart: 991,  maxRows: 30,  multiStage: false, minG: 2, maxG: 30,  gKey: "mkt",     rKey: null,      gLbl: "Rows",     gstBasisCell: "G988",  defaultGst: "Y"  },
  hold:  { label: "8. Land Holding",         gCell: "C1025", rCell: null,    rStart: 1027, maxRows: 30,  multiStage: false, minG: 4, maxG: 30,  gKey: "hold",    rKey: null,      gLbl: "Rows",     gstBasisCell: "G1024", defaultGst: "Y"  },
  bond:  { label: "9. Bonds",                gCell: "C1062", rCell: "C1063", rStart: 1065, maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "bond_g",  rKey: "bond_r",  gLbl: "Global",   gstBasisCell: "G1061", defaultGst: "N"  },
};

function getCostLayout(v27 = isV27InlineLand) {
  if (!v27) {
    return {
      v27: false,
      priceCell: "C4", landModeCell: "J3", nParcelsCell: null, dutyAggCell: null,
      contMethCell: "C62", contAmtCell: "G64", contManCell: "G65", contProbeY: "Y62",
      commRange: "E991:F992", holdOvrRange: "G1028:G1030", ltOvrCell: "G1028", crOvrCell: "G1030",
      landGCell: "C8", landTranchesRange: "B10:H30", landTrInputRange: "B10:B29", landBalRow: 30,
      acqGCell: "C35", acqStart: 37, acqDutyCalcM: "I37", acqDutyOvrAmt: "G38", acqDutyOvrM: "I38", acqDutyOvrNotesRow: 38, acqRowsStart: 39,
      profStart: 71, civilStart: 378, statStart: 685, mktStart: 993, holdStart: 1031, bondStart: 1065,
      hideRange: "V2:V1376", revParcelCol: "U",
    };
  }
  return {
    v27: true,
    priceCell: "C4", landModeCell: "J3", nParcelsCell: "L3", dutyAggCell: "J125",
    contMethCell: "C251", contAmtCell: "G253", contManCell: "G254", contProbeY: "Y251",
    commRange: "E1180:F1181", holdOvrRange: "G1217:G1219", ltOvrCell: "G1217", crOvrCell: "G1219",
    landGCell: "C9", landTranchesRange: "B11:H31", landTrInputRange: "B11:B30", landBalRow: 31,
    acqGCell: "C126", acqStart: 128, acqDutyCalcM: "I128", acqDutyOvrAmt: "G129", acqDutyOvrM: "I129", acqDutyOvrNotesRow: 129, acqRowsStart: 130,
    profStart: 260, civilStart: 567, statStart: 874, mktStart: 1182, holdStart: 1220, bondStart: 1254,
    hideRange: "V2:V1565", revParcelCol: "T",
  };
}

function getRevLayout(v31 = isV31SpreadFreq, v27 = isV27InlineLand, v39 = isV39) {
  if (v39) {
    return { rebateCol: "H", revCol: "J", presaleCol: "K", settleCol: "M", spanCol: "N", m1Col: "P", freqCol: "Q", escCol: "R", escRevCol: "S", glCol: "T", hideRange: "U7:U112", parcelCol: "V", notesCol: "W", stgRange: "E7:T56", supRange: "C62:T111", stgMoveRange: "F7:W56" };
  }
  if (v31) {
    return { rebateCol: null, revCol: "I", presaleCol: "J", settleCol: "L", spanCol: "M", m1Col: "O", freqCol: "P", escCol: "Q", escRevCol: "R", glCol: "S", hideRange: "T7:T112", parcelCol: "U", notesCol: "V", stgRange: "E7:S56", supRange: "C62:S111", stgMoveRange: "F7:V56" };
  }
  return { rebateCol: null, revCol: "I", presaleCol: "J", settleCol: "L", spanCol: "M", m1Col: "O", freqCol: null, escCol: "P", escRevCol: "Q", glCol: "R", hideRange: "S7:S112", parcelCol: v27 ? "T" : "U", notesCol: "U", stgRange: "E7:R56", supRange: "C62:R111", stgMoveRange: "F7:U56" };
}

function getSetupLayout(v32 = isV32Lga, contOnCosts = isV23ContOnCosts, protoA = isV23ProtoA) {
  if (v32) {
    return { lga: 19, gstTreat: 22, msOvr: 24, gstLag: 25, ltOvr: 31, waMrit: 33, crOvr: 38, crRate: 40 };
  }
  if (contOnCosts) {
    return { lga: null, gstTreat: 21, msOvr: 23, gstLag: 24, ltOvr: 30, waMrit: 32, crOvr: 37, crRate: 39 };
  }
  if (protoA) {
    return { lga: null, gstTreat: 21, msOvr: 23, gstLag: 24, ltOvr: 34, waMrit: 36, crOvr: 39, crRate: 41 };
  }
  return { lga: null, gstTreat: 31, msOvr: 33, gstLag: 34, ltOvr: 47, waMrit: 50, crOvr: 56, crRate: 58 };
}

function getCostSections(v27 = isV27InlineLand, landMode = selectedLandMode, includeCustom = isV44) {
  if (!v27) return BASE_COST_SECTIONS;
  const isCplx = String(landMode || "Simple").trim().toLowerCase() === "complex";
  const out = {
    land:  { label: "1. Land Purchase",        gCell: isCplx ? "C34" : "C9",    rCell: null,    rStart: isCplx ? 35 : 11,   maxRows: isCplx ? 5 : 20, multiStage: false, minG: 1, maxG: isCplx ? 5 : 20, gKey: isCplx ? "land_c" : "land", rKey: null, gLbl: isCplx ? "Tranches / Parcel" : "Tranches", gstBasisCell: "G3", defaultGst: null, isComplexLandChild: isCplx },
    acq:   { label: "2. Land Acquisition",     gCell: isCplx ? "C149" : "C126", rCell: null,    rStart: isCplx ? 150 : 128, maxRows: isCplx ? 8 : 20, multiStage: false, minG: 2, maxG: isCplx ? 8 : 20, gKey: isCplx ? "acq_c" : "acq",   rKey: null, gLbl: isCplx ? "Rows / Parcel" : "Rows",         gstBasisCell: "G125", defaultGst: "Y", isComplexLandChild: isCplx },
    prof:  { label: "4. Professional Fees",    gCell: "C257",  rCell: "C258",   rStart: 260,  maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "prof_g",  rKey: "prof_r",  gLbl: "Global",   gstBasisCell: "G256",  defaultGst: "Y"  },
    civil: { label: "5. Civil & Landscaping",  gCell: "C564",  rCell: "C565",   rStart: 567,  maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "civil_g", rKey: "civil_r", gLbl: "Global",   gstBasisCell: "G563",  defaultGst: "Y"  },
    stat:  { label: "6. Statutory Fees",       gCell: "C871",  rCell: "C872",   rStart: 874,  maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "stat_g",  rKey: "stat_r",  gLbl: "Global",   gstBasisCell: "G870",  defaultGst: "N"  },
    mkt:   { label: "7. Marketing & Selling",  gCell: "C1178", rCell: null,     rStart: 1180, maxRows: 30,  multiStage: false, minG: 2, maxG: 30,  gKey: "mkt",     rKey: null,      gLbl: "Rows",     gstBasisCell: "G1177", defaultGst: "Y"  },
    hold:  { label: "8. Land Holding",         gCell: "C1214", rCell: null,     rStart: 1216, maxRows: 30,  multiStage: false, minG: 4, maxG: 30,  gKey: "hold",    rKey: null,      gLbl: "Rows",     gstBasisCell: "G1213", defaultGst: "Y"  },
    bond:  { label: "9. Bonds",                gCell: "C1251", rCell: "C1252",  rStart: 1254, maxRows: 300, multiStage: true,  minG: 0, maxG: 50,  gKey: "bond_g",  rKey: "bond_r",  gLbl: "Global",   gstBasisCell: "G1250", defaultGst: "N"  },
  };
  if (includeCustom) {
    const bases = getCustBases(isV45);
    for (let i = 0; i < 3; i++) {
      const cs = custSections[i];
      if (!cs || (cs.rows <= 0 && (!isV45 || (cs.stageRows || 0) <= 0))) continue;
      const b = bases[i];
      out[`cust${i + 1}`] = isV45 ? {
        label: `${10 + i}. ${cs.name || `Custom Section ${i + 1}`}`,
        gCell: `C${b + 1}`, rCell: `C${b + 2}`, rStart: b + 4, maxRows: 60, multiStage: true,
        stageOffset: 10, maxStageRows: 50,
        minG: 0, maxG: 10, gKey: `cust${i + 1}`, rKey: `cust${i + 1}_r`, gLbl: "Global",
        gstBasisCell: `G${b}`, defaultGst: "Y", isCustom: true, custIdx: i + 1,
      } : {
        label: `${10 + i}. ${cs.name || `Custom Section ${i + 1}`}`,
        gCell: `C${b + 1}`, rCell: null, rStart: b + 3, maxRows: 40, multiStage: false,
        minG: 0, maxG: 40, gKey: `cust${i + 1}`, rKey: null, gLbl: "Rows",
        gstBasisCell: `G${b}`, defaultGst: "Y", isCustom: true, custIdx: i + 1,
      };
    }
  }
  return out;
}

function getCostCols(v24 = isV24CostGST, v27 = isV27InlineLand, v44 = isV44, v45 = isV45) {
  const hideRange = v45 ? "V2:V1772" : v44 ? "V2:V1710" : v27 ? "V2:V1565" : v24 ? "V2:V1376" : "U2:U1376";
  const contMethCell = v27 ? "X251" : v24 ? "X62" : "W62";
  if (v44) {
    return { liveCols: "P:Q", glCol: "C", stageDispCol: "B", fundCol: "R", acqNotesCol: "W", priceExCell: "S4", stageCol: "T", hideRange, notesCol: "W", contMethCell, rowEndCol: "W", acqEndCol: "W", contEndCol: "W" };
  }
  return v24
    ? { liveCols: "P:Q", glCol: "B", stageDispCol: "C", fundCol: "R", acqNotesCol: "R", priceExCell: "S4", stageCol: "T", hideRange, notesCol: "W", contMethCell, rowEndCol: "W", acqEndCol: "R", contEndCol: "R" }
    : { liveCols: "O:P", glCol: "B", stageDispCol: "C", fundCol: "Q", acqNotesCol: "Q", priceExCell: "R4", stageCol: "S", hideRange, notesCol: "V", contMethCell, rowEndCol: "V", acqEndCol: "Q", contEndCol: "Q" };
}

// ---------- Boot Initialization ----------

Office.onReady((info) => {
  inExcel = info.host === Office.HostType.Excel;
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("sw.js").catch(() => {});
  }
  wireUI();
  const fv = $("footer-ver");
  if (fv) fv.textContent = `xFEASO v${SIDEBAR_VERSION}`;

  if (inExcel) {
    checkSidebarVersion();
    const ribCmd = new URLSearchParams(location.search).get("cmd");
    refreshDashboard().then(() => {
      if (!ribCmd) return;
      if (ribCmd === "settings") openPreferencesDialog("model");
      else if (ribCmd === "report") openBoardReportDialog();
      else if (ribCmd === "import") $("import-modal")?.classList.remove("hidden");
      else if (ribCmd === "export") exportDealJSON();
      else if (ribCmd === "rlv") solveRLV("margin");
      else if (ribCmd === "scenarios") openPreferencesDialog("scenarios");
    }).catch(() => {});
    attachWorkbookListeners();
    window.addEventListener("focus", () => syncActiveTabQuick());
  } else {
    $("preview-banner").classList.remove("hidden");
    $("project-subtitle").textContent = "Standalone preview (not inside Excel)";
    renderPreviewSample();
    setActiveContext("Setup");
  }
});

async function checkSidebarVersion() {
  try {
    const res = await fetch(`version.json?_=${Date.now()}`, { cache: "no-store" });
    if (!res.ok) return;
    const data = await res.json();
    const latest = String(data?.version || "").trim();
    if (latest && latest !== SIDEBAR_VERSION) {
      const key = `xfeaso_reloaded_${latest}`;
      if (!sessionStorage.getItem(key)) {
        sessionStorage.setItem(key, "1");
        location.replace(`${location.pathname}?v=${encodeURIComponent(latest)}`);
      }
    }
  } catch (_) {}
}

function wireUI() {
  $("btn-settings").addEventListener("click", () => openPreferencesDialog("model"));
  $("btn-setup-open-settings")?.addEventListener("click", () => openPreferencesDialog("model"));
  $("btn-sf-open-settings")?.addEventListener("click", () => openPreferencesDialog("links"));
  $("btn-rev-open-settings")?.addEventListener("click", () => openPreferencesDialog("links"));
  $("btn-ln-open-settings")?.addEventListener("click", () => openPreferencesDialog("loans"));
  $("btn-top-import").addEventListener("click", () => {
    const m = $("import-modal");
    if (m) m.classList.toggle("hidden");
  });
  $("btn-close-import-modal").addEventListener("click", () => {
    $("import-modal")?.classList.add("hidden");
  });
  $("btn-top-export").addEventListener("click", () => exportDealJSON());
  $("btn-welcome-retry")?.addEventListener("click", () => refreshDashboard());

  $("btn-refresh").addEventListener("click", () => refreshDashboard());
  $("btn-solve-rlv-setup").addEventListener("click", () => solveRLV("margin"));
  $("btn-solve-rlv-irr-setup")?.addEventListener("click", () => solveRLV("irr"));
  $("btn-solve-rlv-def").addEventListener("click", () => solveRLV("margin"));

  $("health-toggle").addEventListener("click", () => {
    const list = $("health-list");
    const open = list.classList.toggle("hidden") === false;
    $("health-toggle").setAttribute("aria-expanded", String(open));
    $("health-chevron").classList.toggle("open", open);
  });

  // Global Lot-Deletion Confirmation Modal
  $("btn-lot-del-confirm").addEventListener("click", () => {
    if (pendingLotSyncPlan) commitLotSyncPlan(pendingLotSyncPlan);
  });
  $("btn-lot-del-cancel").addEventListener("click", () => cancelAndRevertLotSync());

  // Setup: Export (Save As) / Import JSON (moved to top action bar)
  $("btn-export-fb-ok").addEventListener("click", () => {
    if (!pendingExportText) return;
    let fn = String($("in-export-name").value || "Deal.json").trim();
    if (!fn.toLowerCase().endsWith(".json")) fn += ".json";
    triggerDownload(fn, pendingExportText);
    pendingExportText = "";
    $("export-fallback").classList.add("hidden");
    setStatus(`Exported ${fn}`, "ok");
  });
  $("btn-export-fb-cancel").addEventListener("click", () => {
    pendingExportText = "";
    $("export-fallback").classList.add("hidden");
    setStatus("Export cancelled.");
  });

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

  $("btn-confirm-import").addEventListener("click", () => { if (pendingDeal) importDealJSON(pendingDeal); });
  $("btn-cancel-import").addEventListener("click", () => {
    pendingDeal = null;
    pendingFileName = "";
    $("btn-confirm-import").disabled = false;
    $("import-confirm").classList.add("hidden");
    $("import-val-box")?.classList.add("hidden");
    $("diff-box").classList.add("hidden");
  });

  // Setup: Stages + Instant Horizon + Instant Project Mode + Instant Contingency
  $("btn-stg-minus").addEventListener("click", () => nudgeInput("in-stages", -1, 1, 50));
  $("btn-stg-plus").addEventListener("click", () => nudgeInput("in-stages", +1, 1, 50));
  $("in-stages").addEventListener("keydown", (e) => { if (e.key === "Enter") applyStagesCount(); });
  $("btn-apply-stages").addEventListener("click", () => applyStagesCount());
  $("btn-setup-untie").addEventListener("click", () => setTieRevenueToLots(false));

  // Stage Order & Edit Manager
  $("sel-active-stg").addEventListener("change", () => {
    const v = parseInt($("sel-active-stg").value, 10);
    if (!Number.isFinite(v) || v < 1) return;
    selectedStageIdx = Math.max(1, Math.min(currentNStages, v));
    pendingRemoveStageIdx = null;
    $("stg-del-confirm").classList.add("hidden");
    renderStageManagerUI();
    if (inExcel && !busy) selectSetupStageRow(selectedStageIdx);
  });
  $("btn-stg-up").addEventListener("click", () => moveSelectedStage(-1));
  $("btn-stg-down").addEventListener("click", () => moveSelectedStage(1));
  $("btn-stg-ins").addEventListener("click", () => insertStageBelowSelected());
  $("btn-stg-del").addEventListener("click", () => promptRemoveSelectedStage());
  $("btn-stg-del-yes").addEventListener("click", () => {
    if (pendingRemoveStageIdx !== null) {
      const idx = pendingRemoveStageIdx;
      pendingRemoveStageIdx = null;
      $("stg-del-confirm").classList.add("hidden");
      transformStages({ mode: "remove", stageIdx: idx });
    }
  });
  $("btn-stg-del-no").addEventListener("click", () => {
    pendingRemoveStageIdx = null;
    $("stg-del-confirm").classList.add("hidden");
  });

  $("btn-copy-ai-prompt").addEventListener("click", () => copyAiImportPrompt());
  $("btn-cmd-k")?.addEventListener("click", () => openCommandPalette());
  $("btn-reconcile-renames")?.addEventListener("click", async () => {
    $("offline-rename-banner")?.classList.add("hidden");
    await handleSetupStageRename();
  });
  $("btn-dismiss-renames")?.addEventListener("click", () => {
    $("offline-rename-banner")?.classList.add("hidden");
  });
  $("btn-status-undo")?.addEventListener("click", async () => {
    if (!lastStageMoveUndo) return;
    const u = lastStageMoveUndo;
    lastStageMoveUndo = null;
    $("btn-status-undo")?.classList.add("hidden");
    selectedStageIdx = u.stageIdx;
    await transformStages(u.mode);
  });
  wireCommandPalette();

  // Costs: Cost Line Manager (exact sheet order, typeable + -/+ + Apply)
  $("sel-cost-sec").addEventListener("change", () => renderCostMgrState());
  $("btn-g-minus").addEventListener("click", () => {
    const sp = getCostSections()[$("sel-cost-sec").value];
    nudgeInput("in-g-cnt", -1, sp.minG, sp.maxG);
    applyCostLinesFromInputs();
  });
  $("btn-g-plus").addEventListener("click", () => {
    const sp = getCostSections()[$("sel-cost-sec").value];
    nudgeInput("in-g-cnt", +1, sp.minG, sp.maxG);
    applyCostLinesFromInputs();
  });
  $("btn-r-minus").addEventListener("click", () => {
    const sp = getCostSections()[$("sel-cost-sec").value];
    const maxR = Math.floor((sp?.maxStageRows || 250) / Math.max(1, currentNStages));
    nudgeInput("in-r-cnt", -1, 0, maxR);
    applyCostLinesFromInputs();
  });
  $("btn-r-plus").addEventListener("click", () => {
    const sp = getCostSections()[$("sel-cost-sec").value];
    const maxR = Math.floor((sp?.maxStageRows || 250) / Math.max(1, currentNStages));
    nudgeInput("in-r-cnt", +1, 0, maxR);
    applyCostLinesFromInputs();
  });
  $("in-g-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applyCostLinesFromInputs(); });
  $("in-r-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applyCostLinesFromInputs(); });
  $("btn-apply-cost-lines").addEventListener("click", () => applyCostLinesFromInputs());
  $("btn-add-cust-sec")?.addEventListener("click", () => addCustomCostSection($("in-cust-name")?.value || ""));
  $("in-cust-name")?.addEventListener("keydown", (e) => { if (e.key === "Enter") addCustomCostSection($("in-cust-name").value); });

  // Costs: Context-Aware Row Manager (Move Up/Down, Insert Above/Below, Remove)
  $("btn-crow-up").addEventListener("click", () => transformCostRow("moveUp"));
  $("btn-crow-down").addEventListener("click", () => transformCostRow("moveDown"));
  $("btn-crow-ins-above").addEventListener("click", () => transformCostRow("insertAbove"));
  $("btn-crow-ins-below").addEventListener("click", () => transformCostRow("insertBelow"));
  $("btn-crow-del").addEventListener("click", () => promptRemoveSelectedCostRow());
  $("btn-crow-del-yes").addEventListener("click", () => {
    $("crow-del-confirm").classList.add("hidden");
    pendingRemoveCostRow = null;
    transformCostRow("remove", true);
  });
  $("btn-crow-del-no").addEventListener("click", () => {
    pendingRemoveCostRow = null;
    $("crow-del-confirm").classList.add("hidden");
  });

  // Standard Fees Tab (configure scope in Settings -> Templates & Links)
  $("btn-sf-link")?.addEventListener("click", () => {
    linkStandardFeesToCosts({ scope: selectedSfScope || "both", categories: ["prof", "civil", "stat", "mkt", "hold", "bond"], syncRowCounts: true });
  });

  // Critical Path Tab
  $("btn-cp-basic").addEventListener("click", () => applyCriticalPathMode("Basic"));
  $("btn-cp-detailed").addEventListener("click", () => applyCriticalPathMode("Detailed"));
  $("btn-cp-sr-global").addEventListener("click", () => applyCriticalPathSalesMode("Global"));
  $("btn-cp-sr-year").addEventListener("click", () => applyCriticalPathSalesMode("By Year"));
  $("btn-cp-sr-stage").addEventListener("click", () => applyCriticalPathSalesMode("By Stage"));
  $("btn-cp-reset-stg").addEventListener("click", () => resetCriticalPathStageMatrix());
  $("btn-cp-qps-off").addEventListener("click", () => applyCriticalPathQpsLink("N"));
  $("btn-cp-qps-on").addEventListener("click", () => applyCriticalPathQpsLink("Y"));
  $("btn-cp-qps-auto").addEventListener("click", () => applyCriticalPathQpsLeadMode("Auto"));
  $("btn-cp-qps-man").addEventListener("click", () => applyCriticalPathQpsLeadMode("Manual"));
  $("btn-cp-align-qps").addEventListener("click", () => alignCriticalPathQpsNexus());
  $("btn-cp-reset-qps").addEventListener("click", () => clearCriticalPathQpsAlign());
  $("btn-timing-cp").addEventListener("click", () => $("confirm-timing-cp").classList.toggle("hidden"));
  $("btn-timing-cp-no").addEventListener("click", () => $("confirm-timing-cp").classList.add("hidden"));
  $("btn-timing-cp-yes").addEventListener("click", () => {
    $("confirm-timing-cp").classList.add("hidden");
    linkTimingFromCriticalPath("all");
  });

  // Revenue Tab
  $("btn-sup-minus").addEventListener("click", () => { nudgeInput("in-sup-cnt", -1, 0, 50); applySuperlots($("in-sup-cnt").value); });
  $("btn-sup-plus").addEventListener("click", () => { nudgeInput("in-sup-cnt", +1, 0, 50); applySuperlots($("in-sup-cnt").value); });
  $("in-sup-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applySuperlots($("in-sup-cnt").value); });
  $("btn-apply-sup").addEventListener("click", () => applySuperlots($("in-sup-cnt").value));
  $("btn-pop-rev-lots").addEventListener("click", () => populateRevenueFromLots());
  $("btn-rev-adj-apply")?.addEventListener("click", () => batchAdjustRevenuePrices(parseFloat($("in-rev-adj-pct")?.value)));
  $("btn-rev-adj-dn")?.addEventListener("click", () => batchAdjustRevenuePrices(-2.5));
  $("btn-rev-adj-up")?.addEventListener("click", () => batchAdjustRevenuePrices(2.5));

  // Loans Tab
  $("btn-ln-minus").addEventListener("click", () => { nudgeInput("in-ln-cnt", -1, 0, 20); applyLoans($("in-ln-cnt").value); });
  $("btn-ln-plus").addEventListener("click", () => { nudgeInput("in-ln-cnt", +1, 0, 20); applyLoans($("in-ln-cnt").value); });
  $("in-ln-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") applyLoans($("in-ln-cnt").value); });
  $("btn-apply-ln").addEventListener("click", () => applyLoans($("in-ln-cnt").value));
  $("sel-active-loan")?.addEventListener("change", () => {
    const v = parseInt($("sel-active-loan").value, 10);
    if (Number.isFinite(v) && v >= 1) selectedLoanIdx = v;
  });
  $("btn-ln-up")?.addEventListener("click", () => moveLoanRow(-1));
  $("btn-ln-down")?.addEventListener("click", () => moveLoanRow(1));
  $("btn-ln-clone")?.addEventListener("click", () => cloneSelectedLoan());
  $("btn-ln-clear")?.addEventListener("click", () => clearSelectedLoan());
  $("btn-ln-autobuild")?.addEventListener("click", () => $("confirm-ln-autobuild")?.classList.toggle("hidden"));
  $("btn-ln-autobuild-no")?.addEventListener("click", () => $("confirm-ln-autobuild")?.classList.add("hidden"));
  $("btn-ln-autobuild-yes")?.addEventListener("click", () => {
    $("confirm-ln-autobuild")?.classList.add("hidden");
    autoBuildStageLoans();
  });

  // Lots Tab (Row-8 Filter Reset + Incremental Setup Sync + Populate Lots from Revenue)
  $("btn-reset-lots-filter").addEventListener("click", () => resetLotsRow8Filters());
  $("btn-sync-lots-setup").addEventListener("click", () => syncLotsWithSetup(false));
  $("btn-pop-lots-rev").addEventListener("click", () => $("confirm-pop-lots").classList.toggle("hidden"));
  $("btn-pop-lots-no").addEventListener("click", () => $("confirm-pop-lots").classList.add("hidden"));
  $("btn-pop-lots-yes").addEventListener("click", () => {
    $("confirm-pop-lots").classList.add("hidden");
    populateLotsFromRevenue();
  });

  // Actuals, Cost Report, Cashflow & JV Waterfall
  $("btn-apply-act-filter").addEventListener("click", () => applyActualsRow6Filters());
  $("btn-clear-act-filter").addEventListener("click", () => clearSheetAutoFilter("Actuals"));
  const csvDz = $("act-csv-drop");
  const csvFi = $("act-csv-file");
  if (csvDz && csvFi) {
    csvDz.addEventListener("click", () => csvFi.click());
    csvDz.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); csvFi.click(); } });
    csvDz.addEventListener("dragover", (e) => { e.preventDefault(); csvDz.classList.add("dragover"); });
    csvDz.addEventListener("dragleave", () => csvDz.classList.remove("dragover"));
    csvDz.addEventListener("drop", (e) => {
      e.preventDefault(); csvDz.classList.remove("dragover");
      if (e.dataTransfer.files && e.dataTransfer.files[0]) stageActualsCsvFile(e.dataTransfer.files[0]);
    });
    csvFi.addEventListener("change", (e) => {
      if (e.target.files && e.target.files[0]) { stageActualsCsvFile(e.target.files[0]); csvFi.value = ""; }
    });
  }
  $("btn-csv-append").addEventListener("click", () => {
    csvImportMode = "append";
    $("btn-csv-append").classList.add("active");
    $("btn-csv-replace").classList.remove("active");
  });
  $("btn-csv-replace").addEventListener("click", () => {
    csvImportMode = "replace";
    $("btn-csv-replace").classList.add("active");
    $("btn-csv-append").classList.remove("active");
  });
  $("btn-csv-import").addEventListener("click", () => commitActualsCsvImport());
  $("btn-csv-cancel").addEventListener("click", () => {
    pendingCsvData = null;
    $("act-csv-preview").classList.add("hidden");
  });
  $("btn-jv-eq").addEventListener("click", () => applyJvMode("Equity Waterfall"));
  $("btn-jv-pda").addEventListener("click", () => applyJvMode("Landowner PDA"));
  $("btn-jv-pre-8020").addEventListener("click", () => applyJvPreset("8020"));
  $("btn-jv-pre-5050").addEventListener("click", () => applyJvPreset("5050"));
  $("btn-jv-pre-pda").addEventListener("click", () => applyJvPreset("pda"));
  $("btn-jv-refresh").addEventListener("click", () => refreshJvPanel());
  $("btn-cr-cat").addEventListener("click", () => setCostReportView("Categories"));
  $("btn-cr-det").addEventListener("click", () => setCostReportView("Detail"));
  $("btn-cr-lock-ob").addEventListener("click", () => $("confirm-lock-ob").classList.toggle("hidden"));
  $("btn-cr-lock-ob-no").addEventListener("click", () => $("confirm-lock-ob").classList.add("hidden"));
  $("btn-cr-lock-ob-yes").addEventListener("click", () => {
    $("confirm-lock-ob").classList.add("hidden");
    snapshotBudgetSheet("Original Budget");
  });
  $("btn-cr-snap-pm").addEventListener("click", () => snapshotBudgetSheet("PM Budget"));
  $("btn-cr-roll-m").addEventListener("click", () => rollCostReportMonth());
  $("btn-cr-sync").addEventListener("click", () => syncSingleSheet("Cost Report"));
  $("btn-cf-cat").addEventListener("click", () => applyCashflowView("Category"));
  $("btn-cf-gl").addEventListener("click", () => applyCashflowView("GL"));
  $("btn-cf-line").addEventListener("click", () => applyCashflowView("Line"));
  $("sel-cf-stage").addEventListener("change", () => applyCashflowStageFilter($("sel-cf-stage").value));
  $("btn-cf-sync-cols").addEventListener("click", () => applyHorizon(selectedHorizon));

  // Default Panel & Board Report Pack PDF
  $("btn-open-prefs-def").addEventListener("click", () => openPreferencesDialog("model"));
  $("btn-goto-setup").addEventListener("click", () => jumpToSheet("Setup"));
  $("btn-board-report-def")?.addEventListener("click", () => openBoardReportDialog());
}

function nudgeInput(id, delta, minV, maxV) {
  const el = $(id);
  const cur = parseInt(el.value, 10);
  const base = Number.isFinite(cur) ? cur : minV;
  const next = Math.max(minV, Math.min(maxV, base + delta));
  el.value = String(next);
  return next;
}

// ---------- WORKBOOK EVENT LISTENERS (TAB SWITCH, LOTS FILTER, SETUP LOTS SYNC) ----------

function addressIntersectsRange(addr, targetCol, rMin, rMax) {
  if (!addr) return false;
  const clean = String(addr).replace(/\$/g, "").split("!").pop();
  const parts = clean.split(":");
  const parseRef = (ref) => {
    const m = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
    return m ? { col: m[1].toUpperCase(), row: parseInt(m[2], 10) } : null;
  };
  const p1 = parseRef(parts[0]);
  const p2 = parts[1] ? parseRef(parts[1]) : p1;
  if (!p1 || !p2) return false;
  const c1 = colToIdx(p1.col), c2 = colToIdx(p2.col), tc = colToIdx(targetCol);
  const colHit = tc >= Math.min(c1, c2) && tc <= Math.max(c1, c2);
  const rowHit = Math.max(p1.row, p2.row) >= rMin && Math.min(p1.row, p2.row) <= rMax;
  return colHit && rowHit;
}

function colToIdx(col) {
  let n = 0;
  for (const ch of String(col).toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

async function attachWorkbookListeners() {
  // 1. Tab switching (isolated so nothing can block it)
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

  // 2. Live KPI refresh on workbook recalculation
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

  // 3. Lots tab Row-8 dropdown filter watcher (B8 Stage, C8 Sub Stage, J8 Status) + Sub Stage list rebuild
  try {
    await Excel.run(async (ctx) => {
      const wsLo = ctx.workbook.worksheets.getItem("Lots");
      wsLo.onChanged.add((evt) => {
        if (busy || !evt || !evt.address) return;
        const hitFilter =
          addressIntersectsRange(evt.address, "B", 8, 8) ||
          addressIntersectsRange(evt.address, "C", 8, 8) ||
          addressIntersectsRange(evt.address, "J", 8, 8);
        const hitSubCol = addressIntersectsRange(evt.address, "C", 10, lotsEndRow());
        if (hitFilter) {
          clearTimeout(lotsFilterTimer);
          lotsFilterTimer = setTimeout(() => applyLotsRow8Filter(), 120);
        } else if (hitSubCol) {
          clearTimeout(lotsFilterTimer);
          lotsFilterTimer = setTimeout(() => rebuildSubStageList(), 350);
        }
      });
      await ctx.sync();
    });
  } catch (_) {}

  // 4. Setup!H22:H71 stage name rename cascade + L22:L71 lot count watcher + C7 State->LGA auto-reset watcher
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      wsSet.onChanged.add((evt) => {
        if (!evt || !evt.address) return;
        if (addressIntersectsRange(evt.address, "H", 22, 71)) {
          if (busy) { pendingStageRename = true; return; }
          clearTimeout(setupStageRenameTimer);
          setupStageRenameTimer = setTimeout(() => handleSetupStageRename(), 180);
          return;
        }
        if (busy) return;
        if (isV32Lga && addressIntersectsRange(evt.address, "C", 7, 7)) {
          setTimeout(() => handleSetupStateChange(), 180);
          return;
        }
        if (!isRevenueTiedToLots && addressIntersectsRange(evt.address, "L", 22, 71)) {
          clearTimeout(setupLotsTimer);
          setupLotsTimer = setTimeout(() => syncLotsWithSetup(true), 250);
        }
      });
      await ctx.sync();
    });
  } catch (_) {}

  // 5. Costs!C35,C46,...,C112 parcel name rename watcher -> cascade to manual Revenue!U7:U56 & U62:U111
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      wsC.onChanged.add((evt) => {
        if (!isV27InlineLand || !evt || !evt.address) return;
        const parcelRows = [35, 46, 57, 68, 79, 90, 101, 112];
        if (parcelRows.some((r) => addressIntersectsRange(evt.address, "C", r, r))) {
          if (busy) { pendingParcelRename = true; return; }
          clearTimeout(costsParcelTimer);
          costsParcelTimer = setTimeout(() => handleCostsParcelRename(), 180);
        }
      });
      await ctx.sync();
    });
  } catch (_) {}

  // 6. Setup stage row selection watcher -> sync Stage Order & Edit Manager
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      wsSet.onSelectionChanged.add((evt) => {
        if (busy || !evt || !evt.address) return;
        const rn = parseFirstRowFromAddress(evt.address);
        if (rn !== null && rn >= 22 && rn <= 21 + currentNStages) {
          const idx = rn - 21;
          if (idx !== selectedStageIdx) {
            selectedStageIdx = idx;
            pendingRemoveStageIdx = null;
            $("stg-del-confirm").classList.add("hidden");
            clearTimeout(setupSelTimer);
            setupSelTimer = setTimeout(() => renderStageManagerUI(), 80);
          }
        }
      });
      await ctx.sync();
    });
  } catch (_) {}

  // 7. Costs line row selection watcher -> sync Selected Cost Row Manager
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      wsC.onSelectionChanged.add((evt) => {
        if (busy || !isV27InlineLand || !evt || !evt.address) return;
        const rn = parseFirstRowFromAddress(evt.address);
        if (rn === null) return;
        clearTimeout(costSelTimer);
        costSelTimer = setTimeout(() => updateSelectedCostRowFromSheet(rn), 80);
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

  for (const id of ["ctx-setup", "ctx-costs", "ctx-stdfees", "ctx-cp", "ctx-revenue", "ctx-loans", "ctx-lots", "ctx-actuals", "ctx-costrep", "ctx-cashflow", "ctx-jv", "ctx-default"]) {
    const el = $(id);
    if (el) el.classList.add("hidden");
  }

  const map = {
    "Setup": "ctx-setup",
    "Costs": "ctx-costs",
    "Standard Fees": "ctx-stdfees",
    "Critical Path": "ctx-cp",
    "Revenue": "ctx-revenue",
    "Loans": "ctx-loans",
    "Lots": "ctx-lots",
    "Actuals": "ctx-actuals",
    "Cost Report": "ctx-costrep",
    "Cashflow": "ctx-cashflow",
    "JV Waterfall": "ctx-jv",
  };
  const targetId = map[activeSheetName] || "ctx-default";
  const targetEl = $(targetId);
  if (targetEl) targetEl.classList.remove("hidden");
  if (targetId === "ctx-default") $("ctx-default-sheet").textContent = activeSheetName;
  if (targetId === "ctx-costrep" || targetId === "ctx-cashflow") refreshLivePanelStatus();
  if (targetId === "ctx-cp") refreshCriticalPathPanel();
  if (targetId === "ctx-jv") refreshJvPanel();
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

function normGstBasis(val) {
  return String(val || "").trim().toLowerCase() === "inc gst" ? "Inc GST" : "Ex GST";
}

function normGstFlag(val, fallback = "Y") {
  if (val === true) return "Y";
  if (val === false) return "N";
  const s = String(val ?? "").trim().toUpperCase();
  if (s === "Y" || s === "YES" || s === "TRUE") return "Y";
  if (s === "N" || s === "NO" || s === "FALSE") return "N";
  return fallback;
}

function shiftRevColIdx(ci, srcVer, dstV31, dstV39) {
  let c = ci;
  const srcV31 = cmpSemVer(srcVer, "1.4") >= 0;
  const srcV39 = cmpSemVer(srcVer, "1.9") >= 0;
  // Forward shifts (older schema -> newer template)
  if (!srcV31 && dstV31 && c >= 16) c += 1;
  if (!srcV39 && dstV39 && c >= 8) c += 1;
  // Reverse shifts (newer schema -> older template)
  if (srcV39 && !dstV39 && c >= 9) c -= 1;
  if (srcV31 && !dstV31 && c >= 17) c -= 1;
  return c;
}

function shiftRevFormula(val, isOnRevSheet, srcVer, dstV31, dstV39) {
  if (typeof val !== "string" || !val.startsWith("=")) return val;
  if ((cmpSemVer(srcVer, "1.9") >= 0) === Boolean(dstV39) && (cmpSemVer(srcVer, "1.4") >= 0) === Boolean(dstV31)) return val;
  const parts = val.split(/("[^"]*")/);
  const rx = /(?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|(?<![A-Za-z0-9_!'$])(\$?)([A-Z]{1,3})(\$?\d+)(?![A-Za-z0-9_!(])/g;
  for (let i = 0; i < parts.length; i += 2) {
    parts[i] = parts[i].replace(rx, (full, p, col, row) => {
      if (full.includes("!")) {
        if (/^'?Revenue'?!/i.test(full)) {
          return full.replace(/(\$?)([A-Z]{1,3})(\$?\d+)/g, (_, ap, ac, ar) => {
            const ni = shiftRevColIdx(colToIdx(ac), srcVer, dstV31, dstV39);
            return `${ap}${idxToCol(ni)}${ar}`;
          });
        }
        return full;
      }
      if (!isOnRevSheet) return full;
      const ni = shiftRevColIdx(colToIdx(col), srcVer, dstV31, dstV39);
      return `${p}${idxToCol(ni)}${row}`;
    });
  }
  return parts.join("");
}

function adaptCostFormula(val, rn, srcSchemaV11, dstV24) {
  if (val === null || val === undefined) return "";
  let out = val;
  if (typeof out === "string" && out.startsWith("=") && srcSchemaV11 !== dstV24) {
    const parts = out.split(/("[^"]*")/);
    const pat = dstV24
      ? /(?<![A-Za-z0-9_!])(\$?)S\{R\}(?![A-Za-z0-9_])/g
      : /(?<![A-Za-z0-9_!])(\$?)T\{R\}(?![A-Za-z0-9_])/g;
    const rep = dstV24 ? "$1T{R}" : "$1S{R}";
    for (let i = 0; i < parts.length; i += 2) parts[i] = parts[i].replace(pat, rep);
    out = parts.join("");
  }
  let expanded = expandRowFormula(out, rn);
  if (typeof expanded === "string" && expanded.startsWith("=")) {
    expanded = expanded.replace(
      /^=N\(INDEX\((Prog_[A-Za-z]+),\s*(\$?[ST]\d+)\)\)$/i,
      "=IF($2>0,N(INDEX($1,$2)),1)"
    );
  }
  return expanded;
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
}

function setStatus(msg, tone = "", undoable = false) {
  const el = $("status-bar");
  el.className = "status" + (tone ? ` ${tone}` : "");
  $("status-text").textContent = msg;
  const ub = $("btn-status-undo");
  if (ub) ub.classList.toggle("hidden", !(undoable && lastStageMoveUndo));
  el.classList.remove("hidden");
  if (prefDialog) {
    try { prefDialog.messageChild(JSON.stringify({ type: "status", msg, kind: tone })); } catch (_) {}
  }
}

function buildSettingsSnapshot(initialTab = null) {
  const gstCategories = [];
  for (const key of GST_CATEGORY_KEYS) {
    if (key === "land" && !isV26MultiLand) continue;
    const spec = getCostSections()[key];
    gstCategories.push({
      key,
      label: spec.label,
      basis: currentGstBasis[key] || (key === "land" ? "Inc GST" : "Ex GST"),
    });
  }
  return {
    initialTab,
    templateLabel: $("tpl-ver").textContent || "v37",
    projectTitle: $("project-subtitle").textContent || "xFEASO",
    horizon: selectedHorizon,
    autoExpandHorizon,
    projectMode: selectedMode,
    escMode: selectedEscMode,
    targetMargin: currentTargetMargin,
    discRate: currentDiscRate,
    targetIrr: currentTargetIrr,
    rlvIrrBasis: currentRlvIrrBasis,
    contMethod: currentContMethod,
    contCustomCats: currentContCustomCats,
    contCivRate: currentContCivRate,
    resiCommAt: currentResiCommAt,
    resiCommPrePct: currentResiCommPrePct,
    landMode: selectedLandMode,
    nParcels: currentNParcels,
    dutyAgg: currentDutyAgg,
    parcels: cachedParcelsSnapshot,
    gstCategories,
    isV24CostGST,
    state: currentState,
    gstTreat: currentGstTreat,
    gstRateText: fmtPercent(currentGstRate),
    tieToLots: isRevenueTiedToLots,
    isV46,
    isV47,
    jvVisible: currentJvVisible,
    moduleVis: currentModuleVis,
    goalSeekPreviewText,
    nLoans: currentNLoans,
    debtPreferred: currentDebtPreferred,
    baseRate: currentBaseRate,
    finOverride: currentFinOverride,
    loanCostScope: currentLoanCostScope,
    scenarios: scenarioSnaps,
    baselineSnapId,
    swCached: Boolean(navigator.serviceWorker && navigator.serviceWorker.controller),
    status: $("status-text").textContent || "Ready",
    statusKind: ($("status-bar")?.className || "").includes("ok") ? "ok" : ($("status-bar")?.className || "").includes("err") ? "err" : "",
  };
}

function pushSettingsSnapshot(initialTab = null) {
  if (!prefDialog) return;
  try {
    prefDialog.messageChild(JSON.stringify({ type: "snapshot", data: buildSettingsSnapshot(initialTab) }));
  } catch (_) {}
}

async function handleDialogAction(msg) {
  if (!msg || msg.type !== "action") return;
  switch (msg.cmd) {
    case "horizon": await applyHorizon(msg.val); break;
    case "autoExpandHorizon":
      autoExpandHorizon = Boolean(msg.val);
      localStorage.setItem("xfeaso_auto_horiz", autoExpandHorizon ? "1" : "0");
      setStatus(`Auto-expand horizon ${autoExpandHorizon ? "enabled" : "disabled"}.`, "ok");
      break;
    case "projectMode": await applyProjectMode(msg.val); break;
    case "setJvVisible": await applyJvVisibility(Boolean(msg.val)); break;
    case "setSheetVisible": await applyModuleSheetVisibility(msg.sheet, Boolean(msg.val)); break;
    case "setState": await applySetupState(msg.val); break;
    case "setGstTreat": await applySetupGstTreat(msg.val); break;
    case "goalSeekPreview": await runGoalSeekPreview(msg.variable, msg.metric, msg.rawTgt); break;
    case "goalSeekApply": await applyGoalSeekPending(); break;
    case "goalSeekDiscard": discardGoalSeekPending(); break;
    case "openBoardReport":
      closePrefDialog();
      await openBoardReportDialog();
      break;
    case "saveHouseDefaults": saveHouseDefaults(); break;
    case "applyHouseDefaults": await applyHouseDefaults(); break;
    case "loanCount": await applyLoans(msg.val); break;
    case "loanSettings": await applyLoanSettings(msg.patch || {}); break;
    case "saveNamedSnapshot": saveNamedScenarioSnap(msg.name, msg.notes); break;
    case "setSnapshotBaseline": setBaselineScenarioSnap(msg.id); break;
    case "deleteSnapshot": deleteScenarioSnap(msg.id); break;
    case "clearSnapshots": clearScenarioSnaps(); renderKpiDeltas(); break;
    case "escMode": await applyEscalationMode(msg.val); break;
    case "copyEscMatrix": await copySimpleToEscalationMatrix(); break;
    case "targetMargin": await applyTargetMargin(msg.val); break;
    case "discRate": await applySetupScalar("C46", msg.val, "Discount Rate", (v) => { currentDiscRate = v; }); break;
    case "targetIrr": await applySetupScalar("C47", msg.val, "Target IRR", (v) => { currentTargetIrr = v; }); break;
    case "rlvIrrBasis": await applyRlvIrrBasis(msg.val); break;
    case "contMeth": await applyV43ContMethod(msg.val); break;
    case "contCustomCats": await applyV43ContCustomCats(msg.val); break;
    case "contCivRate": await applyV43CostScalar("AF251", msg.val, "Civil Contingency %", (v) => { currentContCivRate = v; }); break;
    case "resiCommAt": await applyV43CommTiming(msg.val); break;
    case "resiCommPrePct": await applyV43CostScalar("AA1180", msg.val, "Pre-sale Comm. Split", (v) => { currentResiCommPrePct = v; }); break;
    case "landMode": await applyLandMode(msg.val); break;
    case "landParcels":
      await applyLandParcelsCount(msg.val);
      break;
    case "dutyAgg": await applyDutyAgg(msg.val); break;
    case "gstCat": await applyCategoryGstBasis(msg.cat, msg.val); break;
    case "gstAll": await applyAllGstBasis(msg.val); break;
    case "linkStdFees": await linkStandardFeesToCosts({ scope: msg.scope, categories: msg.categories, syncRowCounts: msg.syncRowCounts }); break;
    case "linkCP": await linkTimingFromCriticalPath("all"); break;
    case "tieLots": await setTieRevenueToLots(Boolean(msg.val)); break;
    case "syncLayout": await syncLayoutOnly(); break;
    case "relinkParcels": await relinkOrphanedRevenueParcels(); break;
    case "exportDeal":
      closePrefDialog();
      await exportDealJSON();
      break;
    case "openImport":
      closePrefDialog();
      $("import-modal")?.classList.remove("hidden");
      $("import-modal")?.scrollIntoView({ behavior: "smooth", block: "nearest" });
      break;
    case "copyAiPrompt":
      await copyAiImportPrompt();
      break;
    case "reloadSidebar":
      closePrefDialog();
      location.reload();
      break;
  }
  pushSettingsSnapshot();
}

function closePrefDialog() {
  if (prefDialog) {
    try { prefDialog.close(); } catch (_) {}
    prefDialog = null;
  }
}

function openPreferencesDialog(initialTab = "model") {
  const swReady = Boolean(navigator.serviceWorker && navigator.serviceWorker.controller);
  if (!inExcel || !Office?.context?.ui?.displayDialogAsync || (!navigator.onLine && !swReady)) {
    setSettingsOpen(true);
    return;
  }
  if (prefDialog) {
    pushSettingsSnapshot(initialTab);
    return;
  }
  const baseUrl = location.href.split("?")[0].replace(/[^/]+$/, "");
  const dlgUrl = `${baseUrl}settings.html?v=${encodeURIComponent(SIDEBAR_VERSION)}`;
  Office.context.ui.displayDialogAsync(dlgUrl, { height: 76, width: 58, displayInIframe: false }, (res) => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) {
      setSettingsOpen(true);
      return;
    }
    prefDialog = res.value;
    let acked = false;
    const readyTimer = setTimeout(() => {
      if (!acked) {
        try { prefDialog?.close(); } catch (_) {}
        prefDialog = null;
        setSettingsOpen(true);
        setStatus("Opened offline Preferences drawer (pop-up unreachable offline).");
      }
    }, 2000);

    prefDialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
      try {
        const msg = JSON.parse(arg.message || "{}");
        if (msg.type === "ready") {
          acked = true;
          clearTimeout(readyTimer);
          pushSettingsSnapshot(initialTab);
        } else if (msg.type === "close") {
          clearTimeout(readyTimer);
          try { prefDialog.close(); } catch (_) {}
          prefDialog = null;
        } else if (msg.type === "action") {
          handleDialogAction(msg);
        }
      } catch (_) {}
    });
    prefDialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
      clearTimeout(readyTimer);
      prefDialog = null;
    });
  });
}

function setSettingsOpen(open) {
  settingsOpen = Boolean(open);
  if (settingsOpen) openPreferencesDialog("model");
}

function renderGstSettingsUI() {
  // Cost Entry GST Basis now lives inside Settings -> Land & GST pop-up dialog.
}

async function applyCategoryGstBasis(catKey, basis) {
  const spec = getCostSections()[catKey];
  if (!spec || !spec.gstBasisCell) return;
  const target = normGstBasis(basis);
  currentGstBasis[catKey] = target;
  renderGstSettingsUI();
  renderCostMgrState();
  if (!inExcel || !isV24CostGST || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting ${spec.label} to ${target}...`);
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      safeSuspend(app);
      try { wsC.protection.unprotect(); } catch (_) {}
      wsC.getRange(spec.gstBasisCell).values = [[target]];
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();
    });
    setStatus(`${spec.label} prices set to ${target} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`GST basis update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyAllGstBasis(basis) {
  const target = normGstBasis(basis);
  for (const k of GST_CATEGORY_KEYS) {
    if (k === "land" && !isV26MultiLand) continue;
    currentGstBasis[k] = target;
  }
  renderGstSettingsUI();
  renderCostMgrState();
  if (!inExcel || !isV24CostGST || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting all cost categories to ${target}...`);
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      safeSuspend(app);
      try { wsC.protection.unprotect(); } catch (_) {}
      const secs = getCostSections();
      for (const k of GST_CATEGORY_KEYS) {
        if (k === "land" && (!isV26MultiLand || (isV27InlineLand && selectedLandMode === "Complex"))) continue;
        wsC.getRange(secs[k].gstBasisCell).values = [[target]];
      }
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();
    });
    setStatus(`All cost categories set to ${target} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`GST basis update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

function updateSetupModeSummary() {
  const el = $("setup-mode-summary");
  if (!el) return;
  const m = selectedMode === "LIVE" ? "Live" : "Feasibility";
  el.textContent = `${selectedHorizon}m · ${m} · ${selectedEscMode}`;
}

function setHorizonToggle(h) {
  const m = Number(h) || 120;
  const yrs = Math.max(1, Math.min(20, Math.round(m / 12)));
  selectedHorizon = yrs * 12;
  updateSetupModeSummary();
}

function setModeToggle(m) {
  selectedMode = String(m || "FEASIBILITY").toUpperCase() === "LIVE" ? "LIVE" : "FEASIBILITY";
  updateSetupModeSummary();
}

function setTieToggleUI(tied) {
  isRevenueTiedToLots = Boolean(tied);
  $("btn-pop-rev-lots")?.classList.toggle("hidden", isRevenueTiedToLots);
  $("setup-tie-banner")?.classList.toggle("hidden", !isRevenueTiedToLots);
}

function setEscModeUI(mode) {
  selectedEscMode = String(mode || "Simple").trim().toLowerCase() === "complex" ? "Complex" : "Simple";
  updateSetupModeSummary();
}

function setLandModeUI(mode) {
  selectedLandMode = String(mode || "Simple").trim().toLowerCase() === "complex" ? "Complex" : "Simple";
  renderCostMgrState();
}

function setDutyAggUI(yn) {
  currentDutyAgg = String(yn || "N").trim().toUpperCase() === "Y" ? "Y" : "N";
}

function syncSetupEscCols(wsSet, escMode, horizon) {
  if (!isV23ProtoA) return;
  const isComplex = String(escMode || "Simple").trim().toLowerCase() === "complex";
  if (isV35Cashflow) {
    // v46+: keep full 10-year Complex Escalation Matrix (H:Q) permanently visible (CF greys it in Simple mode)
    wsSet.getRange("N:Q").columnHidden = isV46 ? false : !isComplex;
    wsSet.getRange("R:AA").columnHidden = true;
    return;
  }
  const yrs = Math.max(1, Math.min(20, Math.round((Number(horizon) || 120) / 12)));
  if (!isComplex) {
    wsSet.getRange("N:AA").columnHidden = true;
    return;
  }
  const lastEscCol = Math.max(13, 7 + yrs); // H=8 (Yr1) .. AA=27 (Yr20); N=14 (Yr7)
  if (lastEscCol >= 14) {
    wsSet.getRange(`N:${idxToCol(lastEscCol)}`).columnHidden = false;
  }
  if (lastEscCol < 27) {
    wsSet.getRange(`${idxToCol(lastEscCol + 1)}:AA`).columnHidden = true;
  }
}

function syncSetupStageRows(wsSet, nStages) {
  if (!isV23ProtoA) return;
  const lastVis = Math.max(42, Math.min(71, 21 + Math.max(1, Number(nStages) || 10)));
  wsSet.getRange(`22:${lastVis}`).rowHidden = false;
  if (lastVis < 71) wsSet.getRange(`${lastVis + 1}:71`).rowHidden = true;
  wsSet.getRange("72:86").rowHidden = true;
}

function safeSuspend(app) {
  try { app.suspendScreenUpdatingUntilNextSync(); } catch (_) {}
  try { app.suspendApiCalculationUntilNextSync(); } catch (_) {}
}

function safeSuspendScreenOnly(app) {
  try { app.suspendScreenUpdatingUntilNextSync(); } catch (_) {}
}

async function runWithManualCalc(ctx, fn) {
  const app = ctx.workbook.application;
  app.load("calculationMode");
  await ctx.sync();
  const prevMode = app.calculationMode;
  const wasManual = prevMode === Excel.CalculationMode.manual;
  safeSuspendScreenOnly(app);
  if (!wasManual) {
    try { app.calculationMode = Excel.CalculationMode.manual; } catch (_) {}
  }
  try {
    await fn(app, wasManual);
  } finally {
    if (!wasManual) {
      try { app.calculationMode = Excel.CalculationMode.automatic; } catch (_) {}
    }
    await ctx.sync();
  }
}

function protectOptsFor(sheetName) {
  const isActuals = sheetName === "Actuals";
  return {
    allowFormatColumns: true,
    allowFormatRows: true,
    allowEditObjects: true,
    allowAutoFilter: isActuals,
    allowSort: isActuals,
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
  if (!sheets || sheets.length === 0) return;
  for (const s of sheets) s.protection.load("protected");
  await ctx.sync();
  const toLock = sheets.filter((s) => !s.protection.protected);
  if (toLock.length === 0) return;
  for (const s of toLock) {
    s.protection.protect(protectOptsFor(s.name));
  }
  try {
    await ctx.sync();
  } catch (_) {
    for (const s of toLock) {
      s.protection.protect({ allowFormatColumns: true, allowFormatRows: true });
    }
    try { await ctx.sync(); } catch (__) {}
  }
}

function hideBlockRange(ws, rStart, activeCount, capacity) {
  const act = Math.max(0, Math.min(capacity, activeCount));
  if (act > 0) ws.getRange(`${rStart}:${rStart + act - 1}`).rowHidden = false;
  if (act < capacity) ws.getRange(`${rStart + act}:${rStart + capacity - 1}`).rowHidden = true;
}

function hideBlockDelta(ws, rStart, oldActive, newActive, capacity) {
  const o = Math.max(0, Math.min(capacity, oldActive));
  const n = Math.max(0, Math.min(capacity, newActive));
  if (n === o) return;
  if (n > o) {
    ws.getRange(`${rStart + o}:${rStart + n - 1}`).rowHidden = false;
  } else {
    ws.getRange(`${rStart + n}:${rStart + o - 1}`).rowHidden = true;
  }
}

function syncComplexLandRowsV27(wsC, isComplex, nParcels, selLand, selTrC, selAcq, selAcqC) {
  const nP = Math.max(1, Math.min(8, Number(nParcels) || 2));
  wsC.getRange("4:4").rowHidden = isComplex;
  wsC.getRange("5:5").rowHidden = !isComplex;

  if (isComplex) {
    wsC.getRange("9:33").rowHidden = true;
    if (!isV32Lga) wsC.getRange("34:34").rowHidden = false;
    else wsC.getRange("34:34").rowHidden = true;
    const trCnt = Math.max(1, Math.min(5, Number(selTrC) || 2));
    for (let p = 1; p <= nP; p++) {
      const b = 35 + (p - 1) * 11;
      wsC.getRange(`${b}:${b + 2}`).rowHidden = false;
      hideBlockRange(wsC, b + 3, trCnt, 5);
      wsC.getRange(`${b + 8}:${b + 10}`).rowHidden = false;
    }
    if (nP < 8) wsC.getRange(`${35 + nP * 11}:122`).rowHidden = true;

    wsC.getRange("126:148").rowHidden = true;
    if (!isV32Lga) wsC.getRange("149:149").rowHidden = false;
    else wsC.getRange("149:149").rowHidden = true;
    const acqCnt = Math.max(0, Math.min(6, (Number(selAcqC) || 4) - 2));
    for (let p = 1; p <= nP; p++) {
      const a = 150 + (p - 1) * 12;
      wsC.getRange(`${a}:${a + 3}`).rowHidden = false;
      hideBlockRange(wsC, a + 4, acqCnt, 6);
      wsC.getRange(`${a + 10}:${a + 11}`).rowHidden = false;
    }
    if (nP < 8) wsC.getRange(`${150 + nP * 12}:245`).rowHidden = true;
    wsC.getRange("246:246").rowHidden = false;
  } else {
    wsC.getRange(isV32Lga ? "10:11" : "9:11").rowHidden = false;
    if (isV32Lga) wsC.getRange("9:9").rowHidden = true;
    hideBlockRange(wsC, 12, Math.max(0, Math.min(19, (Number(selLand) || 2) - 1)), 19);
    wsC.getRange("31:33").rowHidden = false;
    wsC.getRange("34:122").rowHidden = true;

    wsC.getRange(isV32Lga ? "127:129" : "126:129").rowHidden = false;
    if (isV32Lga) wsC.getRange("126:126").rowHidden = true;
    hideBlockRange(wsC, 130, Math.max(0, Math.min(18, (Number(selAcq) || 5) - 2)), 18);
    wsC.getRange("148:148").rowHidden = false;
    wsC.getRange("149:246").rowHidden = true;
  }
}

// ---------- 1. LIVE DASHBOARD & 5-METRIC KPI REFRESH ----------

async function refreshKpisOnly() {
  if (!inExcel || busy) return;
  try {
    let needExpandTo = 0;
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const wsCalc = ctx.workbook.worksheets.getItem("Calc");

      const lblAddr = isV23ProtoA ? "F76:F85" : "F5:F14";
      const valAddr = isV23ProtoA ? "L76:L86" : "L5:L15";
      const rChecksLbl = wsSet.getRange(lblAddr).load("values");
      const rChecksVal = wsSet.getRange(valAddr).load("values");
      const sr = getSumRows();
      const rLots = wsSum.getRange(sr.lots).load("values");
      const rNrv = wsSum.getRange(sr.nrv).load("values");
      const rCosts = wsSum.getRange(sr.totCosts).load("values");
      const rKpiMain = wsSum.getRange(sr.kpiMain).load("values");
      const rMore = isV43 ? wsSum.getRange(sr.more).load("values") : null;
      const rProjEnd = wsCalc.getRange("I1156").load("values");
      const rUnsched = isV47 ? wsCalc.getRange("H1154").load("values") : null;
      await ctx.sync();

      if (isV47 && rUnsched) {
        const nU = Math.max(0, Math.round(Number(rUnsched.values[0][0]) || 0));
        const baseChecks = (window.__xfeasoExtraChecks || []).filter((c) => !String(c.label || "").includes("cost line"));
        baseChecks.push({
          label: nU > 0 ? `${nU} unscheduled cost line${nU === 1 ? "" : "s"} (excluded from cashflow)` : "All priced cost lines scheduled",
          ok: nU === 0,
          sheet: "Costs",
        });
        window.__xfeasoExtraChecks = baseChecks;
      }

      renderKpisAndChecks(
        Number(rLots.values[0][0]) || 0,
        rNrv.values[0][0],
        rCosts.values[0][0],
        rKpiMain.values[0][0],
        rKpiMain.values[1][0],
        rKpiMain.values[3][0],
        rChecksLbl.values,
        rChecksVal.values,
        rMore ? rMore.values.map((r) => r[0]) : null
      );
      const pe = Number(rProjEnd.values[0][0]) || 0;
      if (autoExpandHorizon && pe > selectedHorizon && selectedHorizon < 240) {
        needExpandTo = Math.min(20, Math.ceil(pe / 12)) * 12;
      }
      pushSettingsSnapshot();
    });
    if (needExpandTo > selectedHorizon) {
      await applyHorizon(needExpandTo, true);
    }
  } catch (_) {}
}

function renderKpisAndChecks(lots, nrv, costs, profit, margin, irr, checksLbl, checksVal, moreKpis = null) {
  const lotsNum = Number(lots) || 0;
  lastKpis = {
    lots: lotsNum,
    nrv: Number(nrv) || 0,
    costs: Number(costs) || 0,
    profit: Number(profit) || 0,
    margin: Number(margin) || 0,
    irr: Number.isFinite(Number(irr)) ? Number(irr) : null,
  };
  $("meta-pills").textContent = `${currentNStages} stg · ${Math.round(selectedHorizon / 12)}y`;
  $("kpi-lots").textContent = lotsNum > 0 ? Math.round(lotsNum).toLocaleString("en-AU") : "0";
  $("kpi-nrv").textContent = fmtCurrency(nrv);
  $("kpi-costs").textContent = fmtCurrency(costs);
  $("kpi-profit").textContent = fmtCurrency(profit);
  $("kpi-margin").textContent = fmtPercent(margin);
  $("kpi-irr").textContent = fmtPercent(irr);
  if (Array.isArray(moreKpis) && moreKpis.length >= 2) {
    lastKpis.projIrr = typeof moreKpis[0] === "number" ? moreKpis[0] : null;
    lastKpis.npv = Number.isFinite(Number(moreKpis[1])) ? Number(moreKpis[1]) : 0;
    if ($("kpi-proj-irr")) $("kpi-proj-irr").textContent = typeof moreKpis[0] === "number" ? fmtPercent(moreKpis[0]) : String(moreKpis[0] || "—");
    if ($("kpi-proj-npv")) $("kpi-proj-npv").textContent = fmtCurrency(moreKpis[1]);
  }
  renderKpiDeltas();

  let passed = 0;
  const items = [];
  const guessHealthSheet = (lbl) => {
    const l = String(lbl || "").toLowerCase();
    if (l.includes("lot")) return "Lots";
    if (l.includes("loan") || l.includes("debt") || l.includes("fund")) return "Loans";
    if (l.includes("rev") || l.includes("sales")) return "Revenue";
    if (l.includes("cost") || l.includes("land") || l.includes("cont")) return "Costs";
    if (l.includes("cash")) return "Cashflow";
    return "Setup";
  };
  for (let i = 0; i < 10; i++) {
    const label = String(checksLbl[i][0] || `Check ${i + 1}`);
    const ok = checksVal[i][0] === true || checksVal[i][0] === 1;
    if (ok) passed++;
    items.push({ label, ok, sheet: guessHealthSheet(label) });
  }
  const extraChecks = window.__xfeasoExtraChecks || [];
  for (const ec of extraChecks) { items.push(ec); if (ec.ok) passed++; }
  const totalChecks = 10 + extraChecks.length;
  const overall = String(checksVal[10][0] || (passed === totalChecks ? "OK" : "REVIEW")).toUpperCase();
  const allOk = passed === totalChecks && overall === "OK";

  $("health-dot").className = `dot ${allOk ? "dot-ok" : "dot-warn"}`;
  $("health-badge").className = `badge ${allOk ? "badge-ok" : "badge-warn"}`;
  $("health-badge").textContent = `${passed}/${totalChecks} ${allOk ? "OK" : "REVIEW"}`;

  const listEl = $("health-list");
  listEl.innerHTML = "";
  for (const it of items) {
    const row = document.createElement("div");
    row.className = "check-item clickable" + (it.ok ? "" : " fail");
    row.title = `Jump to ${it.sheet}`;
    row.addEventListener("click", () => jumpToSheet(it.sheet));
    const dot = document.createElement("span");
    dot.className = "dot " + (it.ok ? "dot-ok" : "dot-warn");
    const txt = document.createElement("span");
    txt.textContent = it.label;
    row.appendChild(dot);
    row.appendChild(txt);
    listEl.appendChild(row);
  }
}

function showWelcomeMode(on) {
  isWelcomeMode = Boolean(on);
  $("welcome-view")?.classList.toggle("hidden", !isWelcomeMode);
  $("workbook-main")?.classList.toggle("hidden", isWelcomeMode);
  $("top-action-bar")?.classList.toggle("hidden", isWelcomeMode);
  if (isWelcomeMode) {
    $("active-tab-pill").textContent = "Start";
    $("project-subtitle").textContent = "No xFEASO template detected";
  }
}

async function refreshDashboard(silent = false) {
  if (!inExcel) return;
  try {
    await Excel.run(async (ctx) => {
      const wsActive = ctx.workbook.worksheets.getActiveWorksheet().load("id,name");
      const probeSet = ctx.workbook.worksheets.getItemOrNullObject("Setup").load("isNullObject");
      const probeSum = ctx.workbook.worksheets.getItemOrNullObject("Summary").load("isNullObject");
      const probeC   = ctx.workbook.worksheets.getItemOrNullObject("Costs").load("isNullObject");
      const probeR   = ctx.workbook.worksheets.getItemOrNullObject("Revenue").load("isNullObject");
      await ctx.sync();
      if (probeSet.isNullObject || probeSum.isNullObject || probeC.isNullObject || probeR.isNullObject) {
        showWelcomeMode(true);
        return;
      }
      showWelcomeMode(false);

      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsLn = ctx.workbook.worksheets.getItem("Loans");
      const wsList = ctx.workbook.worksheets.getItem("Lists");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const rProbeC = wsC.getRange("S121").load("formulas");
      const rProbeT121 = wsC.getRange("T121").load("formulas");
      const rProbeG64 = wsC.getRange("G64").load("formulas");
      const rProbeW62 = wsC.getRange("W62").load("formulas");
      const rProbeX62 = wsC.getRange("X62").load("formulas");
      const rProbeY62 = wsC.getRange("Y62").load("formulas");
      const rProbeY251 = wsC.getRange("Y251").load("formulas");
      const rProbeG67 = wsC.getRange("G67").load("values");
      const rProbeG256 = wsC.getRange("G256").load("values");
      const rProbeJ3 = wsC.getRange("J3").load("values");
      const rProbeL3 = wsC.getRange("L3").load("values");
      const rProbeJ125 = wsC.getRange("J125").load("values");
      const rProbeL4 = wsSet.getRange("L4").load("values");
      const rProbeR = wsR.getRange("E7").load("formulas");
      const rProbeRF7 = wsR.getRange("F7").load("formulas");
      const rProbeRX7 = wsR.getRange("X7").load("formulas");
      const rProbeV1 = wsC.getRange("V1").load("values");
      const rProbeLoB5 = wsLo.getRange("B5").load("formulas");
      const rTargetMargin = wsSet.getRange("C16").load("values");
      const rParcelSnap = wsC.getRange("Z35:AG42").load("values");
      const rParcelRowBasis = Array.from({ length: 8 }, (_, i) => wsC.getRange(`F${35 + i * 11}`).load("values"));
      const rTieC4 = wsR.getRange("C4").load("values");
      const rTieD4 = wsR.getRange("D4").load(["values", "formulas"]);
      const rName = wsSet.getRange("C5").load("values");
      const rState7 = wsSet.getRange("C7").load("values");
      const rGstTreat21 = wsSet.getRange("C21").load("values");
      const rGstTreat22 = wsSet.getRange("C22").load("values");
      const rGstRate = wsList.getRange("Z4").load("values");
      const rStages = wsSet.getRange("H20").load("values");
      const rSetupStageHL = wsSet.getRange("H22:L71").load("values");
      const rHoriz = wsSet.getRange("C17").load("values");
      const rMode18 = wsSet.getRange("C18").load("values");
      const rMode20 = wsSet.getRange("C20").load("values");
      const rContOld = wsSet.getRange("C38").load("values");
      const rContNew = wsC.getRange("C62").load("values");
      const rContNew27 = wsC.getRange("C251").load("values");
      const rChecksLblOld = wsSet.getRange("F5:F14").load("values");
      const rChecksValOld = wsSet.getRange("L5:L15").load("values");
      const rChecksLblNew = wsSet.getRange("F76:F85").load("values");
      const rChecksValNew = wsSet.getRange("L76:L86").load("values");

      const rSuper = wsR.getRange("F60").load("values");
      const rLoans = wsLn.getRange("D4").load("values");
      const rLoansV46 = wsLn.getRange("AA4:AJ4").load("values");
      const rLoanBaseD6 = wsLn.getRange("D6").load("values");
      const rLoanBaseD9 = wsLn.getRange("D9").load("values");
      const rLoanRefiD5 = wsLn.getRange("D5").load("values");
      const rLoanOvrD174 = wsLn.getRange("D174").load("values");
      const rLoanNames20 = wsLn.getRange("C14:C33").load("values");
      const wsJVChk = ctx.workbook.worksheets.getItemOrNullObject("JV Waterfall");
      wsJVChk.load(["isNullObject", "visibility"]);
      const modSheetNames = ["Lots", "Standard Fees", "Sensitivity", "Gantt"];
      const modSheets = modSheetNames.map((nm) => {
        const w = ctx.workbook.worksheets.getItemOrNullObject(nm);
        w.load(["isNullObject", "visibility"]);
        return { nm, w };
      });
      const srInit = getSumRows(isV45);
      const rLots = wsSum.getRange(srInit.lots).load("values");
      const rNrv = wsSum.getRange(srInit.nrv).load("values");
      const rCosts = wsSum.getRange(srInit.totCosts).load("values");
      const rKpiMain = wsSum.getRange(srInit.kpiMain).load("values");
      const rSumMore = wsSum.getRange(srInit.more).load("values");
      const rSetupV43 = wsSet.getRange("C46:C48").load("values");
      const rContV43 = wsC.getRange("AA251:AF251").load("values");
      const rCommAtV43 = wsC.getRange("E1180").load("values");
      const rCommPreV43 = wsC.getRange("AA1180").load("values");

      const selCellsLegacy = {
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
      const selCellsV27 = {
        land: wsC.getRange("C9").load("values"),
        land_c: wsC.getRange("C34").load("values"),
        acq: wsC.getRange("C126").load("values"),
        acq_c: wsC.getRange("C149").load("values"),
        prof_g: wsC.getRange("C257").load("values"),
        prof_r: wsC.getRange("C258").load("values"),
        civil_g: wsC.getRange("C564").load("values"),
        civil_r: wsC.getRange("C565").load("values"),
        stat_g: wsC.getRange("C871").load("values"),
        stat_r: wsC.getRange("C872").load("values"),
        mkt: wsC.getRange("C1178").load("values"),
        hold: wsC.getRange("C1214").load("values"),
        bond_g: wsC.getRange("C1251").load("values"),
        bond_r: wsC.getRange("C1252").load("values"),
      };
      const gstBasisLegacy = {};
      const gstBasisV27 = {};
      const secsLegacy = getCostSections(false, "Simple");
      const secsV27 = getCostSections(true, "Simple");
      for (const k of GST_CATEGORY_KEYS) {
        gstBasisLegacy[k] = wsC.getRange(secsLegacy[k].gstBasisCell).load("values");
        gstBasisV27[k] = wsC.getRange(secsV27[k].gstBasisCell).load("values");
      }

      await ctx.sync();

      sheetIdToName.set(wsActive.id, wsActive.name);
      setActiveContext(wsActive.name);

      const g67Val = String(rProbeG67.values[0][0] || "").trim();
      const g256Val = String(rProbeG256.values[0][0] || "").trim();
      const j3Val = String(rProbeJ3.values[0][0] || "").trim();
      const l3Num = Number(rProbeL3.values[0][0]);
      const fY251 = String(rProbeY251.formulas[0][0] || "").toUpperCase();
      isV27InlineLand = (g256Val === "Ex GST" || g256Val === "Inc GST") && fY251.includes("MATCH(C251") && (j3Val === "Simple" || j3Val === "Complex") && Number.isFinite(l3Num) && l3Num >= 1;
      isV24CostGST = isV27InlineLand || g67Val === "Ex GST" || g67Val === "Inc GST";
      const f121 = String((isV24CostGST ? rProbeT121 : rProbeC).formulas[0][0] || "");
      const fG64 = String(rProbeG64.formulas[0][0] || "").toUpperCase();
      const fY62 = String(rProbeY62.formulas[0][0] || "").toUpperCase();
      const fX62 = String(rProbeX62.formulas[0][0] || "").toUpperCase();
      const fW62 = String(rProbeW62.formulas[0][0] || "").toUpperCase();
      isV25MarginCol = isV27InlineLand || (isV24CostGST && fY62.includes("MATCH(C62"));
      isV26MultiLand = isV27InlineLand || (isV25MarginCol && (j3Val === "Simple" || j3Val === "Complex"));
      const fContProbe = isV27InlineLand ? fY251 : isV25MarginCol ? fY62 : isV24CostGST ? fX62 : fW62;
      const escL4 = String(rProbeL4.values[0][0] || "").trim();
      const fE7 = String(rProbeR.formulas[0][0] || "").toUpperCase();
      const fF7 = String(rProbeRF7.formulas[0][0] || "").toUpperCase();
      const fX7 = String(rProbeRX7.formulas[0][0] || "").toUpperCase();

      isV19Decoupled = isV27InlineLand || (f121.includes("$C$69") && !f121.includes("$C$68"));
      isV20LinkedLots = fE7.startsWith("=") && fE7.includes("SETUP!L22");
      isV22OverrideCont = isV27InlineLand || fG64.includes("G65");
      isV23ProtoA = escL4 === "Simple" || escL4 === "Complex";
      isV23ContOnCosts = isV27InlineLand || fContProbe.includes("MATCH(C62");
      const tv = parseTemplateVersion(rProbeV1.values[0][0]);
      const fLoB5 = String(rProbeLoB5.formulas[0][0] || "");
      isV47 = isV27InlineLand && tv >= 47;
      isV46 = isV27InlineLand && tv >= 46;
      isV45 = isV27InlineLand && tv >= 45;
      isV44 = isV27InlineLand && tv >= 44;
      isV43 = isV27InlineLand && tv >= 43;
      isV42 = isV27InlineLand && tv >= 42;
      if (isV43) {
        const dR = Number(rSetupV43.values[0][0]); if (Number.isFinite(dR)) currentDiscRate = dR;
        const tI = Number(rSetupV43.values[1][0]); if (Number.isFinite(tI)) currentTargetIrr = tI;
        currentRlvIrrBasis = String(rSetupV43.values[2][0] || "Project IRR").trim() === "Equity IRR" ? "Equity IRR" : "Project IRR";
        const c43 = rContV43.values[0] || [];
        currentContCustomCats = {
          prof: String(c43[0] || "Y").toUpperCase() === "Y",
          civ:  String(c43[1] || "Y").toUpperCase() === "Y",
          stat: String(c43[2] || "Y").toUpperCase() === "Y",
          mkt:  String(c43[3] || "N").toUpperCase() === "Y",
          hold: String(c43[4] || "N").toUpperCase() === "Y",
        };
        const ccR = Number(c43[5]); currentContCivRate = Number.isFinite(ccR) ? ccR : 0;
        currentResiCommAt = String(rCommAtV43.values[0][0] || "Settlement").trim() || "Settlement";
        const cpP = Number(rCommPreV43.values[0][0]); currentResiCommPrePct = Number.isFinite(cpP) ? cpP : 0.5;
        renderRlvIrrBasisUI();
      }
      isV40 = isV27InlineLand && tv >= 40;
      isV39 = isV27InlineLand && tv >= 39;
      isV36CfLayout = isV27InlineLand && tv >= 36;
      isV35Cashflow = isV27InlineLand && tv >= 35;
      isV34CritPath = isV27InlineLand && tv >= 34;
      isV33EscNSR = isV27InlineLand && tv >= 33;
      isV32Lga = isV27InlineLand && tv >= 32;
      isV28Polish = isV27InlineLand && (fX7.includes("LP_NAMES") || tv >= 28);
      isV31SpreadFreq = isV28Polish && tv >= 31;
      isV30Lots5k = (isV28Polish && tv >= 30) || fLoB5.includes("5009");
      isV29StdFees = isV28Polish && tv >= 29;
      lotsMaxRows = isV30Lots5k ? 5000 : 1500;
      const tmNum = Number(rTargetMargin.values[0][0]);
      currentTargetMargin = Number.isFinite(tmNum) ? tmNum : 0.2;

      $("tpl-ver").textContent = (isV27InlineLand && tv >= 28) ? `v${tv}` : (isV27InlineLand ? "v27" : isV26MultiLand ? "v26" : isV25MarginCol ? "v25" : isV24CostGST ? "v24" : isV23ProtoA ? "v23" : isV22OverrideCont ? "v22" : isV20LinkedLots ? "v21" : isV19Decoupled ? "v19" : "v18");
      currentState = String(rState7.values[0][0] || "QLD").trim().toUpperCase() || "QLD";
      currentGstTreat = String((isV32Lga ? rGstTreat22 : rGstTreat21).values[0][0] || "—");
      const gstRateNum = Number(rGstRate.values[0][0]);
      currentGstRate = Number.isFinite(gstRateNum) && gstRateNum > 0 ? gstRateNum : 0.1;
      const gstBasisCells = isV27InlineLand ? gstBasisV27 : gstBasisLegacy;
      for (const k of GST_CATEGORY_KEYS) {
        if (k === "land" && !isV26MultiLand) {
          currentGstBasis[k] = "Inc GST";
        } else {
          currentGstBasis[k] = isV24CostGST ? normGstBasis(gstBasisCells[k].values[0][0]) : "Ex GST";
        }
      }
      if (isV27InlineLand) {
        currentNParcels = Math.max(1, Math.min(8, l3Num || 2));
        setDutyAggUI(rProbeJ125.values[0][0]);
        const snapVals = rParcelSnap.values || [];
        cachedParcelNames = Array.from({ length: 8 }, (_, i) => String((snapVals[i] && snapVals[i][0]) || `Parcel ${i + 1}`).trim());
        cachedParcelsSnapshot = Array.from({ length: currentNParcels }, (_, i) => ({
          idx: i + 1,
          name: cachedParcelNames[i],
          treatment: String((snapVals[i] && snapVals[i][7]) || "Taxable Supply (Full GST)"),
          basis: normGstBasis(rParcelRowBasis[i]?.values?.[0]?.[0] || "Inc GST"),
          price: Number(snapVals[i] && snapVals[i][2]) || 0,
        }));
      } else if (isV26MultiLand) {
        try {
          const wsLP = ctx.workbook.worksheets.getItem("Land Parcels");
          const rLpCnt = wsLP.getRange("C4").load("values");
          const rLpAgg = wsLP.getRange("I4").load("values");
          await ctx.sync();
          currentNParcels = Math.max(1, Math.min(10, Number(rLpCnt.values[0][0]) || 2));
          setDutyAggUI(rLpAgg.values[0][0]);
        } catch (_) {}
      } else {
        currentNParcels = 2;
        setDutyAggUI("N");
      }
      setLandModeUI(isV26MultiLand ? j3Val : "Simple");

      const tieRaw = isV23ContOnCosts ? rTieC4.values[0][0] : rTieD4.values[0][0];
      const tieVal = String(tieRaw || "").trim().toUpperCase();
      setTieToggleUI(tieVal === "TIED TO LOTS" || fF7.includes("AVERAGEIFS(LOT_AREA"));
      setEscModeUI(isV23ProtoA ? escL4 : "Simple");

      const projName = String(rName.values[0][0] || "").trim();
      const nStages = Number(rStages.values[0][0]) || 10;
      const horizon = Number(rHoriz.values[0][0]) || 120;
      const mode = String((isV23ProtoA ? rMode18.values[0][0] : rMode20.values[0][0]) || "FEASIBILITY");
      const contMeth = String((isV27InlineLand ? rContNew27.values[0][0] : isV23ContOnCosts ? rContNew.values[0][0] : rContOld.values[0][0]) || "% of project costs (excl. land)");
      const rChecksLbl = isV23ProtoA ? rChecksLblNew : rChecksLblOld;
      const rChecksVal = isV23ProtoA ? rChecksValNew : rChecksValOld;
      const nSuper = Number(rSuper.values[0][0]) || 0;
      const nLoans = isV46 ? (Number(rLoansV46.values[0][8]) || 0) : (Number(rLoans.values[0][0]) || 0);
      currentDebtPreferred = String(isV46 ? (rLoansV46.values[0][9] || "Y") : (rLoanRefiD5.values[0][0] || "Y")).toUpperCase() === "N" ? "N" : "Y";
      const brRaw = Number(isV46 ? rLoanBaseD9.values[0][0] : rLoanBaseD6.values[0][0]);
      if (Number.isFinite(brRaw)) currentBaseRate = brRaw;
      currentFinOverride = String(rLoanOvrD174.values[0][0] || "N").toUpperCase() === "Y" ? "Y" : "N";
      if (isV46) {
        const sv = rLoansV46.values[0];
        const yn = (x) => String(x || "Y").toUpperCase() !== "N";
        currentLoanCostScope = { prof: yn(sv[0]), civ: yn(sv[1]), cont: yn(sv[2]), stat: yn(sv[3]), mkt: yn(sv[4]), hold: yn(sv[5]), bond: yn(sv[6]), cust: yn(sv[7]) };
      }
      currentJvVisible = !wsJVChk.isNullObject && wsJVChk.visibility === Excel.SheetVisibility.visible;
      for (const ms of modSheets) {
        if (!ms.w.isNullObject) currentModuleVis[ms.nm] = ms.w.visibility === Excel.SheetVisibility.visible;
      }
      cachedLoanList = Array.from({ length: Math.min(20, nLoans) }, (_, i) => ({
        idx: i + 1,
        name: String((rLoanNames20.values[i] && rLoanNames20.values[i][0]) || `Loan ${i + 1}`).trim(),
      }));
      renderLoanManagerUI();

      currentNStages = nStages;
      cachedStageList = Array.from({ length: Math.min(50, nStages) }, (_, i) => {
        const row = rSetupStageHL.values[i] || [];
        return {
          idx: i + 1,
          name: String(row[0] || `Stage ${i + 1}`).trim(),
          lots: Number(row[4]) || 0,
        };
      });
      renderStageManagerUI();
      currentNSuper = nSuper;
      currentNLoans = nLoans;
      currentSelectors = {};
      const selCells = isV27InlineLand ? selCellsV27 : selCellsLegacy;
      for (const [k, rg] of Object.entries(selCells)) {
        currentSelectors[k] = Number(rg.values[0][0]) || 0;
      }
      if (isV44) {
        try {
          const bases = getCustBases(isV45);
          const rCustLoads = bases.map((b) => [
            wsC.getRange(`D${b}`).load("values"),
            wsC.getRange(`C${b + 1}`).load("values"),
            wsC.getRange(`G${b}`).load("values"),
            isV45 ? wsC.getRange(`C${b + 2}`).load("values") : null,
          ]);
          await ctx.sync();
          custSections = rCustLoads.map((arr, i) => ({
            idx: i + 1,
            name: String(arr[0].values[0][0] || `Custom Section ${i + 1}`).trim(),
            rows: Math.max(0, Math.min(isV45 ? 10 : 40, Number(arr[1].values[0][0]) || 0)),
            stageRows: isV45 && arr[3] ? Math.max(0, Math.min(50, Number(arr[3].values[0][0]) || 0)) : 0,
            gstBasis: normGstBasis(arr[2].values[0][0]),
          }));
          for (const cs of custSections) {
            currentSelectors[`cust${cs.idx}`] = cs.rows;
            if (isV45) currentSelectors[`cust${cs.idx}_r`] = cs.stageRows;
          }
          renderCustomSectionsUI();
        } catch (_) {}
      }
      renderGstSettingsUI();
      renderCostMgrState();
      $("in-sup-cnt").value = String(nSuper);
      $("in-ln-cnt").value = String(nLoans);
      $("in-stages").value = String(nStages);
      setHorizonToggle(horizon);
      setModeToggle(mode);
      currentContMethod = contMeth;

      $("project-subtitle").textContent = projName || "Blank Template";

      // v0.23 Live integrity telemetry: duplicate stage names + offline rename banner
      try {
        const rPrevStg = wsList.getRange("AH4:AH53").load("values");
        const rLotStgB = wsLo.getRange(`B10:B${Math.min(lotsEndRow(), 5009)}`).load("values");
        await ctx.sync();
        const activeNames = cachedStageList.map((s) => String(s.name || "").trim());
        const activeLow = new Set(activeNames.map((n) => n.toLowerCase()));
        const dupNames = activeNames.filter((n, idx) => activeNames.findIndex((x) => x.toLowerCase() === n.toLowerCase()) !== idx);
        let orphanLots = 0;
        for (const lr of rLotStgB.values) {
          const lv = String(lr[0] || "").trim();
          if (lv && !activeLow.has(lv.toLowerCase())) orphanLots++;
        }
        window.__xfeasoExtraChecks = [
          { label: dupNames.length === 0 ? "Stage names unique" : `Duplicate stage name: ${dupNames[0]}`, ok: dupNames.length === 0, sheet: "Setup" },
          { label: orphanLots === 0 ? "No orphaned lots" : `${orphanLots} orphaned lot row${orphanLots === 1 ? "" : "s"} (stage mismatch)`, ok: orphanLots === 0, sheet: "Lots" },
        ];
        if (isV47) {
          const rUnschedD = wsCalc.getRange("H1154").load("values");
          await ctx.sync();
          const nU = Math.max(0, Math.round(Number(rUnschedD.values[0][0]) || 0));
          window.__xfeasoExtraChecks.push({
            label: nU > 0 ? `${nU} unscheduled cost line${nU === 1 ? "" : "s"} (excluded from cashflow)` : "All priced cost lines scheduled",
            ok: nU === 0,
            sheet: "Costs",
          });
        }
        const prevAny = rPrevStg.values.some((r) => String(r[0] || "").trim() !== "");
        const offDiffs = [];
        if (prevAny) {
          for (let i = 0; i < Math.min(50, nStages); i++) {
            const pv = String((rPrevStg.values[i] && rPrevStg.values[i][0]) || "").trim();
            const cv = activeNames[i] || "";
            if (pv && cv && pv.toLowerCase() !== cv.toLowerCase()) {
              offDiffs.push(`"${pv}" -> "${cv}"`);
            }
          }
        }
        const ob = $("offline-rename-banner");
        if (ob && offDiffs.length > 0 && orphanLots > 0) {
          $("offline-rename-msg").textContent = `Detected ${offDiffs.length} rename${offDiffs.length === 1 ? "" : "s"} (${offDiffs.slice(0, 2).join(", ")}) with ${orphanLots} lot row${orphanLots === 1 ? "" : "s"} still using old names.`;
          ob.classList.remove("hidden");
        } else if (ob) {
          ob.classList.add("hidden");
        }
      } catch (_) {
        window.__xfeasoExtraChecks = [];
      }

      renderKpisAndChecks(
        Number(rLots.values[0][0]) || 0,
        rNrv.values[0][0],
        rCosts.values[0][0],
        rKpiMain.values[0][0],
        rKpiMain.values[1][0],
        rKpiMain.values[3][0],
        rChecksLbl.values,
        rChecksVal.values,
        isV43 ? rSumMore.values.map((r) => r[0]) : null
      );
      pushSettingsSnapshot();
    });
    if (isV34CritPath) refreshCriticalPathPanel();
    if (isV39 && activeSheetName === "JV Waterfall") refreshJvPanel();
  } catch (err) {
    if (!silent) setStatus(`Refresh warning: ${friendlyErr(err)}`, "err");
  }
}

function renderCostMgrState() {
  const key = $("sel-cost-sec").value;
  const spec = getCostSections()[key];
  const gVal = currentSelectors[spec.gKey] ?? 0;
  $("lbl-g-stepper").textContent = spec.gLbl || "Global";
  const inG = $("in-g-cnt");
  inG.min = String(spec.minG);
  inG.max = String(spec.maxG);
  inG.value = String(gVal);

  const inR = $("in-r-cnt");
  if (spec.multiStage) {
    const rVal = currentSelectors[spec.rKey] ?? 0;
    const capS = spec.maxStageRows || 250;
    const capG = spec.stageOffset || 50;
    const maxR = Math.floor(capS / Math.max(1, currentNStages));
    inR.min = "0";
    inR.max = String(maxR);
    inR.value = String(rVal);
    inR.disabled = false;
    $("stage-stepper").classList.remove("disabled");
    $("cost-sec-meta").textContent = `${gVal + currentNStages * rVal}/${capG + capS} rows`;
  } else {
    inR.value = "";
    inR.placeholder = "—";
    inR.disabled = true;
    $("stage-stepper").classList.add("disabled");
    $("cost-sec-meta").textContent = `${gVal}/${spec.maxG}`;
  }
}

function renderPreviewSample() {
  $("tpl-ver").textContent = "v40";
  isV24CostGST = true;
  isV25MarginCol = true;
  isV26MultiLand = true;
  isV27InlineLand = true;
  isV28Polish = true;
  isV29StdFees = true;
  isV30Lots5k = true;
  isV31SpreadFreq = true;
  isV32Lga = true;
  isV33EscNSR = true;
  isV34CritPath = true;
  isV35Cashflow = true;
  isV36CfLayout = true;
  isV39 = true;
  isV40 = true;
  renderCfViewUI("GL");
  renderCpControlsUI();
  lotsMaxRows = 5000;
  for (const k of GST_CATEGORY_KEYS) currentGstBasis[k] = k === "land" ? "Inc GST" : "Ex GST";
  setLandModeUI("Simple");
  setDutyAggUI("N");
  renderGstSettingsUI();
  setTieToggleUI(false);
  setEscModeUI("Simple");
  $("health-dot").className = "dot dot-ok";
  $("health-badge").className = "badge badge-ok";
  $("health-badge").textContent = "10/10 OK";
  $("meta-pills").textContent = "Preview · 10 stg · 120m";
  $("kpi-lots").textContent = "0";
  $("kpi-nrv").textContent = "$0";
  $("kpi-costs").textContent = "$0";
  $("kpi-profit").textContent = "$0";
  $("kpi-margin").textContent = "0.0%";
  $("kpi-irr").textContent = "n/a";
  $("in-stages").value = "10";
  currentSelectors = { land: 2, acq: 5, prof_g: 10, prof_r: 6, civil_g: 6, civil_r: 5, stat_g: 0, stat_r: 6, mkt: 6, hold: 6, bond_g: 2, bond_r: 2 };
  currentNStages = 10;
  cachedStageList = Array.from({ length: 10 }, (_, i) => ({ idx: i + 1, name: `Stage ${i + 1}`, lots: 0 }));
  selectedStageIdx = 1;
  renderStageManagerUI();
  currentNSuper = 0;
  currentNLoans = 11;
  $("in-sup-cnt").value = "0";
  $("in-ln-cnt").value = "11";
  renderCostMgrState();
  setHorizonToggle(120);
  setModeToggle("FEASIBILITY");
}

// ---------- 2. INSTANT HORIZON, PROJECT MODE, CONTINGENCY & STAGES ----------

async function applyHorizon(h, isAuto = false) {
  const yrs = Math.max(1, Math.min(20, Math.round((Number(h) || 120) / 12)));
  const targetH = yrs * 12;
  setHorizonToggle(targetH);
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(isAuto ? `Auto-expanding horizon to ${yrs} yrs (${targetH}m)...` : `Switching model horizon to ${yrs} yrs (${targetH}m)...`);

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsCP = isV34CritPath ? ctx.workbook.worksheets.getItem("Critical Path") : null;
      const wsCF = isV35Cashflow ? ctx.workbook.worksheets.getItem("Cashflow") : null;
      const rCPm = isV34CritPath ? wsCP.getRange("G17").load("values") : null;
      const rCPSm = isV34CritPath ? wsCP.getRange("K6").load("values") : null;
      const rCF5 = isV35Cashflow ? wsCF.getRange("C5:E5").load("values") : null;
      if (isV34CritPath || isV35Cashflow) await ctx.sync();

      const monthSheets = [
        { ws: ctx.workbook.worksheets.getItem("Calc"), nm: "Calc", firstCol: 11 },
        { ws: ctx.workbook.worksheets.getItem("Funding"), nm: "Funding", firstCol: 11 },
        { ws: wsCF || ctx.workbook.worksheets.getItem("Cashflow"), nm: "Cashflow", firstCol: 11 },
        { ws: ctx.workbook.worksheets.getItem("Loans"), nm: "Loans", firstCol: 11 },
        { ws: ctx.workbook.worksheets.getItem("Gantt"), nm: "Gantt", firstCol: 8 },
      ];

      await runWithManualCalc(ctx, async () => {
        try { wsSet.protection.unprotect(); } catch (_) {}
        if (wsCP) { try { wsCP.protection.unprotect(); } catch (_) {} }
        for (const ms of monthSheets) { try { ms.ws.protection.unprotect(); } catch (_) {} }
        if (wsCP) {
          syncCriticalPathCols(wsCP, currentNStages, targetH, String(rCPm.values[0][0] || "Basic"), String(rCPSm.values[0][0] || "Global"));
        }
        if (wsCF) {
          const stgVal = String(rCF5.values[0][0] || "All stages").trim();
          const vVal = String(rCF5.values[0][2] || "GL").trim();
          if (vVal !== "Line") {
            syncCashflowStageBreakdown(wsCF, stgVal, currentNStages);
          }
        }

        wsSet.getRange("C17").values = [[targetH]];
        syncSetupEscCols(wsSet, selectedEscMode, targetH);
        for (const ms of monthSheets) {
          ms.ws.getRange(`${idxToCol(ms.firstCol)}:${idxToCol(ms.firstCol + targetH - 1)}`).columnHidden = false;
          if (targetH < 240) {
            ms.ws.getRange(`${idxToCol(ms.firstCol + targetH)}:${idxToCol(ms.firstCol + 239)}`).columnHidden = true;
          }
        }

        try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
        for (const ms of monthSheets) { try { ms.ws.protection.protect(protectOptsFor(ms.nm)); } catch (_) {} }
      });
    });

    setStatus(
      isAuto
        ? `Auto-expanded horizon to ${yrs} yrs (${targetH}m) to cover cashflows (${((performance.now() - t0) / 1000).toFixed(1)}s)`
        : `Horizon set to ${yrs} yrs (${targetH}m) in ${((performance.now() - t0) / 1000).toFixed(1)}s`,
      "ok"
    );
    if (!isAuto) refreshKpisOnly();
  } catch (err) {
    setStatus(`Horizon update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyProjectMode(mode) {
  const targetMode = String(mode).toUpperCase() === "LIVE" ? "LIVE" : "FEASIBILITY";
  const isLive = targetMode === "LIVE";
  setModeToggle(targetMode);
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Switching Project Mode to ${targetMode}...`);

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsAct = ctx.workbook.worksheets.getItem("Actuals");
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");

      safeSuspend(app);
      try { wsSet.protection.unprotect(); } catch (_) {}
      try { wsC.protection.unprotect(); } catch (_) {}

      wsSet.getRange(isV23ProtoA ? "C18" : "C20").values = [[targetMode]];
      wsC.getRange(getCostCols().liveCols).columnHidden = !isLive;
      wsAct.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      wsCR.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;

      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();
    });

    const liveColsLbl = getCostCols().liveCols;
    setStatus(
      isLive
        ? `Live mode enabled (Actuals, Cost Report & Costs ${liveColsLbl} shown) in ${((performance.now() - t0) / 1000).toFixed(1)}s`
        : `Feasibility mode enabled (Actuals, Cost Report & Costs ${liveColsLbl} hidden) in ${((performance.now() - t0) / 1000).toFixed(1)}s`,
      "ok"
    );
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Project Mode update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyEscalationMode(mode) {
  const target = String(mode || "Simple").trim().toLowerCase() === "complex" ? "Complex" : "Simple";
  setEscModeUI(target);
  if (!inExcel || !isV23ProtoA || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Switching Escalation to ${target} mode...`);

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const rH = wsSet.getRange("C17").load("values");
      await ctx.sync();
      const h = Number(rH.values[0][0]) || selectedHorizon;

      safeSuspend(app);
      try { wsSet.protection.unprotect(); } catch (_) {}
      wsSet.getRange("L4").values = [[target]];
      syncSetupEscCols(wsSet, target, h);
      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      await ctx.sync();
    });

    const maxYrs = isV35Cashflow ? 10 : (selectedHorizon >= 240 ? 20 : 10);
    setStatus(
      target === "Complex"
        ? `Complex Escalation active (Years 1–${maxYrs} matrix expanded) in ${((performance.now() - t0) / 1000).toFixed(1)}s`
        : `Simple Escalation active (Years 7–${maxYrs} hidden) in ${((performance.now() - t0) / 1000).toFixed(1)}s`,
      "ok"
    );
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Escalation switch failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function copySimpleToEscalationMatrix() {
  if (!inExcel || !isV23ProtoA || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Filling 6×${isV35Cashflow ? 10 : 20} Escalation Matrix from Simple rates...`);
  try {
    let cRate = 0.03, rRate = 0.03;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const rRates = wsSet.getRange("J5:J6").load("values");
      await ctx.sync();

      cRate = Number(rRates.values[0][0]);
      rRate = Number(rRates.values[1][0]);
      if (!Number.isFinite(cRate)) cRate = 0.03;
      if (!Number.isFinite(rRate)) rRate = 0.03;

      const colsN = isV35Cashflow ? 10 : 20;
      const mat = [
        Array(colsN).fill(rRate), // Row 9: Residential Revenue
        Array(colsN).fill(rRate), // Row 10: Superlot Revenue
        Array(colsN).fill(cRate), // Row 11: Professional Fees
        Array(colsN).fill(cRate), // Row 12: Civil & Landscaping
        Array(colsN).fill(cRate), // Row 13: Statutory Fees
        Array(colsN).fill(cRate), // Row 14: Mkt, Holding & Other
      ];

      safeSuspend(app);
      try { wsSet.protection.unprotect(); } catch (_) {}
      wsSet.getRange(isV35Cashflow ? "H9:Q14" : "H9:AA14").values = mat;
      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      await ctx.sync();
    });

    setStatus(
      `Matrix filled (Rev ${(rRate * 100).toFixed(1)}% · Cost ${(cRate * 100).toFixed(1)}%) in ${((performance.now() - t0) / 1000).toFixed(1)}s`,
      "ok"
    );
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Matrix fill failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyLandMode(mode) {
  const target = String(mode || "Simple").trim().toLowerCase() === "complex" ? "Complex" : "Simple";
  const isComplex = target === "Complex";
  setLandModeUI(target);
  if (!inExcel || !isV26MultiLand || busy) return;
  busy = true;
  const t0 = performance.now();
  let migratedToP1 = false;
  setStatus(`Switching Land Acquisition to ${target} mode...`);
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      if (isV27InlineLand) {
        const lay = getCostLayout(true);
        const wsSet = ctx.workbook.worksheets.getItem("Setup");
        const rL3 = wsC.getRange("L3").load("values");
        const rC9 = wsC.getRange("C9").load("values");
        const rC34 = wsC.getRange("C34").load("values");
        const rC126 = wsC.getRange("C126").load("values");
        const rC149 = wsC.getRange("C149").load("values");
        const rPPrices = isComplex ? Array.from({ length: 8 }, (_, i) => wsC.getRange(`C${36 + i * 11}`).load("values")) : null;
        const rC4 = isComplex ? wsC.getRange("C4").load(["values", "formulas"]) : null;
        const rG3 = isComplex ? wsC.getRange("G3").load("values") : null;
        const suLay = getSetupLayout(isV32Lga, isV23ContOnCosts, isV23ProtoA);
        const rTreat = isComplex ? wsSet.getRange(`C${suLay.gstTreat}`).load("values") : null;
        const rMs = isComplex ? wsSet.getRange(`C${suLay.msOvr}`).load(["values", "formulas"]) : null;
        const rTrSimple = isComplex ? wsC.getRange("B11:H15").load(["values", "formulas"]) : null;
        const rBalSimple = isComplex ? wsC.getRange("H31").load(["values", "formulas"]) : null;
        const rAcqSimple = isComplex ? wsC.getRange("B128:R135").load(["values", "formulas"]) : null;
        await ctx.sync();

        const nParcels = Math.max(1, Math.min(8, Number(rL3.values[0][0]) || 2));
        const selLand = Number(rC9.values[0][0]) || 2;
        let selTrC = Number(rC34.values[0][0]) || 2;
        const selAcq = Number(rC126.values[0][0]) || 5;
        let selAcqC = Number(rC149.values[0][0]) || 4;

        const allComplexZero = isComplex && rPPrices.every((rg) => (Number(rg.values[0][0]) || 0) <= 0);
        const simplePriceVal = isComplex ? (Number(rC4.values[0][0]) || 0) : 0;
        const shouldMigrate = isComplex && allComplexZero && simplePriceVal > 0;

        const cleanMigExpr = (formula, val, modeKind) => {
          if (typeof formula === "string" && formula.startsWith("=")) {
            let out = formula.replace(/\bIn_PriceInc\b/g, "C36");
            out = out.replace(/(?<![A-Za-z0-9_!])(\$?[A-Z]{1,3}\$?)(\d+)(?![A-Za-z0-9_!(])/g, (full, p, rStr) => {
              const r = Number(rStr);
              if (modeKind === "land" && r >= 11 && r <= 15) return `${p}${r + 27}`;
              if (modeKind === "land" && r === 31) return `${p}43`;
              if (r >= 11 && r <= 31) return "__HIDDEN_SIMPLE__";
              if (r >= 128 && r <= 147) return "__HIDDEN_SIMPLE__";
              return full;
            });
            if (!out.includes("__HIDDEN_SIMPLE__")) return out;
          }
          return (val === null || val === undefined || (typeof val === "string" && val.startsWith("#"))) ? "" : val;
        };

        await runWithManualCalc(ctx, async (app, wasManual) => {
          try { wsC.protection.unprotect(); } catch (_) {}
          try { wsR.protection.unprotect(); } catch (_) {}

          if (shouldMigrate) {
            migratedToP1 = true;
            wsC.getRange("D35").values = [[rTreat.values[0][0] || "Taxable Supply (Full GST)"]];
            wsC.getRange("F35").values = [[normGstBasis(rG3.values[0][0] || "Inc GST")]];
            const msF = rMs.formulas[0][0];
            wsC.getRange("H35").formulas = [[typeof msF === "string" && msF.startsWith("=") ? cleanMigExpr(msF, rMs.values[0][0], "land") : (rMs.values[0][0] ?? "")]];
            wsC.getRange("C36").formulas = [[cleanMigExpr(rC4.formulas[0][0], simplePriceVal, "land")]];

            const trCnt = Math.max(1, Math.min(5, selLand));
            selTrC = Math.max(selTrC, trCnt);
            wsC.getRange("C34").values = [[selTrC]];
            for (let t = 0; t < trCnt; t++) {
              const rn = 38 + t;
              const fv = rTrSimple.formulas[t];
              const vv = rTrSimple.values[t];
              wsC.getRange(`${getCostCols().glCol}${rn}`).values = [[vv[0] ?? ""]];
              wsC.getRange(`D${rn}`).values = [[vv[2] ?? ""]];
              const typ = String(vv[3] || "Progress Pmt").trim();
              wsC.getRange(`E${rn}`).values = [[typ === "Settlement" ? "Progress Pmt" : (typ || "Progress Pmt")]];
              wsC.getRange(`F${rn}`).formulas = [[cleanMigExpr(fv[4], vv[4], "land")]];
              wsC.getRange(`G${rn}`).formulas = [[cleanMigExpr(fv[5], vv[5], "land")]];
              wsC.getRange(`H${rn}`).formulas = [[cleanMigExpr(fv[6], vv[6], "land")]];
            }
            wsC.getRange("H43").formulas = [[cleanMigExpr(rBalSimple.formulas[0][0], rBalSimple.values[0][0], "land")]];

            // Transfer duty (row 128 -> 152, manual override row 129 -> 153)
            wsC.getRange("I152").formulas = [[cleanMigExpr(rAcqSimple.formulas[0][7], rAcqSimple.values[0][7], "acq")]];
            const ovrDutyVal = Number(rAcqSimple.values[1][5]) || 0;
            if (ovrDutyVal > 0) {
              wsC.getRange("G153").values = [[ovrDutyVal]];
              wsC.getRange("R153").values = [[rAcqSimple.values[1][16] ?? ""]];
            } else {
              wsC.getRange("G153").values = [[""]];
            }

            // Other acq rows (130..135 -> 154..159)
            const otherCnt = Math.max(0, Math.min(6, selAcq - 2));
            if (otherCnt > 0) {
              selAcqC = Math.max(selAcqC, Math.min(8, 2 + otherCnt));
              wsC.getRange("C149").values = [[selAcqC]];
              for (let k = 0; k < otherCnt; k++) {
                const src = 2 + k;
                const rk = 154 + k;
                const fv = rAcqSimple.formulas[src];
                const vv = rAcqSimple.values[src];
                wsC.getRange(`${getCostCols().glCol}${rk}`).values = [[vv[0] ?? ""]];
                wsC.getRange(`D${rk}`).values = [[vv[2] ?? ""]];
                wsC.getRange(`E${rk}`).values = [[vv[3] ?? ""]];
                wsC.getRange(`F${rk}`).formulas = [[cleanMigExpr(fv[4], vv[4], "acq")]];
                wsC.getRange(`G${rk}`).formulas = [[cleanMigExpr(fv[5], vv[5], "acq")]];
                wsC.getRange(`I${rk}`).formulas = [[cleanMigExpr(fv[7], vv[7], "acq")]];
                wsC.getRange(`J${rk}`).formulas = [[cleanMigExpr(fv[8], vv[8], "acq")]];
                wsC.getRange(`K${rk}`).values = [[vv[9] || "N"]];
                wsC.getRange(`L${rk}`).values = [[vv[10] || "Y"]];
                wsC.getRange(`M${rk}`).values = [[normGstFlag(vv[11], "Y")]];
                wsC.getRange(`R${rk}`).values = [[vv[16] ?? ""]];
              }
            }
          }

          const rl = getRevLayout();
          wsC.getRange("J3").values = [[target]];
          wsR.getRange(`${rl.parcelCol}:${rl.parcelCol}`).columnHidden = !isComplex;
          syncComplexLandRowsV27(wsC, isComplex, nParcels, selLand, selTrC, selAcq, selAcqC);
          try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
          try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
          if (wasManual) app.calculate(Excel.CalculationType.recalculate);
        });
      } else {
        const wsLP = ctx.workbook.worksheets.getItem("Land Parcels");
        const rCnt = wsLP.getRange("C4").load("values");
        await ctx.sync();
        const nParcels = Math.max(1, Math.min(10, Number(rCnt.values[0][0]) || 2));
        await runWithManualCalc(ctx, async () => {
          try { wsC.protection.unprotect(); } catch (_) {}
          try { wsLP.protection.unprotect(); } catch (_) {}
          try { wsR.protection.unprotect(); } catch (_) {}
          wsC.getRange("J3").values = [[target]];
          wsLP.visibility = isComplex ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
          wsR.getRange("U:U").columnHidden = !isComplex;
          hideBlockRange(wsLP, 8, nParcels, 10);
          try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
          try { wsLP.protection.protect(protectOptsFor("Land Parcels")); } catch (_) {}
          try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
        });
      }
    });
    setStatus(
      isComplex
        ? (migratedToP1
            ? `Complex Land Mode active — migrated Simple land data into Parcel 1 in ${((performance.now() - t0) / 1000).toFixed(1)}s`
            : `Complex Land Mode active (multi-parcel Costs & Revenue Parent Parcel shown) in ${((performance.now() - t0) / 1000).toFixed(1)}s`)
        : `Simple Land Mode active in ${((performance.now() - t0) / 1000).toFixed(1)}s`,
      "ok"
    );
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Land mode switch failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function handleSetupStageRename() {
  if (!inExcel || busy) { pendingStageRename = true; return; }
  busy = true;
  pendingStageRename = false;
  try {
    let summaryMsg = "";
    let didRename = false;
    let needLineRebuild = false;
    let nextStagesSnapshot = null;

    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsLi = ctx.workbook.worksheets.getItem("Lists");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");
      const wsA = ctx.workbook.worksheets.getItem("Actuals");
      const wsCF = ctx.workbook.worksheets.getItem("Cashflow");
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");
      const wsLn = ctx.workbook.worksheets.getItem("Loans");
      const wsC = ctx.workbook.worksheets.getItem("Costs");

      const rN = wsSet.getRange("H20").load("values");
      const rHL = wsSet.getRange("H22:L71").load("values");
      const rPrev = wsLi.getRange("AH4:AH53").load("values");
      await ctx.sync();

      const nStg = Math.max(1, Math.min(50, Number(rN.values[0][0]) || currentNStages || 10));
      const newNames50 = Array.from({ length: 50 }, (_, i) => {
        const raw = String((rHL.values[i] && rHL.values[i][0]) ?? "").trim();
        return raw || `Stage ${i + 1}`;
      });
      const prevAny = rPrev.values.some((r) => String(r[0] || "").trim() !== "");
      const oldNames50 = Array.from({ length: 50 }, (_, i) => {
        if (prevAny) {
          const pv = String((rPrev.values[i] && rPrev.values[i][0]) ?? "").trim();
          if (pv) return pv;
        }
        return (cachedStageList[i] && cachedStageList[i].name) ? cachedStageList[i].name : `Stage ${i + 1}`;
      });

      // Duplicate active stage name guard
      const seen = new Set();
      for (let i = 0; i < nStg; i++) {
        const low = newNames50[i].toLowerCase();
        if (seen.has(low)) {
          setStatus(`Duplicate stage name "${newNames50[i]}" — rename cascade aborted to protect lots.`, "err");
          return;
        }
        seen.add(low);
      }

      const renames = [];
      for (let i = 0; i < nStg; i++) {
        if (oldNames50[i].toLowerCase() !== newNames50[i].toLowerCase() || oldNames50[i] !== newNames50[i]) {
          // Ignore transient blank clear when user is mid-edit
          const rawCell = String((rHL.values[i] && rHL.values[i][0]) ?? "").trim();
          if (!rawCell) continue;
          renames.push({ idx: i + 1, oldName: oldNames50[i], newName: newNames50[i] });
        }
      }

      nextStagesSnapshot = Array.from({ length: nStg }, (_, i) => ({
        idx: i + 1,
        name: newNames50[i],
        lots: Number((rHL.values[i] && rHL.values[i][4]) || 0),
      }));

      if (renames.length === 0) return;

      const endR = lotsEndRow();
      const rLotB = wsLo.getRange(`B10:B${endR}`).load(["values", "formulas"]);
      const rLotB8 = wsLo.getRange("B8").load("values");
      const rActE = wsA.getRange("E8:E5007").load(["values", "formulas"]);
      const rActE6 = wsA.getRange("E6").load("values");
      const rCf5 = wsCF.getRange("C5:E5").load("values");
      const rCrD7 = wsCR.getRange("D7").load(["values", "formulas"]);
      const rLnE = wsLn.getRange("E14:E33").load(["values", "formulas"]);
      const cFundEnd = isV45 ? 1769 : isV44 ? 1706 : 1553;
      const rCostsR = wsC.getRange(`R260:R${cFundEnd}`).load(["values", "formulas"]);
      await ctx.sync();

      const renameMap = new Map(renames.map((rn) => [rn.oldName.toLowerCase(), rn]));
      let lotHits = 0, actHits = 0, extraHits = 0;

      const mapCol = (rg, counterFn) => {
        let changed = false;
        const out = rg.values.map((row, idx) => {
          const f = String((rg.formulas[idx] && rg.formulas[idx][0]) || "");
          if (f.startsWith("=")) return [f];
          const v = String(row[0] ?? "").trim();
          const hit = renameMap.get(v.toLowerCase());
          if (hit && v !== hit.newName) {
            changed = true;
            counterFn();
            return [hit.newName];
          }
          return [rg.formulas[idx][0] ?? ""];
        });
        return { changed, out };
      };

      const lotPatch = mapCol(rLotB, () => { lotHits++; });
      const actPatch = mapCol(rActE, () => { actHits++; });
      let costsRHits = 0;
      const costsRPatch = mapCol(rCostsR, () => { costsRHits++; });

      const curLotB8 = String(rLotB8.values[0][0] || "").trim();
      const lotB8Hit = renameMap.get(curLotB8.toLowerCase());
      const curActE6 = String(rActE6.values[0][0] || "").trim();
      const actE6Hit = renameMap.get(curActE6.toLowerCase());
      const curCfC5 = String(rCf5.values[0][0] || "").trim();
      const curCfView = String(rCf5.values[0][2] || "GL").trim();
      const cfHit = renameMap.get(curCfC5.toLowerCase());
      const curCrF = String(rCrD7.formulas[0][0] || "");
      const curCrV = String(rCrD7.values[0][0] || "").trim();
      const crHit = (!curCrF.startsWith("=")) ? renameMap.get(curCrV.toLowerCase()) : null;

      let lnChanged = false;
      const lnOut = rLnE.values.map((row, idx) => {
        const f = String((rLnE.formulas[idx] && rLnE.formulas[idx][0]) || "");
        if (f.startsWith("=")) return [f];
        const v = String(row[0] ?? "").trim();
        const hit = renameMap.get(v.toLowerCase());
        if (hit) {
          lnChanged = true;
          extraHits++;
          return [`=INDEX(StgName,${hit.idx})`];
        }
        return [rLnE.formulas[idx][0] ?? ""];
      });

      const toUnprotect = ["Lists"];
      if (lotPatch.changed || lotB8Hit) toUnprotect.push("Lots");
      if (actPatch.changed || actE6Hit) toUnprotect.push("Actuals");
      if (cfHit) toUnprotect.push("Cashflow");
      if (crHit) toUnprotect.push("Cost Report");
      if (lnChanged) toUnprotect.push("Loans");
      if (costsRPatch.changed) toUnprotect.push("Costs");

      const prot = await unprotectSheets(ctx, toUnprotect);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        if (lotPatch.changed) wsLo.getRange(`B10:B${endR}`).formulas = lotPatch.out;
        if (lotB8Hit) { wsLo.getRange("B8").values = [[lotB8Hit.newName]]; extraHits++; }
        if (actPatch.changed) wsA.getRange("E8:E5007").formulas = actPatch.out;
        if (actE6Hit) { wsA.getRange("E6").values = [[actE6Hit.newName]]; extraHits++; }
        if (cfHit) { wsCF.getRange("C5").values = [[cfHit.newName]]; extraHits++; }
        if (crHit) { wsCR.getRange("D7").values = [[crHit.newName]]; extraHits++; }
        if (lnChanged) wsLn.getRange("E14:E33").formulas = lnOut;
        if (costsRPatch.changed) { wsC.getRange(`R260:R${cFundEnd}`).formulas = costsRPatch.out; extraHits += costsRHits; }
        wsLi.getRange("AH4:AH53").values = newNames50.map((nm) => [nm]);
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);

      didRename = true;
      needLineRebuild = isV35Cashflow && curCfView === "Line";
      const parts = [];
      if (lotHits > 0) parts.push(`${lotHits} lot${lotHits === 1 ? "" : "s"}`);
      if (actHits > 0) parts.push(`${actHits} actual${actHits === 1 ? "" : "s"}`);
      if (cfHit) parts.push("Cashflow filter");
      if (extraHits > (cfHit ? 1 : 0)) parts.push("links");
      const label = renames.length === 1
        ? `Renamed "${renames[0].oldName}" -> "${renames[0].newName}"`
        : `Renamed ${renames.length} stages`;
      summaryMsg = parts.length > 0 ? `${label} (synced ${parts.join(", ")})` : label;
    });

    if (nextStagesSnapshot) {
      currentNStages = nextStagesSnapshot.length;
      cachedStageList = nextStagesSnapshot;
      renderStageManagerUI();
    }
    if (didRename) {
      if (summaryMsg) setStatus(summaryMsg, "ok");
      busy = false;
      await refreshLivePanelStatus();
      if (needLineRebuild) await applyCashflowView("Line");
      refreshKpisOnly();
      return;
    }
  } catch (err) {
    setStatus(`Stage rename sync failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
    if (pendingStageRename) {
      pendingStageRename = false;
      setTimeout(() => handleSetupStageRename(), 200);
    }
  }
}

async function handleCostsParcelRename() {
  if (!inExcel || !isV27InlineLand) return;
  if (busy) { pendingParcelRename = true; return; }
  busy = true;
  pendingParcelRename = false;
  try {
    let updatedCount = 0;
    let lastMsg = "";
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const pCol = getRevLayout().parcelCol;
      const rNames = Array.from({ length: 8 }, (_, i) => wsC.getRange(`C${35 + i * 11}`).load("values"));
      const rStgT = wsR.getRange(`${pCol}7:${pCol}56`).load(["values", "formulas"]);
      const rSupT = wsR.getRange(`${pCol}62:${pCol}111`).load(["values", "formulas"]);
      await ctx.sync();

      const nextNames = rNames.map((rg, i) => String(rg.values[0][0] || `Parcel ${i + 1}`).trim());
      const renames = [];
      for (let i = 0; i < 8; i++) {
        const raw = String(rNames[i].values[0][0] || "").trim();
        if (!raw) continue;
        const oldN = String(cachedParcelNames[i] || `Parcel ${i + 1}`).trim();
        const newN = nextNames[i];
        if (oldN && newN && oldN !== newN) {
          renames.push({ oldN, newN, pIdx: i });
        }
      }
      cachedParcelNames = nextNames;
      if (renames.length === 0) return;

      const patchBlock = (rg) => {
        const out = [];
        let changed = false;
        for (let r = 0; r < rg.values.length; r++) {
          const f = String(rg.formulas[r][0] || "");
          const v = String(rg.values[r][0] || "").trim();
          if (f.startsWith("=")) {
            out.push([f]);
          } else {
            const hit = renames.find((rn) => rn.oldN.toLowerCase() === v.toLowerCase());
            if (hit) {
              out.push([`=Costs!$C$${35 + hit.pIdx * 11}`]);
              changed = true;
              updatedCount++;
            } else {
              out.push([rg.formulas[r][0] ?? ""]);
            }
          }
        }
        return { changed, out };
      };

      const pStg = patchBlock(rStgT);
      const pSup = patchBlock(rSupT);
      if (!pStg.changed && !pSup.changed) return;

      await runWithManualCalc(ctx, async (app, wasManual) => {
        try { wsR.protection.unprotect(); } catch (_) {}
        if (pStg.changed) wsR.getRange(`${pCol}7:${pCol}56`).formulas = pStg.out;
        if (pSup.changed) wsR.getRange(`${pCol}62:${pCol}111`).formulas = pSup.out;
        try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      lastMsg = renames.length === 1
        ? `Linked "${renames[0].oldN}" -> "${renames[0].newN}" on ${updatedCount} Revenue row${updatedCount === 1 ? "" : "s"}`
        : `Updated ${renames.length} parcel names on ${updatedCount} Revenue rows`;
    });
    if (lastMsg) {
      setStatus(lastMsg, "ok");
      refreshKpisOnly();
    }
    pushSettingsSnapshot();
  } catch (err) {
    setStatus(`Parcel rename sync failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
    if (pendingParcelRename) {
      pendingParcelRename = false;
      setTimeout(() => handleCostsParcelRename(), 200);
    }
  }
}

async function relinkOrphanedRevenueParcels() {
  if (!inExcel || !isV27InlineLand || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Checking Revenue Parent Parcels...");
  try {
    let fixed = 0;
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const pCol = getRevLayout().parcelCol;
      const rL3 = wsC.getRange("L3").load("values");
      const rSnap = wsC.getRange("Z35:Z42").load("values");
      const rStgT = wsR.getRange(`${pCol}7:${pCol}56`).load(["values", "formulas"]);
      const rSupT = wsR.getRange(`${pCol}62:${pCol}111`).load(["values", "formulas"]);
      await ctx.sync();

      const nP = Math.max(1, Math.min(8, Number(rL3.values[0][0]) || 2));
      const validSet = new Set(rSnap.values.slice(0, nP).map((row) => String(row[0] || "").trim().toLowerCase()).filter(Boolean));
      const fixArr = (rg) => {
        let ch = false;
        const out = [];
        for (let r = 0; r < rg.values.length; r++) {
          const val = String(rg.values[r][0] || "").trim().toLowerCase();
          if (!val || !validSet.has(val)) {
            out.push(["=Costs!$C$35"]);
            ch = true;
            fixed++;
          } else {
            out.push([rg.formulas[r][0] ?? rg.values[r][0]]);
          }
        }
        return { ch, out };
      };
      const f1 = fixArr(rStgT);
      const f2 = fixArr(rSupT);
      if (f1.ch || f2.ch) {
        await runWithManualCalc(ctx, async (app, wasManual) => {
          try { wsR.protection.unprotect(); } catch (_) {}
          if (f1.ch) wsR.getRange(`${pCol}7:${pCol}56`).formulas = f1.out;
          if (f2.ch) wsR.getRange(`${pCol}62:${pCol}111`).formulas = f2.out;
          try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
          if (wasManual) app.calculate(Excel.CalculationType.recalculate);
        });
      }
    });
    setStatus(
      fixed > 0
        ? `Re-linked ${fixed} Revenue row${fixed === 1 ? "" : "s"} to Parcel 1 (=Costs!$C$35) in ${((performance.now() - t0) / 1000).toFixed(1)}s`
        : "All Revenue Parent Parcels are already linked.",
      "ok"
    );
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Re-link failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyLandParcelsCount(overrideVal = null) {
  if (!inExcel || !isV26MultiLand || busy) return;
  const maxP = isV27InlineLand ? 8 : 10;
  const nextVal = parseInt(overrideVal !== null ? overrideVal : currentNParcels, 10);
  if (!Number.isFinite(nextVal) || nextVal < 1 || nextVal > maxP) {
    setStatus(`Land parcels must be between 1 and ${maxP}.`, "err");
    return;
  }
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting Land Parcels to ${nextVal}...`);
  try {
    await Excel.run(async (ctx) => {
      if (isV27InlineLand) {
        const wsC = ctx.workbook.worksheets.getItem("Costs");
        const rJ3 = wsC.getRange("J3").load("values");
        const rC9 = wsC.getRange("C9").load("values");
        const rC34 = wsC.getRange("C34").load("values");
        const rC126 = wsC.getRange("C126").load("values");
        const rC149 = wsC.getRange("C149").load("values");
        await ctx.sync();
        const isComplex = String(rJ3.values[0][0] || "").trim().toLowerCase() === "complex";
        const selLand = Number(rC9.values[0][0]) || 2;
        const selTrC = Number(rC34.values[0][0]) || 2;
        const selAcq = Number(rC126.values[0][0]) || 5;
        const selAcqC = Number(rC149.values[0][0]) || 4;
        await runWithManualCalc(ctx, async (app, wasManual) => {
          try { wsC.protection.unprotect(); } catch (_) {}
          wsC.getRange("L3").values = [[nextVal]];
          if (isComplex) syncComplexLandRowsV27(wsC, true, nextVal, selLand, selTrC, selAcq, selAcqC);
          try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
          if (wasManual) app.calculate(Excel.CalculationType.recalculate);
        });
      } else {
        const wsLP = ctx.workbook.worksheets.getItem("Land Parcels");
        await runWithManualCalc(ctx, async () => {
          try { wsLP.protection.unprotect(); } catch (_) {}
          wsLP.getRange("C4").values = [[nextVal]];
          hideBlockRange(wsLP, 8, nextVal, 10);
          try { wsLP.protection.protect(protectOptsFor("Land Parcels")); } catch (_) {}
        });
      }
    });
    currentNParcels = nextVal;
    setStatus(`Land Parcels set to ${nextVal} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Land Parcels update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyDutyAgg(yn) {
  const target = String(yn || "N").trim().toUpperCase() === "Y" ? "Y" : "N";
  setDutyAggUI(target);
  if (!inExcel || !isV26MultiLand || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting Transfer Duty to ${target === "Y" ? "Aggregated" : "Per Parcel"}...`);
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsTarget = ctx.workbook.worksheets.getItem(isV27InlineLand ? "Costs" : "Land Parcels");
      const cellAddr = isV27InlineLand ? "J125" : "I4";
      safeSuspend(app);
      try { wsTarget.protection.unprotect(); } catch (_) {}
      wsTarget.getRange(cellAddr).values = [[target]];
      try { wsTarget.protection.protect(protectOptsFor(isV27InlineLand ? "Costs" : "Land Parcels")); } catch (_) {}
      await ctx.sync();
    });
    setStatus(`Transfer Duty set to ${target === "Y" ? "Aggregated" : "Per Parcel"} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Duty mode update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyContingencyMethod(contMeth) {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  const isManual = contMeth === "Manual";
  setStatus(`Setting Contingency to ${contMeth}...`);

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const rCont = wsC.getRange("G64").load(["values", "formulas"]);
      await ctx.sync();

      const curF = String(rCont.formulas[0][0] || "");
      const hasV22Row65 = curF.toUpperCase().includes("G65");
      isV22OverrideCont = hasV22Row65;

      safeSuspend(app);
      try { wsSet.protection.unprotect(); } catch (_) {}
      if (!hasV22Row65) { try { wsC.protection.unprotect(); } catch (_) {} }

      if (isV23ContOnCosts) return;
      wsSet.getRange("C38").values = [[contMeth]];

      if (!hasV22Row65) {
        // Legacy v20/v21 fallback
        const g64 = wsC.getRange("G64");
        if (isManual) {
          if (curF.startsWith("=")) g64.values = [[Number(rCont.values[0][0]) || 0]];
          g64.format.protection.locked = false;
        } else {
          if (!curF.startsWith("=")) g64.formulas = [["=Cont_Auto"]];
          g64.format.protection.locked = true;
        }
        try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      }

      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      await ctx.sync();

      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(
      isManual && isV22OverrideCont
        ? `Manual Contingency active — type $ amount in Costs!G65 (Row 65) (${sec}s)`
        : `Contingency updated (${sec}s)`,
      "ok"
    );
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Contingency update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- TARGET MARGIN, STANDARD FEES LINKER & DUAL SUMMARY LOGOS ----------

function renderRlvIrrBasisUI() {
  // RLV IRR Basis lives in Settings -> Model & Modules.
}

async function applySetupScalar(addr, val, label, onSaved) {
  const num = Number(val);
  if (!inExcel || !isV43 || busy || !Number.isFinite(num)) return;
  busy = true;
  const t0 = performance.now();
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      safeSuspend(ctx.workbook.application);
      try { wsSet.protection.unprotect(); } catch (_) {}
      wsSet.getRange(addr).values = [[num]];
      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      await ctx.sync();
    });
    if (onSaved) onSaved(num);
    setStatus(`${label} set to ${(num * 100).toFixed(1)}% (${((performance.now() - t0) / 1000).toFixed(1)}s)`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`${label} update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyRlvIrrBasis(basis) {
  const target = basis === "Equity IRR" ? "Equity IRR" : "Project IRR";
  currentRlvIrrBasis = target;
  renderRlvIrrBasisUI();
  if (!inExcel || !isV43 || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      safeSuspend(ctx.workbook.application);
      try { wsSet.protection.unprotect(); } catch (_) {}
      wsSet.getRange("C48").values = [[target]];
      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      await ctx.sync();
    });
    setStatus(`RLV IRR basis set to ${target}`, "ok");
  } catch (err) {
    setStatus(`RLV IRR basis update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyV43CostScalar(addr, val, label, onSaved) {
  const num = Number(val);
  if (!inExcel || !isV43 || busy || !Number.isFinite(num)) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      safeSuspend(ctx.workbook.application);
      try { wsC.protection.unprotect(); } catch (_) {}
      wsC.getRange(addr).values = [[num]];
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();
    });
    if (onSaved) onSaved(num);
    setStatus(`${label} set to ${(num * 100).toFixed(1)}%`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`${label} update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyV43ContMethod(meth) {
  if (!inExcel || !isV43 || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      safeSuspend(ctx.workbook.application);
      try { wsC.protection.unprotect(); } catch (_) {}
      wsC.getRange("C251").values = [[String(meth)]];
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();
    });
    currentContMethod = String(meth);
    setStatus(`Contingency basis: ${meth}`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`Contingency basis update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyV43ContCustomCats(cats) {
  if (!inExcel || !isV43 || busy || !cats) return;
  const row = [cats.prof ? "Y" : "N", cats.civ ? "Y" : "N", cats.stat ? "Y" : "N", cats.mkt ? "Y" : "N", cats.hold ? "Y" : "N"];
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      safeSuspend(ctx.workbook.application);
      try { wsC.protection.unprotect(); } catch (_) {}
      wsC.getRange("AA251:AE251").values = [row];
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();
    });
    currentContCustomCats = { ...cats };
    setStatus("Updated custom contingency categories.", "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`Custom contingency update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyV43CommTiming(mode) {
  const m = ["Settlement", "Pre-sale", "Split"].includes(mode) ? mode : "Settlement";
  if (!inExcel || !isV43 || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      safeSuspend(ctx.workbook.application);
      try { wsC.protection.unprotect(); } catch (_) {}
      wsC.getRange("E1180").values = [[m]];
      try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
      await ctx.sync();
    });
    currentResiCommAt = m;
    setStatus(`Resi commission timing: ${m}`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`Commission timing update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyTargetMargin(val) {
  const target = Number(val);
  if (!inExcel || busy || !Number.isFinite(target) || target < 0 || target > 1) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting Target Margin to ${(target * 100).toFixed(1)}%...`);
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      safeSuspend(ctx.workbook.application);
      try { wsSet.protection.unprotect(); } catch (_) {}
      wsSet.getRange("C16").values = [[target]];
      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      await ctx.sync();
    });
    currentTargetMargin = target;
    setStatus(`Target Margin set to ${(target * 100).toFixed(1)}% in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Target Margin update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

const STD_FEES_MAP = {
  prof:  { sfGCell: "F4",   sfGStart: 6,   sfGMax: 50, sfSCell: "F58",  sfSStart: 60,  sfSMax: 150, hasStages: true  },
  civil: { sfGCell: "F213", sfGStart: 215, sfGMax: 50, sfSCell: "F267", sfSStart: 269, sfSMax: 150, hasStages: true  },
  stat:  { sfGCell: "F422", sfGStart: 424, sfGMax: 50, sfSCell: "F476", sfSStart: 478, sfSMax: 100, hasStages: true  },
  mkt:   { sfGCell: "F581", sfGStart: 583, sfGMax: 28, sfSCell: null,   sfSStart: null, sfSMax: 0,  hasStages: false },
  hold:  { sfGCell: "F614", sfGStart: 616, sfGMax: 26, sfSCell: null,   sfSStart: null, sfSMax: 0,  hasStages: false },
  bond:  { sfGCell: "F649", sfGStart: 651, sfGMax: 50, sfSCell: "F703", sfSStart: 705, sfSMax: 100, hasStages: true  },
};

async function linkStandardFeesToCosts({ scope = "both", categories = ["prof", "civil", "stat", "mkt", "hold", "bond"], syncRowCounts = true } = {}) {
  const cats = (categories || []).filter((k) => STD_FEES_MAP[k]);
  if (!inExcel) {
    setStatus(`Preview: would link ${cats.length} Standard Fees categories (${scope}).`);
    return;
  }
  if (busy || cats.length === 0) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Linking Standard Fees -> Costs (${scope})...`);

  try {
    let linkedRows = 0;
    await Excel.run(async (ctx) => {
      const wsSF = ctx.workbook.worksheets.getItem("Standard Fees");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const secs = getCostSections(isV27InlineLand, selectedLandMode);
      const cc = getCostCols();

      const rNStg = wsSet.getRange("H20").load("values");
      const loaded = {};
      for (const k of cats) {
        const sf = STD_FEES_MAP[k];
        const cs = secs[k];
        loaded[k] = {
          sfGCnt: wsSF.getRange(sf.sfGCell).load("values"),
          sfGData: wsSF.getRange(`B${sf.sfGStart}:J${sf.sfGStart + sf.sfGMax - 1}`).load("values"),
          cGCnt: wsC.getRange(cs.gCell).load("values"),
          sfSCnt: sf.hasStages ? wsSF.getRange(sf.sfSCell).load("values") : null,
          sfSData: sf.hasStages ? wsSF.getRange(`B${sf.sfSStart}:J${sf.sfSStart + sf.sfSMax - 1}`).load("values") : null,
          cRCnt: sf.hasStages ? wsC.getRange(cs.rCell).load("values") : null,
        };
      }
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));
      const doGlobal = scope === "global" || scope === "both";
      const doStages = scope === "stages" || scope === "both";

      await runWithManualCalc(ctx, async (app, wasManual) => {
        try { wsC.protection.unprotect(); } catch (_) {}

        for (const k of cats) {
          const sf = STD_FEES_MAP[k];
          const cs = secs[k];
          const ld = loaded[k];

          if (doGlobal) {
            const fixedHdrRows = sf.hasStages ? 0 : cs.minG;
            const sfGCnt = Math.max(0, Math.min(sf.sfGMax, Number(ld.sfGCnt.values[0][0]) || 0));
            const curUserG = Math.max(0, Math.min(sf.sfGMax, (Number(ld.cGCnt.values[0][0]) || 0) - fixedHdrRows));
            const targetUserG = syncRowCounts ? sfGCnt : curUserG;
            const targetTotalG = fixedHdrRows + targetUserG;
            if (syncRowCounts) {
              wsC.getRange(cs.gCell).values = [[targetTotalG]];
              hideBlockRange(wsC, cs.rStart, targetTotalG, sf.hasStages ? 50 : cs.maxRows);
            }
            const r1 = cs.rStart + fixedHdrRows;
            const writeCnt = Math.min(targetUserG, sfGCnt);
            if (writeCnt > 0) {
              const r2 = r1 + writeCnt - 1;
              const colB = [], colD = [], colEG = [], colKL = [], colW = [];
              for (let i = 0; i < writeCnt; i++) {
                const sfRow = sf.sfGStart + i;
                const vals = ld.sfGData.values[i] || [];
                colB.push([vals[7] ?? ""]); // Standard Fees Col I = GL code (text)
                colD.push([vals[0] ?? ""]); // Standard Fees Col B = Description (text)
                colW.push([vals[8] ?? ""]); // Standard Fees Col J = Notes (text)
                colEG.push([
                  `=IF('Standard Fees'!C${sfRow}="","",'Standard Fees'!C${sfRow})`,
                  `=IF('Standard Fees'!D${sfRow}="","",'Standard Fees'!D${sfRow})`,
                  `=IF('Standard Fees'!E${sfRow}="","",'Standard Fees'!E${sfRow})`,
                ]);
                colKL.push([
                  `=IF('Standard Fees'!G${sfRow}="","${(isV31SpreadFreq && k !== "bond") ? "M" : "N"}",'Standard Fees'!G${sfRow})`,
                  `=IF('Standard Fees'!H${sfRow}="","${(isV33EscNSR && k !== "bond") ? "R" : "Y"}",'Standard Fees'!H${sfRow})`,
                ]);
                linkedRows++;
              }
              wsC.getRange(`${cc.glCol}${r1}:${cc.glCol}${r2}`).values = colB;
              wsC.getRange(`D${r1}:D${r2}`).values = colD;
              wsC.getRange(`E${r1}:G${r2}`).formulas = colEG;
              wsC.getRange(`K${r1}:L${r2}`).formulas = colKL;
              wsC.getRange(`${cc.notesCol}${r1}:${cc.notesCol}${r2}`).values = colW;
            }
            const gClearR1 = r1 + targetUserG;
            const gClearR2 = cs.rStart + (sf.hasStages ? 50 : cs.maxRows) - 1;
            if (gClearR1 <= gClearR2) {
              wsC.getRange(`I${gClearR1}:J${gClearR2}`).clear(Excel.ClearApplyTo.contents);
              if (syncRowCounts) {
                wsC.getRange(`${cc.glCol}${gClearR1}:${cc.glCol}${gClearR2}`).clear(Excel.ClearApplyTo.contents);
                wsC.getRange(`D${gClearR1}:G${gClearR2}`).clear(Excel.ClearApplyTo.contents);
                wsC.getRange(`${cc.fundCol}${gClearR1}:${cc.fundCol}${gClearR2}`).clear(Excel.ClearApplyTo.contents);
                wsC.getRange(`${cc.notesCol}${gClearR1}:${cc.notesCol}${gClearR2}`).clear(Excel.ClearApplyTo.contents);
              }
            }
          }

          if (doStages && sf.hasStages) {
            const maxPerStg = Math.floor(250 / nStages);
            const sfSCnt = Math.max(0, Math.min(maxPerStg, Number(ld.sfSCnt.values[0][0]) || 0));
            const targetR = syncRowCounts ? sfSCnt : Math.max(0, Math.min(maxPerStg, Number(ld.cRCnt.values[0][0]) || 0));
            if (syncRowCounts) {
              wsC.getRange(cs.rCell).values = [[targetR]];
              hideBlockRange(wsC, cs.rStart + 50, nStages * targetR, 250);
            }
            const writePerStg = Math.min(targetR, sfSCnt);
            if (writePerStg > 0 && targetR > 0) {
              const totSpan = nStages * targetR;
              const r1 = cs.rStart + 50;
              const r2 = r1 + totSpan - 1;
              const colB = [], colD = [], colEG = [], colKL = [], colW = [];
              for (let s = 0; s < nStages; s++) {
                for (let j = 0; j < targetR; j++) {
                  if (j < writePerStg) {
                    const sfRow = sf.sfSStart + j;
                    const vals = ld.sfSData.values[j] || [];
                    colB.push([vals[7] ?? ""]);
                    colD.push([vals[0] ?? ""]);
                    colW.push([vals[8] ?? ""]);
                    colEG.push([
                      `=IF('Standard Fees'!C${sfRow}="","",'Standard Fees'!C${sfRow})`,
                      `=IF('Standard Fees'!D${sfRow}="","",'Standard Fees'!D${sfRow})`,
                      `=IF('Standard Fees'!E${sfRow}="","",'Standard Fees'!E${sfRow})`,
                    ]);
                    colKL.push([
                      `=IF('Standard Fees'!G${sfRow}="","${(isV31SpreadFreq && k !== "bond") ? "M" : "N"}",'Standard Fees'!G${sfRow})`,
                      `=IF('Standard Fees'!H${sfRow}="","${(isV33EscNSR && k !== "bond") ? "R" : "Y"}",'Standard Fees'!H${sfRow})`,
                    ]);
                    linkedRows++;
                  } else {
                    colB.push([""]); colD.push([""]); colW.push([""]);
                    colEG.push(["", "", ""]); colKL.push([`${(isV31SpreadFreq && k !== "bond") ? "M" : "N"}`, `${(isV33EscNSR && k !== "bond") ? "R" : "Y"}`]);
                  }
                }
              }
              wsC.getRange(`${cc.glCol}${r1}:${cc.glCol}${r2}`).values = colB;
              wsC.getRange(`D${r1}:D${r2}`).values = colD;
              wsC.getRange(`E${r1}:G${r2}`).formulas = colEG;
              wsC.getRange(`K${r1}:L${r2}`).formulas = colKL;
              wsC.getRange(`${cc.notesCol}${r1}:${cc.notesCol}${r2}`).values = colW;
            }
            const sClearR1 = cs.rStart + 50 + nStages * targetR;
            const sClearR2 = cs.rStart + 50 + 250 - 1;
            if (sClearR1 <= sClearR2) {
              wsC.getRange(`I${sClearR1}:J${sClearR2}`).clear(Excel.ClearApplyTo.contents);
              if (syncRowCounts) {
                wsC.getRange(`${cc.glCol}${sClearR1}:${cc.glCol}${sClearR2}`).clear(Excel.ClearApplyTo.contents);
                wsC.getRange(`D${sClearR1}:G${sClearR2}`).clear(Excel.ClearApplyTo.contents);
                wsC.getRange(`${cc.fundCol}${sClearR1}:${cc.fundCol}${sClearR2}`).clear(Excel.ClearApplyTo.contents);
                wsC.getRange(`${cc.notesCol}${sClearR1}:${cc.notesCol}${sClearR2}`).clear(Excel.ClearApplyTo.contents);
              }
            }
          }
        }

        try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
    });

    setStatus(`Linked ${linkedRows} Cost rows from Standard Fees (mint-green) in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Standard Fees link failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- CONTEXT-AWARE COSTS ROW MANAGER ----------

function resolveCostRowContext(rn) {
  if (!isV27InlineLand || !Number.isFinite(rn)) return null;
  const secs = getCostSections(true, "Simple", false);
  const cc = getCostCols();
  if (rn >= 11 && rn <= 30 && selectedLandMode !== "Complex") {
    return { secKey: "land", kind: "land_simple", label: "1. Land Purchase", rStart: 11, rEnd: 30, slotIdx: rn - 11, rn };
  }
  if (rn >= 128 && rn <= 129 && selectedLandMode !== "Complex") {
    return { secKey: "acq", kind: "auto", label: "2. Land Acquisition (Duty)", rn };
  }
  if (rn >= 130 && rn <= 147 && selectedLandMode !== "Complex") {
    return { secKey: "acq", kind: "simple", label: "2. Land Acquisition", gCell: "C126", minG: 2, maxG: 20, offset: 2, rStart: 130, rEnd: 147, slotIdx: rn - 130, rn, hasFund: false, notesCol: cc.acqNotesCol };
  }
  if (rn >= 1180 && rn <= 1181) {
    return { secKey: "mkt", kind: "auto", label: "7. Marketing (Commission)", rn };
  }
  if (rn >= 1182 && rn <= 1209) {
    return { secKey: "mkt", kind: "simple", label: "7. Marketing & Selling", gCell: "C1178", minG: 2, maxG: 30, offset: 2, rStart: 1182, rEnd: 1209, slotIdx: rn - 1182, rn, hasFund: true, notesCol: "W" };
  }
  if (rn >= 1216 && rn <= 1219) {
    return { secKey: "hold", kind: "auto", label: "8. Land Holding (Tax/Rates)", rn };
  }
  if (rn >= 1220 && rn <= 1245) {
    return { secKey: "hold", kind: "simple", label: "8. Land Holding", gCell: "C1214", minG: 4, maxG: 30, offset: 4, rStart: 1220, rEnd: 1245, slotIdx: rn - 1220, rn, hasFund: true, notesCol: "W" };
  }
  for (const k of ["prof", "civil", "stat", "bond"]) {
    const s = secs[k];
    if (rn >= s.rStart && rn < s.rStart + 50) {
      return { secKey: k, kind: "global", label: s.label, gCell: s.gCell, minG: 0, maxG: 50, rStart: s.rStart, rEnd: s.rStart + 49, slotIdx: rn - s.rStart, rn, hasFund: true, notesCol: "W", defaultGst: s.defaultGst };
    }
    if (rn >= s.rStart + 50 && rn < s.rStart + 300) {
      return { secKey: k, kind: "stage", label: s.label, rCell: s.rCell, rStart: s.rStart + 50, rEnd: s.rStart + 299, relIdx: rn - (s.rStart + 50), rn, hasFund: true, notesCol: "W", defaultGst: s.defaultGst };
    }
  }
  if (isV44) {
    const bases = getCustBases(isV45);
    for (let i = 0; i < 3; i++) {
      const b = bases[i];
      const cs = custSections[i];
      const lbl = `${10 + i}. ${cs?.name || `Custom Section ${i + 1}`}`;
      if (isV45) {
        if (rn >= b + 4 && rn <= b + 13) {
          return { secKey: `cust${i + 1}`, kind: "global", label: lbl, gCell: `C${b + 1}`, minG: 0, maxG: 10, rStart: b + 4, rEnd: b + 13, slotIdx: rn - (b + 4), rn, hasFund: true, notesCol: "W", defaultGst: "Y" };
        }
        if (rn >= b + 14 && rn <= b + 63) {
          return { secKey: `cust${i + 1}`, kind: "stage", label: lbl, rCell: `C${b + 2}`, rStart: b + 14, rEnd: b + 63, maxStageRows: 50, relIdx: rn - (b + 14), rn, hasFund: true, notesCol: "W", defaultGst: "Y" };
        }
      } else if (rn >= b + 3 && rn <= b + 42) {
        return { secKey: `cust${i + 1}`, kind: "simple", label: lbl, gCell: `C${b + 1}`, minG: 0, maxG: 40, offset: 0, rStart: b + 3, rEnd: b + 42, slotIdx: rn - (b + 3), rn, hasFund: true, notesCol: "W", defaultGst: "Y" };
      }
    }
  }
  return null;
}

function renderCostRowManagerUI(ctxInfo = selectedCostRow) {
  const lbl = $("cost-row-label");
  const meta = $("cost-row-meta");
  const bUp = $("btn-crow-up");
  const bDn = $("btn-crow-down");
  const bIA = $("btn-crow-ins-above");
  const bIB = $("btn-crow-ins-below");
  const bDl = $("btn-crow-del");
  const disableAll = () => { bUp.disabled = true; bDn.disabled = true; bIA.disabled = true; bIB.disabled = true; bDl.disabled = true; };
  if (!ctxInfo) {
    meta.textContent = "Click any cost row";
    lbl.textContent = "Select a line item on the Costs sheet";
    disableAll();
    return;
  }
  if (ctxInfo.kind === "auto") {
    meta.textContent = `Row ${ctxInfo.rn} · Auto`;
    lbl.textContent = `${ctxInfo.label}${ctxInfo.desc ? " — " + ctxInfo.desc : ""} (auto row)`;
    disableAll();
    return;
  }
  if (ctxInfo.kind === "stage") {
    const pos = ctxInfo.slotInStage + 1;
    const tot = ctxInfo.curCount || 1;
    meta.textContent = `Stage ${ctxInfo.stageIdx + 1} · Row ${pos}/${tot}`;
    lbl.textContent = `${ctxInfo.label}${ctxInfo.desc ? " — " + ctxInfo.desc : ""}`;
    bUp.disabled = ctxInfo.slotInStage <= 0;
    bDn.disabled = ctxInfo.slotInStage >= tot - 1;
    const canIns = ((tot + 1) * currentNStages) <= 250;
    bIA.disabled = !canIns;
    bIB.disabled = !canIns;
    bDl.disabled = tot <= 0;
    return;
  }
  const pos = ctxInfo.slotIdx + 1;
  const tot = ctxInfo.curCount || 1;
  meta.textContent = `Row ${pos}/${tot} (line ${ctxInfo.rn})`;
  lbl.textContent = `${ctxInfo.label}${ctxInfo.desc ? " — " + ctxInfo.desc : ""}`;
  bUp.disabled = ctxInfo.slotIdx <= 0;
  bDn.disabled = ctxInfo.slotIdx >= tot - 1;
  bIA.disabled = tot >= ctxInfo.maxSlots;
  bIB.disabled = tot >= ctxInfo.maxSlots;
  bDl.disabled = tot <= ctxInfo.minSlots;
}

async function updateSelectedCostRowFromSheet(rn) {
  if (!inExcel || busy || !isV27InlineLand) return;
  const base = resolveCostRowContext(rn);
  if (!base) {
    selectedCostRow = null;
    $("crow-del-confirm").classList.add("hidden");
    renderCostRowManagerUI(null);
    return;
  }
  if (base.kind === "auto") {
    selectedCostRow = base;
    $("crow-del-confirm").classList.add("hidden");
    renderCostRowManagerUI(base);
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const rDesc = wsC.getRange(`D${rn}`).load("values");
      const rCtrl = base.kind === "stage"
        ? wsC.getRange(base.rCell).load("values")
        : base.kind === "land_simple"
          ? wsC.getRange("C9").load("values")
          : wsC.getRange(base.gCell).load("values");
      await ctx.sync();

      const desc = String(rDesc.values[0][0] || "").trim();
      const ctrlVal = Number(rCtrl.values[0][0]) || 0;
      if (base.kind === "stage") {
        if (ctrlVal <= 0) { selectedCostRow = null; renderCostRowManagerUI(null); return; }
        const stgIdx = Math.floor(base.relIdx / ctrlVal);
        const slotInStage = base.relIdx % ctrlVal;
        if (stgIdx < 0 || stgIdx >= currentNStages) { selectedCostRow = null; renderCostRowManagerUI(null); return; }
        selectedCostRow = { ...base, desc, curCount: ctrlVal, stageIdx: stgIdx, slotInStage };
      } else if (base.kind === "land_simple") {
        if (base.slotIdx >= ctrlVal) { selectedCostRow = null; renderCostRowManagerUI(null); return; }
        selectedCostRow = { ...base, desc, curCount: ctrlVal, minSlots: 1, maxSlots: 20 };
      } else if (base.kind === "simple") {
        const curSlots = Math.max(0, ctrlVal - base.offset);
        if (base.slotIdx >= curSlots) { selectedCostRow = null; renderCostRowManagerUI(null); return; }
        selectedCostRow = { ...base, desc, curCount: curSlots, minSlots: 0, maxSlots: base.maxG - base.offset };
      } else {
        if (base.slotIdx >= ctrlVal) { selectedCostRow = null; renderCostRowManagerUI(null); return; }
        selectedCostRow = { ...base, desc, curCount: ctrlVal, minSlots: 0, maxSlots: 50 };
      }
      pendingRemoveCostRow = null;
      $("crow-del-confirm").classList.add("hidden");
      renderCostRowManagerUI(selectedCostRow);
    });
  } catch (_) {}
}

async function promptRemoveSelectedCostRow() {
  if (!selectedCostRow || selectedCostRow.kind === "auto") return;
  if (selectedCostRow.kind === "stage") {
    $("crow-del-msg").textContent = `Removing this slot from ${selectedCostRow.label} shrinks Rows/Stage from ${selectedCostRow.curCount} to ${selectedCostRow.curCount - 1} across all ${currentNStages} stages. Any data in the last slot of other stages will be cleared.`;
    pendingRemoveCostRow = selectedCostRow;
    $("crow-del-confirm").classList.remove("hidden");
    return;
  }
  await transformCostRow("remove", true);
}

async function transformCostRow(mode, confirmed = false) {
  if (!inExcel || busy || !selectedCostRow || selectedCostRow.kind === "auto") return;
  const info = { ...selectedCostRow };
  if (mode === "remove" && info.kind === "stage" && !confirmed) {
    await promptRemoveSelectedCostRow();
    return;
  }
  busy = true;
  const t0 = performance.now();
  try {
    let followRn = info.rn;
    let statusMsg = "";
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const cc = getCostCols();
      const prot = await unprotectSheets(ctx, ["Costs"]);

      if (info.kind === "land_simple") {
        const rG = wsC.getRange("C9").load("values");
        const rB = wsC.getRange(`${cc.glCol}11:${cc.glCol}30`).load("formulas");
        const rDH = wsC.getRange("D11:H30").load("formulas");
        await ctx.sync();
        const oldN = Math.max(1, Math.min(20, Number(rG.values[0][0]) || 1));
        const rows = Array.from({ length: oldN }, (_, i) => ({
          b: normRowFormula(rB.formulas[i][0], 11 + i),
          dh: rDH.formulas[i].map((v) => normRowFormula(v, 11 + i)),
        }));
        const blank = { b: "", dh: ["", "", "", "", ""] };
        let newN = oldN, idx = info.slotIdx;
        if (mode === "moveUp" && idx > 0) { [rows[idx - 1], rows[idx]] = [rows[idx], rows[idx - 1]]; followRn = 11 + idx - 1; }
        else if (mode === "moveDown" && idx < oldN - 1) { [rows[idx], rows[idx + 1]] = [rows[idx + 1], rows[idx]]; followRn = 11 + idx + 1; }
        else if (mode === "insertAbove" && oldN < 20) { rows.splice(idx, 0, blank); newN++; followRn = 11 + idx; }
        else if (mode === "insertBelow" && oldN < 20) { rows.splice(idx + 1, 0, blank); newN++; followRn = 11 + idx + 1; }
        else if (mode === "remove" && oldN > 1) { rows.splice(idx, 1); newN--; followRn = 11 + Math.min(idx, newN - 1); }
        else { await reprotectSheets(ctx, prot); return; }

        const outB = Array.from({ length: 20 }, () => [""]);
        const outDH = Array.from({ length: 20 }, () => ["", "", "", "", ""]);
        for (let i = 0; i < newN; i++) {
          const rn = 11 + i;
          outB[i][0] = expandRowFormula(rows[i].b, rn);
          outDH[i] = rows[i].dh.map((v) => expandRowFormula(v, rn));
        }
        await runWithManualCalc(ctx, async (app, wasManual) => {
          wsC.getRange("C9").values = [[newN]];
          wsC.getRange(`${cc.glCol}11:${cc.glCol}30`).formulas = outB;
          wsC.getRange("D11:H30").formulas = outDH;
          hideBlockDelta(wsC, 11, oldN, newN, 20);
          if (wasManual) app.calculate(Excel.CalculationType.recalculate);
        });
        statusMsg = `Land Purchase row updated (${newN}/20)`;
      } else if (info.kind === "global" || info.kind === "simple") {
        const cap = info.rEnd - info.rStart + 1;
        const offset = info.offset || 0;
        const defSpread = (isV31SpreadFreq && info.secKey !== "bond") ? "M" : "N";
        const defGst = info.defaultGst || "Y";
        const ilEndCol = isV24CostGST ? "M" : "L";
        const rG = wsC.getRange(info.gCell).load("values");
        const rB = wsC.getRange(`${cc.glCol}${info.rStart}:${cc.glCol}${info.rEnd}`).load("formulas");
        const rDG = wsC.getRange(`D${info.rStart}:G${info.rEnd}`).load("formulas");
        const rIL = wsC.getRange(`I${info.rStart}:${ilEndCol}${info.rEnd}`).load("formulas");
        const rFund = info.hasFund ? wsC.getRange(`${cc.fundCol}${info.rStart}:${cc.fundCol}${info.rEnd}`).load("formulas") : null;
        const rNotes = wsC.getRange(`${info.notesCol}${info.rStart}:${info.notesCol}${info.rEnd}`).load("formulas");
        await ctx.sync();

        const oldSlots = Math.max(0, Math.min(cap, (Number(rG.values[0][0]) || 0) - offset));
        const rows = Array.from({ length: oldSlots }, (_, i) => ({
          b: normRowFormula(rB.formulas[i][0], info.rStart + i),
          dg: rDG.formulas[i].map((v) => normRowFormula(v, info.rStart + i)),
          il: rIL.formulas[i].map((v) => normRowFormula(v, info.rStart + i)),
          fund: rFund ? normRowFormula(rFund.formulas[i][0], info.rStart + i) : "",
          notes: normRowFormula(rNotes.formulas[i][0], info.rStart + i),
        }));
        const defEscC = (isV33EscNSR && info.secKey !== "bond") ? "R" : "Y";
        const blank = { b: "", dg: ["", "", "", ""], il: isV24CostGST ? ["", "", defSpread, defEscC, defGst] : ["", "", defSpread, defEscC], fund: "", notes: "" };
        let newSlots = oldSlots, idx = info.slotIdx;
        if (mode === "moveUp" && idx > 0) { [rows[idx - 1], rows[idx]] = [rows[idx], rows[idx - 1]]; followRn = info.rStart + idx - 1; }
        else if (mode === "moveDown" && idx < oldSlots - 1) { [rows[idx], rows[idx + 1]] = [rows[idx + 1], rows[idx]]; followRn = info.rStart + idx + 1; }
        else if (mode === "insertAbove" && oldSlots < cap) { rows.splice(idx, 0, blank); newSlots++; followRn = info.rStart + idx; }
        else if (mode === "insertBelow" && oldSlots < cap) { rows.splice(idx + 1, 0, blank); newSlots++; followRn = info.rStart + idx + 1; }
        else if (mode === "remove" && oldSlots > 0) { rows.splice(idx, 1); newSlots--; followRn = info.rStart + Math.max(0, Math.min(idx, newSlots - 1)); }
        else { await reprotectSheets(ctx, prot); return; }

        const touch = Math.max(oldSlots, newSlots);
        const outB = Array.from({ length: touch }, () => [""]);
        const outDG = Array.from({ length: touch }, () => ["", "", "", ""]);
        const outIL = Array.from({ length: touch }, () => (isV24CostGST ? ["", "", defSpread, defEscC, defGst] : ["", "", defSpread, defEscC]));
        const outFund = Array.from({ length: touch }, () => [""]);
        const outNotes = Array.from({ length: touch }, () => [""]);
        for (let i = 0; i < newSlots; i++) {
          const rn = info.rStart + i;
          outB[i][0] = expandRowFormula(rows[i].b, rn);
          outDG[i] = rows[i].dg.map((v) => expandRowFormula(v, rn));
          outIL[i] = rows[i].il.map((v) => expandRowFormula(v, rn));
          outFund[i][0] = expandRowFormula(rows[i].fund, rn);
          outNotes[i][0] = expandRowFormula(rows[i].notes, rn);
        }
        const wR2 = info.rStart + touch - 1;
        await runWithManualCalc(ctx, async (app, wasManual) => {
          wsC.getRange(info.gCell).values = [[newSlots + offset]];
          if (touch > 0) {
            wsC.getRange(`${cc.glCol}${info.rStart}:${cc.glCol}${wR2}`).formulas = outB;
            wsC.getRange(`D${info.rStart}:G${wR2}`).formulas = outDG;
            wsC.getRange(`I${info.rStart}:${ilEndCol}${wR2}`).formulas = outIL;
            if (rFund) wsC.getRange(`${cc.fundCol}${info.rStart}:${cc.fundCol}${wR2}`).formulas = outFund;
            wsC.getRange(`${info.notesCol}${info.rStart}:${info.notesCol}${wR2}`).formulas = outNotes;
          }
          hideBlockDelta(wsC, info.rStart, oldSlots, newSlots, cap);
          if (wasManual) app.calculate(Excel.CalculationType.recalculate);
        });
        statusMsg = `${info.label} row updated (${newSlots + offset}/${cap + offset})`;
      } else if (info.kind === "stage") {
        const defSpread = (isV31SpreadFreq && info.secKey !== "bond") ? "M" : "N";
        const defGst = info.defaultGst || "Y";
        const ilEndCol = isV24CostGST ? "M" : "L";
        const rR = wsC.getRange(info.rCell).load("values");
        await ctx.sync();
        const oldR = Math.max(0, Number(rR.values[0][0]) || 0);
        const nStg = currentNStages;
        if (oldR <= 0) { await reprotectSheets(ctx, prot); return; }

        if (mode === "moveUp" || mode === "moveDown") {
          const targetSlot = mode === "moveUp" ? info.slotInStage - 1 : info.slotInStage + 1;
          if (targetSlot < 0 || targetSlot >= oldR) { await reprotectSheets(ctx, prot); return; }
          const rA = info.rStart + info.stageIdx * oldR + info.slotInStage;
          const rB = info.rStart + info.stageIdx * oldR + targetSlot;
          const lo = Math.min(rA, rB), hi = Math.max(rA, rB);
          const rgB = wsC.getRange(`${cc.glCol}${lo}:${cc.glCol}${hi}`).load("formulas");
          const rgDG = wsC.getRange(`D${lo}:G${hi}`).load("formulas");
          const rgIL = wsC.getRange(`I${lo}:${ilEndCol}${hi}`).load("formulas");
          const rgFund = wsC.getRange(`${cc.fundCol}${lo}:${cc.fundCol}${hi}`).load("formulas");
          const rgNotes = wsC.getRange(`${info.notesCol}${lo}:${info.notesCol}${hi}`).load("formulas");
          await ctx.sync();
          const swap = (mat) => [mat[1].map((v) => expandRowFormula(normRowFormula(v, hi), lo)), mat[0].map((v) => expandRowFormula(normRowFormula(v, lo), hi))];
          await runWithManualCalc(ctx, async (app, wasManual) => {
            wsC.getRange(`${cc.glCol}${lo}:${cc.glCol}${hi}`).formulas = swap(rgB.formulas);
            wsC.getRange(`D${lo}:G${hi}`).formulas = swap(rgDG.formulas);
            wsC.getRange(`I${lo}:${ilEndCol}${hi}`).formulas = swap(rgIL.formulas);
            wsC.getRange(`${cc.fundCol}${lo}:${cc.fundCol}${hi}`).formulas = swap(rgFund.formulas);
            wsC.getRange(`${info.notesCol}${lo}:${info.notesCol}${hi}`).formulas = swap(rgNotes.formulas);
            if (wasManual) app.calculate(Excel.CalculationType.recalculate);
          });
          followRn = rB;
          statusMsg = `${info.label} Stage ${info.stageIdx + 1} row moved`;
        } else {
          let newR = oldR;
          if (mode === "insertAbove" || mode === "insertBelow") {
            const capS = info.maxStageRows || 250;
            if ((oldR + 1) * nStg > capS) { await reprotectSheets(ctx, prot); setStatus(`Max ${capS} per-stage rows reached (${nStg} stages x ${oldR + 1} > ${capS}).`, "err"); return; }
            newR = oldR + 1;
          } else if (mode === "remove") {
            newR = oldR - 1;
          } else { await reprotectSheets(ctx, prot); return; }

          const touch = Math.min(info.maxStageRows || 250, Math.max(oldR, newR) * nStg);
          const wR2 = info.rStart + touch - 1;
          const rgB = wsC.getRange(`${cc.glCol}${info.rStart}:${cc.glCol}${wR2}`).load("formulas");
          const rgDG = wsC.getRange(`D${info.rStart}:G${wR2}`).load("formulas");
          const rgIL = wsC.getRange(`I${info.rStart}:${ilEndCol}${wR2}`).load("formulas");
          const rgFund = wsC.getRange(`${cc.fundCol}${info.rStart}:${cc.fundCol}${wR2}`).load("formulas");
          const rgNotes = wsC.getRange(`${info.notesCol}${info.rStart}:${info.notesCol}${wR2}`).load("formulas");
          await ctx.sync();

          const defEscC = (isV33EscNSR && info.secKey !== "bond") ? "R" : "Y";
        const blank = { b: "", dg: ["", "", "", ""], il: isV24CostGST ? ["", "", defSpread, defEscC, defGst] : ["", "", defSpread, defEscC], fund: "", notes: "" };
          const slices = [];
          for (let s = 0; s < nStg; s++) {
            const sl = [];
            for (let k = 0; k < oldR; k++) {
              const i0 = s * oldR + k;
              const rn = info.rStart + i0;
              sl.push({
                b: normRowFormula(rgB.formulas[i0][0], rn),
                dg: rgDG.formulas[i0].map((v) => normRowFormula(v, rn)),
                il: rgIL.formulas[i0].map((v) => normRowFormula(v, rn)),
                fund: normRowFormula(rgFund.formulas[i0][0], rn),
                notes: normRowFormula(rgNotes.formulas[i0][0], rn),
              });
            }
            if (mode === "insertAbove") {
              sl.splice(s === info.stageIdx ? info.slotInStage : oldR, 0, blank);
            } else if (mode === "insertBelow") {
              sl.splice(s === info.stageIdx ? info.slotInStage + 1 : oldR, 0, blank);
            } else if (mode === "remove") {
              sl.splice(s === info.stageIdx ? info.slotInStage : oldR - 1, 1);
            }
            slices.push(sl);
          }

          const outB = Array.from({ length: touch }, () => [""]);
          const outDG = Array.from({ length: touch }, () => ["", "", "", ""]);
          const outIL = Array.from({ length: touch }, () => (isV24CostGST ? ["", "", defSpread, defEscC, defGst] : ["", "", defSpread, defEscC]));
          const outFund = Array.from({ length: touch }, () => [""]);
          const outNotes = Array.from({ length: touch }, () => [""]);
          for (let s = 0; s < nStg; s++) {
            for (let k = 0; k < newR; k++) {
              const i0 = s * newR + k;
              if (i0 >= touch) break;
              const rn = info.rStart + i0;
              outB[i0][0] = expandRowFormula(slices[s][k].b, rn);
              outDG[i0] = slices[s][k].dg.map((v) => expandRowFormula(v, rn));
              outIL[i0] = slices[s][k].il.map((v) => expandRowFormula(v, rn));
              outFund[i0][0] = expandRowFormula(slices[s][k].fund, rn);
              outNotes[i0][0] = expandRowFormula(slices[s][k].notes, rn);
            }
          }
          await runWithManualCalc(ctx, async (app, wasManual) => {
            wsC.getRange(info.rCell).values = [[newR]];
            wsC.getRange(`${cc.glCol}${info.rStart}:${cc.glCol}${wR2}`).formulas = outB;
            wsC.getRange(`D${info.rStart}:G${wR2}`).formulas = outDG;
            wsC.getRange(`I${info.rStart}:${ilEndCol}${wR2}`).formulas = outIL;
            wsC.getRange(`${cc.fundCol}${info.rStart}:${cc.fundCol}${wR2}`).formulas = outFund;
            wsC.getRange(`${info.notesCol}${info.rStart}:${info.notesCol}${wR2}`).formulas = outNotes;
            hideBlockDelta(wsC, info.rStart, nStg * oldR, nStg * newR, 250);
            if (wasManual) app.calculate(Excel.CalculationType.recalculate);
          });
          const fSlot = mode === "insertAbove" ? info.slotInStage : mode === "insertBelow" ? info.slotInStage + 1 : Math.max(0, Math.min(info.slotInStage, newR - 1));
          followRn = info.rStart + info.stageIdx * newR + fSlot;
          statusMsg = `${info.label}: ${newR} rows/stage (${nStg} stages)`;
        }
      }

      await reprotectSheets(ctx, prot);
      try { wsC.getRange(`D${followRn}`).select(); } catch (_) {}
    });

    if (statusMsg) setStatus(`${statusMsg} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    await refreshDashboard(true);
    await updateSelectedCostRowFromSheet(followRn);
  } catch (err) {
    setStatus(`Row update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- PERMANENT "TIE REVENUE TO LOT TABLE" TOGGLE ----------

async function setTieRevenueToLots(turnOn) {
  if (!inExcel) {
    setTieToggleUI(turnOn);
    setStatus(`Preview: Tie Revenue to Lot Table ${turnOn ? "ON" : "OFF"}.`);
    return;
  }
  if (busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(turnOn ? "Linking Revenue & Setup live to Lots schedule..." : "Switching Revenue & Setup to manual inputs...");

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const rNStg = wsSet.getRange("H20").load("values");
      const rSetupL = wsSet.getRange("L22:L71").load("values");
      const rRevFG = wsR.getRange("F7:G56").load("values");
      const rLotStage = turnOn ? wsLo.getRange(`B10:B${lotsEndRow()}`).load("values") : null;
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));

      if (turnOn) {
        const anyLots = rLotStage.values.some((r) => !isBlank(r[0]));
        if (!anyLots) {
          throw new Error("Lots tab is empty. Populate Lots first before turning on Live Sync.");
        }
      }

      safeSuspend(app);
      try { wsSet.protection.unprotect(); } catch (_) {}
      try { wsR.protection.unprotect(); } catch (_) {}

      const rgSetL = wsSet.getRange("L22:L71");
      const rgRevE = wsR.getRange("E7:E56");
      const rgRevFG = wsR.getRange("F7:G56");

      if (turnOn) {
        const setLFormulas = Array.from({ length: 50 }, (_, i) => [
          `=IF(ROW()-21<=In_NStages,COUNTIF(Lot_Stage,H${22 + i}),"")`
        ]);
        const revEFormulas = Array.from({ length: 50 }, (_, i) => [
          `=IF(Setup!L${22 + i}="","",Setup!L${22 + i})`
        ]);
        const revFGFormulas = Array.from({ length: 50 }, (_, i) => {
          const rn = 7 + i;
          return [
            `=IF(D${rn}="Y",IFERROR(ROUND(AVERAGEIFS(Lot_Area,Lot_Stage,C${rn},Lot_Area,">0"),0),0),"")`,
            `=IF(D${rn}="Y",IFERROR(ROUND(AVERAGEIFS(Lot_Net,Lot_Stage,C${rn},Lot_Net,">0"),0),0),"")`,
          ];
        });
        rgSetL.formulas = setLFormulas;
        rgRevE.formulas = revEFormulas;
        rgRevFG.formulas = revFGFormulas;
        rgSetL.format.protection.locked = true;
        rgRevFG.format.protection.locked = true;
        wsR.getRange(isV23ContOnCosts ? "C4" : "D4").values = [["TIED TO LOTS"]];
      } else {
        // Freeze evaluated numbers back as editable manual inputs
        const setLVals = Array.from({ length: 50 }, (_, i) => [
          i < nStages && !isBlank(rSetupL.values[i][0]) ? rSetupL.values[i][0] : ""
        ]);
        const revFGVals = Array.from({ length: 50 }, (_, i) => [
          i < nStages && !isBlank(rRevFG.values[i][0]) ? rRevFG.values[i][0] : "",
          i < nStages && !isBlank(rRevFG.values[i][1]) ? rRevFG.values[i][1] : "",
        ]);
        rgSetL.values = setLVals;
        rgRevFG.values = revFGVals;
        rgSetL.format.protection.locked = false;
        rgRevFG.format.protection.locked = false;
        wsR.getRange(isV23ContOnCosts ? "C4" : "D4").values = [["MANUAL"]];
      }

      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
      await ctx.sync();

      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    setTieToggleUI(turnOn);
    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(
      turnOn
        ? `Revenue & Setup are now live-tied to Lots (${sec}s)`
        : `Revenue & Setup switched back to manual inputs (${sec}s)`,
      "ok"
    );
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Lot link toggle failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyStagesCount() {
  if (!inExcel || busy) return;
  const nStages = parseInt($("in-stages").value, 10);
  if (!Number.isFinite(nStages) || nStages < 1 || nStages > 50) {
    setStatus("No. of stages must be between 1 and 50.", "err");
    return;
  }

  busy = true;
  const t0 = performance.now();
  setStatus(`Setting active stages to ${nStages}...`);

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      app.load("calculationMode");
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const wsSS = ctx.workbook.worksheets.getItem("Stage Summary");

      const secs = getCostSections(isV27InlineLand, selectedLandMode);
      const rOldStg = wsSet.getRange("H20").load("values");
      const rSel = [
        wsC.getRange(secs.prof.rCell).load("values"),
        wsC.getRange(secs.civil.rCell).load("values"),
        wsC.getRange(secs.stat.rCell).load("values"),
        wsC.getRange(secs.bond.rCell).load("values"),
      ];
      await ctx.sync();

      const oldStages = Number(rOldStg.values[0][0]) || currentNStages;
      const pr = Number(rSel[0].values[0][0]) || 0;
      const cr = Number(rSel[1].values[0][0]) || 0;
      const sr = Number(rSel[2].values[0][0]) || 0;
      const br = Number(rSel[3].values[0][0]) || 0;
      for (const [nm, rVal] of [["Professional", pr], ["Civil", cr], ["Statutory", sr], ["Bonds", br]]) {
        if (nStages * rVal > 250) {
          throw new Error(`${nm} rows/stage (${rVal}) × ${nStages} stages exceeds 250 capacity. Reduce ${nm} per-stage rows on Costs first.`);
        }
      }

      await runWithManualCalc(ctx, async (_app, wasManual) => {
        for (const s of [wsSet, wsC, wsR, wsCP, wsSS]) { try { s.protection.unprotect(); } catch (_) {} }

        wsSet.getRange("H20").values = [[nStages]];
        syncSetupStageRows(wsSet, nStages);
        if (isV19Decoupled) {
          hideBlockDelta(wsC, secs.prof.rStart + 50, oldStages * pr, nStages * pr, 250);
          hideBlockDelta(wsC, secs.civil.rStart + 50, oldStages * cr, nStages * cr, 250);
          hideBlockDelta(wsC, secs.stat.rStart + 50, oldStages * sr, nStages * sr, 250);
          hideBlockDelta(wsC, secs.bond.rStart + 50, oldStages * br, nStages * br, 250);
          if (nStages < oldStages) {
            for (const [sec, rVal] of [[secs.prof, pr], [secs.civil, cr], [secs.stat, sr], [secs.bond, br]]) {
              const newSpan = nStages * rVal;
              const oldSpan = Math.min(250, oldStages * rVal);
              if (newSpan < oldSpan) {
                const c1 = sec.rStart + 50 + newSpan;
                const c2 = sec.rStart + 50 + oldSpan - 1;
                wsC.getRange(`I${c1}:J${c2}`).clear(Excel.ClearApplyTo.contents);
              }
            }
          }
        }
        hideBlockDelta(wsR, 7, oldStages, nStages, 50);
        hideBlockDelta(wsCP, isV34CritPath ? 40 : 19, oldStages, nStages, 50);
        hideBlockDelta(wsSS, 6, Math.min(12, oldStages), Math.min(12, nStages), 12);

        for (const [s, nm] of [[wsSet, "Setup"], [wsC, "Costs"], [wsR, "Revenue"], [wsCP, "Critical Path"], [wsSS, "Stage Summary"]]) {
          try { s.protection.protect(protectOptsFor(nm)); } catch (_) {}
        }
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
    });

    currentNStages = nStages;
    setStatus(`Active stages set to ${nStages} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    busy = false;
    await refreshDashboard(true);
    return;
  } catch (err) {
    setStatus(`Stage update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 2B. CONTEXT-AWARE STAGE MANAGER (MOVE UP/DOWN, INSERT, REMOVE) ----------

function parseFirstRowFromAddress(addr) {
  if (!addr) return null;
  const clean = String(addr).replace(/\$/g, "").split("!").pop().split(",")[0].split(":")[0].trim();
  const m = /^[A-Z]+(\d+)$/i.exec(clean);
  return m ? parseInt(m[1], 10) : null;
}

function renderStageManagerUI() {
  const selEl = $("sel-active-stg");
  const n = Math.max(1, Math.min(50, Number(currentNStages) || 1));
  if (selectedStageIdx < 1 || selectedStageIdx > n) selectedStageIdx = Math.max(1, Math.min(n, selectedStageIdx || 1));

  const list = cachedStageList.length >= n
    ? cachedStageList.slice(0, n)
    : Array.from({ length: n }, (_, i) => cachedStageList[i] || { idx: i + 1, name: `Stage ${i + 1}`, lots: 0 });

  selEl.innerHTML = "";
  for (const s of list) {
    const opt = document.createElement("option");
    opt.value = String(s.idx);
    const isGeneric = s.name.toLowerCase() === `stage ${s.idx}`;
    const lotSuffix = s.lots > 0 ? ` (${Math.round(s.lots)} lots)` : "";
    opt.textContent = isGeneric ? `${s.name}${lotSuffix}` : `#${s.idx} · ${s.name}${lotSuffix}`;
    selEl.appendChild(opt);
  }
  selEl.value = String(selectedStageIdx);
  $("stg-sel-meta").textContent = `Stage ${selectedStageIdx} of ${n}`;
  $("btn-stg-up").disabled = selectedStageIdx <= 1;
  $("btn-stg-down").disabled = selectedStageIdx >= n;
  $("btn-stg-ins").disabled = n >= 50;
  $("btn-stg-del").disabled = n <= 1;
}

async function selectSetupStageRow(idx) {
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      wsSet.getRange(`H${21 + idx}`).select();
      await ctx.sync();
    });
  } catch (_) {}
}

function moveSelectedStage(delta) {
  if (!inExcel) { setStatus("Open inside Excel to reorder stages.", "err"); return; }
  const mode = delta < 0 ? "moveUp" : "moveDown";
  transformStages({ mode, stageIdx: selectedStageIdx });
}

function insertStageBelowSelected() {
  if (!inExcel) { setStatus("Open inside Excel to insert stages.", "err"); return; }
  transformStages({ mode: "insertBelow", stageIdx: selectedStageIdx });
}

async function promptRemoveSelectedStage() {
  if (!inExcel) { setStatus("Open inside Excel to remove stages.", "err"); return; }
  if (busy) return;
  if (currentNStages <= 1) {
    setStatus("Cannot remove the last remaining stage.", "err");
    return;
  }
  const idx = Math.max(1, Math.min(currentNStages, selectedStageIdx));
  busy = true;
  try {
    let stgName = `Stage ${idx}`;
    let setupLots = 0;
    let lotRowsCnt = 0;
    let costRowsCnt = 0;

    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");
      const secs = getCostSections(isV27InlineLand, selectedLandMode);

      const rName = wsSet.getRange(`H${21 + idx}`).load("values");
      const rLotsCnt = wsSet.getRange(`L${21 + idx}`).load("values");
      const rLoB = wsLo.getRange(`B10:B${lotsEndRow()}`).load("values");
      const costProbes = ["prof", "civil", "stat", "bond"].map((k) => ({
        k,
        sec: secs[k],
        rgG: wsC.getRange(secs[k].gCell).load("values"),
        rgR: wsC.getRange(secs[k].rCell).load("values"),
      }));
      await ctx.sync();

      stgName = String(rName.values[0][0] || `Stage ${idx}`).trim();
      setupLots = Number(rLotsCnt.values[0][0]) || 0;
      const nmLow = stgName.toLowerCase();
      for (const r of rLoB.values) {
        if (String(r[0] || "").trim().toLowerCase() === nmLow) lotRowsCnt++;
      }

      const dataLoads = [];
      for (const cp of costProbes) {
        const rVal = Number(cp.rgR.values[0][0]) || 0;
        const gVal = Number(cp.rgG.values[0][0]) || 0;
        if (rVal <= 0) continue;
        const base = cp.sec.rStart + (isV19Decoupled ? 50 : gVal) + (idx - 1) * rVal;
        dataLoads.push(wsC.getRange(`D${base}:G${base + rVal - 1}`).load("values"));
      }
      if (dataLoads.length > 0) {
        await ctx.sync();
        for (const rg of dataLoads) {
          for (const row of rg.values) {
            if (!isBlank(row[0]) || !isBlank(row[3])) costRowsCnt++;
          }
        }
      }
    });

    pendingRemoveStageIdx = idx;
    const lotCountToShow = lotRowsCnt > 0 ? lotRowsCnt : setupLots;
    const details = [];
    if (lotCountToShow > 0) details.push(`${lotCountToShow.toLocaleString("en-AU")} lot row${lotCountToShow === 1 ? "" : "s"}`);
    if (costRowsCnt > 0) details.push(`${costRowsCnt} stage cost entr${costRowsCnt === 1 ? "y" : "ies"}`);
    $("stg-del-msg").innerHTML =
      `Removing <strong>Stage ${idx} (&ldquo;${escapeHtml(stgName)}&rdquo;)</strong>` +
      (details.length > 0 ? ` will permanently remove <strong>${details.join(" and ")}</strong>.` : ` will shift all following stages up by one position.`);
    $("stg-del-confirm").classList.remove("hidden");
  } catch (err) {
    setStatus(`Could not inspect stage: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function transformStages({ mode, stageIdx }) {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  const modeLabel = mode === "moveUp" ? "Moving stage up" : mode === "moveDown" ? "Moving stage down" : mode === "insertBelow" ? "Inserting stage" : "Removing stage";
  setStatus(`${modeLabel}...`);

  try {
    let statusMsg = "";
    let nextSelected = stageIdx;
    let finalN = currentNStages;

    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const wsSS = ctx.workbook.worksheets.getItem("Stage Summary");
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const secs = getCostSections(isV27InlineLand, selectedLandMode);
      const cc = getCostCols();
      const ilEndCol = isV24CostGST ? "M" : "L";

      const rlMove = getRevLayout(isV31SpreadFreq, isV27InlineLand, isV39);
      const rOldN = wsSet.getRange("H20").load("values");
      const rSetHM = wsSet.getRange("H22:M71").load(["formulas", "values"]);
      const rRevFU = wsR.getRange(rlMove.stgMoveRange).load("formulas");
      const rCPFG = wsCP.getRange(isV40 ? "F27:BC36" : (isV34CritPath ? "F27:BC35" : "F19:G68")).load("formulas");
      const rCPAlign = isV34CritPath ? wsCP.getRange("M105:M154").load("values") : null;
      const rLnCE = wsL.getRange("C14:E33").load("formulas");
      const rLotsBK = wsLo.getRange(`B10:K${lotsEndRow()}`).load("values");
      const costMeta = ["prof", "civil", "stat", "bond"].map((k) => ({
        k,
        sec: secs[k],
        rgG: wsC.getRange(secs[k].gCell).load("values"),
        rgR: wsC.getRange(secs[k].rCell).load("values"),
      }));
      await ctx.sync();

      const oldN = Math.max(1, Math.min(50, Number(rOldN.values[0][0]) || currentNStages));
      let newN = oldN;
      let newSlots = []; // length newN, values are 1-based old stage index or null (inserted)
      let followStage = stageIdx;

      if (mode === "moveUp") {
        if (stageIdx < 2 || stageIdx > oldN) return;
        newSlots = Array.from({ length: oldN }, (_, i) => i + 1);
        const tmp = newSlots[stageIdx - 2];
        newSlots[stageIdx - 2] = newSlots[stageIdx - 1];
        newSlots[stageIdx - 1] = tmp;
        followStage = stageIdx - 1;
      } else if (mode === "moveDown") {
        if (stageIdx < 1 || stageIdx >= oldN) return;
        newSlots = Array.from({ length: oldN }, (_, i) => i + 1);
        const tmp = newSlots[stageIdx - 1];
        newSlots[stageIdx - 1] = newSlots[stageIdx];
        newSlots[stageIdx] = tmp;
        followStage = stageIdx + 1;
      } else if (mode === "insertBelow") {
        if (oldN >= 50) throw new Error("Maximum 50 stages reached.");
        for (const cm of costMeta) {
          const rVal = Number(cm.rgR.values[0][0]) || 0;
          if ((oldN + 1) * rVal > 250) {
            throw new Error(`${cm.sec.label} rows/stage (${rVal}) x ${oldN + 1} stages exceeds 250 capacity. Reduce per-stage rows on Costs first.`);
          }
        }
        newN = oldN + 1;
        for (let s = 1; s <= oldN; s++) {
          newSlots.push(s);
          if (s === stageIdx) newSlots.push(null);
        }
        followStage = stageIdx + 1;
      } else if (mode === "remove") {
        if (oldN <= 1) throw new Error("Cannot remove the last remaining stage.");
        if (stageIdx < 1 || stageIdx > oldN) return;
        newN = oldN - 1;
        for (let s = 1; s <= oldN; s++) {
          if (s !== stageIdx) newSlots.push(s);
        }
        followStage = Math.min(stageIdx, newN);
      } else {
        return;
      }

      const oldToNew = new Map();
      for (let j = 0; j < newSlots.length; j++) {
        if (newSlots[j] !== null) oldToNew.set(newSlots[j], j + 1);
      }

      // Load active stage slices from Costs for any category with rVal > 0
      const costBlocks = [];
      for (const cm of costMeta) {
        const curG = Number(cm.rgG.values[0][0]) || 0;
        const rVal = Number(cm.rgR.values[0][0]) || 0;
        if (rVal <= 0) continue;
        const stageBase = cm.sec.rStart + (isV19Decoupled ? 50 : curG);
        const touchCount = Math.min(250, Math.max(oldN, newN) * rVal);
        const wR1 = stageBase;
        const wR2 = stageBase + touchCount - 1;
        costBlocks.push({
          ...cm,
          rVal,
          stageBase,
          touchCount,
          wR1,
          wR2,
          rgB: wsC.getRange(`${cc.glCol}${wR1}:${cc.glCol}${wR2}`).load("formulas"),
          rgDG: wsC.getRange(`D${wR1}:G${wR2}`).load("formulas"),
          rgIL: wsC.getRange(`I${wR1}:${ilEndCol}${wR2}`).load("formulas"),
          rgFund: wsC.getRange(`${cc.fundCol}${wR1}:${cc.fundCol}${wR2}`).load("formulas"),
          rgNotes: wsC.getRange(`${cc.notesCol}${wR1}:${cc.notesCol}${wR2}`).load("formulas"),
        });
      }
      if (costBlocks.length > 0) await ctx.sync();

      // Build Setup arrays
      const oldSetF = rSetHM.formulas;
      const oldSetV = rSetHM.values;
      const usedNamesLow = new Set();
      for (let i = 0; i < oldN; i++) {
        usedNamesLow.add(String(oldSetV[i][0] || `Stage ${i + 1}`).trim().toLowerCase());
      }
      const nextGenericName = () => {
        for (let m = 1; m <= 99; m++) {
          const cand = `Stage ${m}`;
          if (!usedNamesLow.has(cand.toLowerCase())) {
            usedNamesLow.add(cand.toLowerCase());
            return cand;
          }
        }
        return `Stage ${newN}`;
      };

      const newSetH = Array.from({ length: 50 }, (_, i) => [`Stage ${i + 1}`]);
      const newSetL = Array.from({ length: 50 }, () => [""]);
      const newSetM = Array.from({ length: 50 }, (_, i) => {
        const rn = 22 + i;
        return [`=IF(OR(ROW()-21>In_NStages,SUM($L$22:$L$71)=0),0,(N(L${rn})/SUM($L$22:$L$71))*In_NDA)`];
      });
      const oldStageNames = Array.from({ length: oldN }, (_, i) => String(oldSetV[i][0] || `Stage ${i + 1}`).trim());
      const removedStageName = mode === "remove" ? oldStageNames[stageIdx - 1] : "";
      const movedStageName = (mode === "moveUp" || mode === "moveDown") ? oldStageNames[stageIdx - 1] : "";

      for (let j = 0; j < newN; j++) {
        const oldS = newSlots[j];
        const rn = 22 + j;
        if (oldS === null) {
          newSetH[j][0] = nextGenericName();
          newSetL[j][0] = "";
        } else {
          newSetH[j][0] = oldSetF[oldS - 1][0] !== "" ? oldSetF[oldS - 1][0] : oldSetV[oldS - 1][0] || `Stage ${j + 1}`;
          newSetL[j][0] = oldSetF[oldS - 1][4] ?? "";
          const mF = oldSetF[oldS - 1][5];
          if (!isBlank(mF) && !(typeof mF === "string" && mF.startsWith("="))) {
            newSetM[j][0] = mF;
          } else {
            newSetM[j][0] = `=IF(OR(ROW()-21>In_NStages,SUM($L$22:$L$71)=0),0,(N(L${rn})/SUM($L$22:$L$71))*In_NDA)`;
          }
        }
      }

      // Build Revenue editable arrays (never touch formula cols!)
      // <=v30: F=0,G=1,H=2,I=3,J=4,K=5,L=6,M=7,N=8,O=9,P=10(esc),Q=11,R=12(gl),S=13,T=14(parcel),U=15(notes)
      // v31-v38: F=0,G=1,H=2,I=3,J=4,K=5,L=6,M=7,N=8,O=9,P=10(freq),Q=11(esc),R=12,S=13(gl),T=14,U=15(parcel),V=16(notes)
      // v39+: F=0,G=1,H=2(rebate),I=3,J=4,K=5(presale),L=6,M=7(settle),N=8(span),O=9,P=10(m1),Q=11(freq),R=12(esc),S=13,T=14(gl),U=15,V=16(parcel),W=17(notes)
      const oldRev = rRevFU.formulas;
      const newRevFG = Array.from({ length: 50 }, () => ["", ""]);
      const newRevH = Array.from({ length: 50 }, () => [""]);
      const newRevJ = Array.from({ length: 50 }, (_, i) => [`=N(INDEX(Prog_PreSale,$B${7 + i}))`]);
      const newRevLM = Array.from({ length: 50 }, (_, i) => [`=N(INDEX(Prog_Settle,$B${7 + i}))`, 2]);
      const newRevOP = Array.from({ length: 50 }, () => [0.75, "Y"]);
      const newRevOQ = Array.from({ length: 50 }, () => [0.75, "M", isV33EscNSR ? "S" : "Y"]);
      const newRevR = Array.from({ length: 50 }, () => ["41003 – Land Subdivision"]);
      const newRevTU = Array.from({ length: 50 }, () => (isV27InlineLand ? ["=Costs!$C$35", ""] : isV26MultiLand ? ["", "Parcel 1"] : ["", ""]));

      const mapRevCell = (val, oldRn, newRn) => expandRowFormula(normRowFormula(val, oldRn), newRn);
      for (let j = 0; j < newN; j++) {
        const oldS = newSlots[j];
        if (oldS === null) continue;
        const oldRn = 6 + oldS;
        const newRn = 7 + j;
        const rRow = oldRev[oldS - 1];
        if (!isRevenueTiedToLots) {
          newRevFG[j] = [mapRevCell(rRow[0], oldRn, newRn), mapRevCell(rRow[1], oldRn, newRn)];
        }
        if (isV39) {
          newRevH[j] = [mapRevCell(rRow[2], oldRn, newRn)];
          newRevJ[j] = [mapRevCell(rRow[5], oldRn, newRn)];
          newRevLM[j] = [mapRevCell(rRow[7], oldRn, newRn), mapRevCell(rRow[8], oldRn, newRn)];
          newRevOQ[j] = [mapRevCell(rRow[10], oldRn, newRn), String(rRow[11] || "M").trim() || "M", mapRevCell(rRow[12], oldRn, newRn)];
          newRevR[j] = [mapRevCell(rRow[14], oldRn, newRn)];
          newRevTU[j] = [mapRevCell(rRow[16], oldRn, newRn), mapRevCell(rRow[17], oldRn, newRn)];
        } else {
          newRevJ[j] = [mapRevCell(rRow[4], oldRn, newRn)];
          newRevLM[j] = [mapRevCell(rRow[6], oldRn, newRn), mapRevCell(rRow[7], oldRn, newRn)];
          if (isV31SpreadFreq) {
            newRevOQ[j] = [mapRevCell(rRow[9], oldRn, newRn), String(rRow[10] || "M").trim() || "M", mapRevCell(rRow[11], oldRn, newRn)];
            newRevR[j] = [mapRevCell(rRow[13], oldRn, newRn)];
            newRevTU[j] = [mapRevCell(rRow[15], oldRn, newRn), mapRevCell(rRow[16], oldRn, newRn)];
          } else {
            newRevOP[j] = [mapRevCell(rRow[9], oldRn, newRn), mapRevCell(rRow[10], oldRn, newRn)];
            newRevR[j] = [mapRevCell(rRow[12], oldRn, newRn)];
            newRevTU[j] = [mapRevCell(rRow[14], oldRn, newRn), mapRevCell(rRow[15], oldRn, newRn)];
          }
        }
      }

      // Build Critical Path overrides (v34 matrix F27:BC35 + M105:M154, or legacy F19:G68)
      const oldCP = rCPFG.formulas;
      let newCP = null;
      let newCPAlign = null;
      if (isV34CritPath) {
        const defaults = ["=Prog_Rate", "=Prog_Pct", "=Prog_DA", "=Prog_Buf", "=Prog_CT", "=Prog_CS", "=Prog_PF", "=Prog_SF", "=Prog_QPSLead"];
        if (isV40) defaults.push("Single");
        newCP = Array.from({ length: defaults.length }, (_, ri) => Array.from({ length: 50 }, () => defaults[ri]));
        newCPAlign = Array.from({ length: 50 }, () => [""]);
        const oldAlign = rCPAlign ? rCPAlign.values : [];
        for (let j = 0; j < newN; j++) {
          const oldS = newSlots[j];
          if (oldS !== null) {
            for (let ri = 0; ri < defaults.length; ri++) newCP[ri][j] = oldCP[ri]?.[oldS - 1] ?? defaults[ri];
            if (oldAlign[oldS - 1]) newCPAlign[j][0] = oldAlign[oldS - 1][0] ?? "";
          }
        }
      } else {
        newCP = Array.from({ length: 50 }, () => ["", ""]);
        for (let j = 0; j < newN; j++) {
          const oldS = newSlots[j];
          if (oldS !== null) newCP[j] = [oldCP[oldS - 1][0] ?? "", oldCP[oldS - 1][1] ?? ""];
        }
      }

      // Build Costs stage blocks
      const costWrites = costBlocks.map((cb) => {
        const defGst = cb.sec.defaultGst || "Y";
        const defSpread = (isV31SpreadFreq && cb.k !== "bond") ? "M" : "N";
        const defEscC = (isV33EscNSR && cb.k !== "bond") ? "R" : "Y";
        const emptyRow = () => ({
          b: "",
          dg: ["", "", "", ""],
          il: isV24CostGST ? ["", "", defSpread, defEscC, defGst] : ["", "", defSpread, defEscC],
          fund: "",
          notes: "",
        });
        const oldSlices = [];
        for (let s = 0; s < oldN; s++) {
          const sl = [];
          for (let k = 0; k < cb.rVal; k++) {
            const idx0 = s * cb.rVal + k;
            if (idx0 >= cb.touchCount) { sl.push(emptyRow()); continue; }
            const rn = cb.wR1 + idx0;
            sl.push({
              b: normRowFormula(cb.rgB.formulas[idx0][0], rn),
              dg: cb.rgDG.formulas[idx0].map((v) => normRowFormula(v, rn)),
              il: cb.rgIL.formulas[idx0].map((v) => normRowFormula(v, rn)),
              fund: normRowFormula(cb.rgFund.formulas[idx0][0], rn),
              notes: normRowFormula(cb.rgNotes.formulas[idx0][0], rn),
            });
          }
          oldSlices.push(sl);
        }

        const outB = Array.from({ length: cb.touchCount }, () => [""]);
        const outDG = Array.from({ length: cb.touchCount }, () => ["", "", "", ""]);
        const outIL = Array.from({ length: cb.touchCount }, () => (isV24CostGST ? ["", "", "N", "Y", defGst] : ["", "", "N", "Y"]));
        const outFund = Array.from({ length: cb.touchCount }, () => [""]);
        const outNotes = Array.from({ length: cb.touchCount }, () => [""]);

        for (let j = 0; j < newN; j++) {
          const oldS = newSlots[j];
          const sl = oldS === null ? null : oldSlices[oldS - 1];
          for (let k = 0; k < cb.rVal; k++) {
            const idx0 = j * cb.rVal + k;
            if (idx0 >= cb.touchCount) break;
            const rn = cb.wR1 + idx0;
            const obj = sl ? sl[k] : emptyRow();
            outB[idx0][0] = expandRowFormula(obj.b, rn);
            outDG[idx0] = obj.dg.map((v) => expandRowFormula(v, rn));
            outIL[idx0] = obj.il.map((v) => expandRowFormula(v, rn));
            outFund[idx0][0] = expandRowFormula(obj.fund, rn);
            outNotes[idx0][0] = expandRowFormula(obj.notes, rn);
          }
        }
        return { wR1: cb.wR1, wR2: cb.wR2, outB, outDG, outIL, outFund, outNotes };
      });

      // Remap Loans C14:E33 positional INDEX(StgName, k) references
      const newLnCE = rLnCE.formulas.map((r) => [r[0], r[1], r[2]]);
      let loansDirty = false;
      for (let i = 0; i < newLnCE.length; i++) {
        let removedHit = false;
        for (let c = 0; c < 3; c++) {
          const f = newLnCE[i][c];
          if (typeof f === "string" && /INDEX\(\s*StgName\s*,\s*\d+\s*\)/i.test(f)) {
            const updated = f.replace(/INDEX\(\s*StgName\s*,\s*(\d+)\s*\)/gi, (_m, numStr) => {
              const oldIdx = parseInt(numStr, 10);
              if (oldIdx < 1 || oldIdx > oldN) return _m;
              const mapped = oldToNew.get(oldIdx);
              if (mapped === undefined) {
                removedHit = true;
                return _m;
              }
              return `INDEX(StgName,${mapped})`;
            });
            if (updated !== f) {
              newLnCE[i][c] = updated;
              loansDirty = true;
            }
          }
        }
        if (removedHit) {
          newLnCE[i][2] = "Nil (unsecured)";
          loansDirty = true;
        }
      }

      // Reorder Lots tab if populated rows exist
      const lotsVals = rLotsBK.values;
      const oldNameLowSet = new Set(oldStageNames.map((nm) => nm.toLowerCase()));
      const lotBuckets = new Map();
      const otherLotRows = [];
      let hasAnyLotRows = false;
      for (const r of lotsVals) {
        const rec = [r[0], r[1], r[2], r[3], r[4], r[6], r[8], r[9]]; // B,C,D,E,F,H,J,K
        if (!rec.some((x) => !isBlank(x))) continue;
        hasAnyLotRows = true;
        const bLow = String(r[0] || "").trim().toLowerCase();
        if (oldNameLowSet.has(bLow)) {
          if (!lotBuckets.has(bLow)) lotBuckets.set(bLow, []);
          lotBuckets.get(bLow).push(rec);
        } else {
          otherLotRows.push(rec);
        }
      }

      let lotsDirty = false;
      let aBF = null, aH = null, aJK = null;
      if (hasAnyLotRows) {
        const rebuilt = [];
        for (let j = 0; j < newN; j++) {
          const oldSlot = newSlots[j];
          const dispNm = oldSlot !== null ? String(oldStageNames[oldSlot - 1] || "") : String(newSetH[j][0] || "");
          const nmLow = dispNm.trim().toLowerCase();
          const bkt = lotBuckets.get(nmLow);
          if (bkt && bkt.length > 0) {
            if (rebuilt.length > 0) rebuilt.push(["", "", "", "", "", "", "", ""]);
            for (const rec of bkt) rebuilt.push(rec);
          }
        }
        if (otherLotRows.length > 0) {
          if (rebuilt.length > 0) rebuilt.push(["", "", "", "", "", "", "", ""]);
          for (const rec of otherLotRows) rebuilt.push(rec);
        }
        if (rebuilt.length > lotsMaxRows) {
          throw new Error(`Reordering lots needs ${rebuilt.length} rows, exceeding ${lotsMaxRows.toLocaleString("en-AU")} limit.`);
        }
        aBF = Array.from({ length: lotsMaxRows }, () => ["", "", "", "", ""]);
        aH = Array.from({ length: lotsMaxRows }, () => [""]);
        aJK = Array.from({ length: lotsMaxRows }, () => ["", ""]);
        for (let i = 0; i < rebuilt.length; i++) {
          const rec = rebuilt[i];
          aBF[i] = [rec[0] ?? "", rec[1] ?? "", rec[2] ?? "", rec[3] ?? "", rec[4] ?? ""];
          aH[i][0] = rec[5] ?? "";
          aJK[i] = [rec[6] ?? "", rec[7] ?? ""];
        }
        lotsDirty = true;
      }

      // Commit atomically in a single manual-calc batch
      const sheetsToUnprot = ["Setup", "Costs", "Revenue", "Critical Path", "Stage Summary"];
      if (loansDirty) sheetsToUnprot.push("Loans");
      if (lotsDirty) sheetsToUnprot.push("Lots", "Lists");
      const protState = await unprotectSheets(ctx, sheetsToUnprot);

      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsSet.getRange("H20").values = [[newN]];
        wsSet.getRange("H22:H71").formulas = newSetH;
        if (!isRevenueTiedToLots) wsSet.getRange("L22:L71").formulas = newSetL;
        wsSet.getRange("M22:M71").formulas = newSetM;
        syncSetupStageRows(wsSet, newN);

        if (!isRevenueTiedToLots) wsR.getRange("F7:G56").formulas = newRevFG;
        if (rlMove.rebateCol) wsR.getRange(`${rlMove.rebateCol}7:${rlMove.rebateCol}56`).formulas = newRevH;
        wsR.getRange(`${rlMove.presaleCol}7:${rlMove.presaleCol}56`).formulas = newRevJ;
        wsR.getRange(`${rlMove.settleCol}7:${rlMove.spanCol}56`).formulas = newRevLM;
        if (isV31SpreadFreq) {
          wsR.getRange(`${rlMove.m1Col}7:${rlMove.escCol}56`).formulas = newRevOQ;
          wsR.getRange(`${rlMove.glCol}7:${rlMove.glCol}56`).formulas = newRevR;
          wsR.getRange(`${rlMove.parcelCol}7:${rlMove.notesCol}56`).formulas = newRevTU;
        } else {
          wsR.getRange(`${rlMove.m1Col}7:${rlMove.escCol}56`).formulas = newRevOP;
          wsR.getRange(`${rlMove.glCol}7:${rlMove.glCol}56`).formulas = newRevR;
          wsR.getRange(`${rlMove.parcelCol}7:${rlMove.notesCol}56`).formulas = newRevTU;
        }

        if (isV34CritPath) {
          wsCP.getRange(isV40 ? "F27:BC36" : "F27:BC35").formulas = newCP;
          wsCP.getRange("M105:M154").values = newCPAlign;
        } else {
          wsCP.getRange("F19:G68").formulas = newCP;
        }

        for (const cw of costWrites) {
          wsC.getRange(`${cc.glCol}${cw.wR1}:${cc.glCol}${cw.wR2}`).formulas = cw.outB;
          wsC.getRange(`D${cw.wR1}:G${cw.wR2}`).formulas = cw.outDG;
          wsC.getRange(`I${cw.wR1}:${ilEndCol}${cw.wR2}`).formulas = cw.outIL;
          wsC.getRange(`${cc.fundCol}${cw.wR1}:${cc.fundCol}${cw.wR2}`).formulas = cw.outFund;
          wsC.getRange(`${cc.notesCol}${cw.wR1}:${cc.notesCol}${cw.wR2}`).formulas = cw.outNotes;
        }

        if (isV19Decoupled && newN !== oldN) {
          for (const cm of costMeta) {
            const rVal = Number(cm.rgR.values[0][0]) || 0;
            hideBlockDelta(wsC, cm.sec.rStart + 50, oldN * rVal, newN * rVal, 250);
          }
        }
        hideBlockDelta(wsR, 7, oldN, newN, 50);
        hideBlockDelta(wsCP, isV34CritPath ? 40 : 19, oldN, newN, 50);
        hideBlockDelta(wsSS, 6, Math.min(12, oldN), Math.min(12, newN), 12);

        if (loansDirty) wsL.getRange("C14:E33").formulas = newLnCE;
        if (lotsDirty) {
          wsLo.getRange(`10:${lotsEndRow()}`).rowHidden = false;
          wsLo.getRange(`B10:F${lotsEndRow()}`).values = aBF;
          wsLo.getRange(`H10:H${lotsEndRow()}`).values = aH;
          wsLo.getRange(`J10:K${lotsEndRow()}`).values = aJK;
        }

        try { wsSet.getRange(`H${21 + followStage}`).select(); } catch (_) {}
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });

      if (lotsDirty) {
        await rebuildSubStageListInContext(ctx, true);
      }
      // Keep Lists!AH4:AH53 shadow list in sync with transformed stage names
      try {
        const wsLiSync = ctx.workbook.worksheets.getItem("Lists");
        try { wsLiSync.protection.unprotect(); } catch (_) {}
        const syncNames50 = Array.from({ length: 50 }, (_, j) => {
          if (j < newN) {
            const os = newSlots[j];
            return [os !== null ? String(oldStageNames[os - 1] || `Stage ${j + 1}`) : String(newSetH[j][0] || `Stage ${j + 1}`)];
          }
          return [`Stage ${j + 1}`];
        });
        wsLiSync.getRange("AH4:AH53").values = syncNames50;
        try { wsLiSync.protection.protect(protectOptsFor("Lists")); } catch (_) {}
      } catch (_) {}
      await reprotectSheets(ctx, protState);

      nextSelected = followStage;
      finalN = newN;
      const secStr = ((performance.now() - t0) / 1000).toFixed(1);
      if (mode === "moveUp") {
        lastStageMoveUndo = { mode: "moveDown", stageIdx: followStage };
        statusMsg = `Moved "${movedStageName}" up to Stage ${followStage} (${secStr}s)`;
      } else if (mode === "moveDown") {
        lastStageMoveUndo = { mode: "moveUp", stageIdx: followStage };
        statusMsg = `Moved "${movedStageName}" down to Stage ${followStage} (${secStr}s)`;
      } else {
        lastStageMoveUndo = null;
        if (mode === "insertBelow") statusMsg = `Inserted "${newSetH[followStage - 1][0]}" as Stage ${followStage} (${secStr}s)`;
        else statusMsg = `Removed "${removedStageName}" — ${newN} active stages (${secStr}s)`;
      }
    });

    if (statusMsg) {
      selectedStageIdx = nextSelected;
      currentNStages = finalN;
      $("in-stages").value = String(finalN);
      setStatus(statusMsg, "ok", Boolean(lastStageMoveUndo));
      busy = false;
      await refreshDashboard(true);
      return;
    }
  } catch (err) {
    setStatus(`Stage update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 3. LOTS ROW-8 DROPDOWN FILTERING & SUB-STAGE LIST ----------

async function applyLotsRow8Filter() {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();

  try {
    let visibleCnt = 0;
    let totalUsed = 0;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const rStgF = wsLo.getRange("B8").load("values");
      const rSubF = wsLo.getRange("C8").load("values");
      const rStatF = wsLo.getRange("J8").load("values");
      const rBlk = wsLo.getRange(`B10:J${lotsEndRow()}`).load("values");
      await ctx.sync();

      const sF = String(rStgF.values[0][0] || "All Stages").trim();
      const uF = String(rSubF.values[0][0] || "All Sub Stages").trim();
      const tF = String(rStatF.values[0][0] || "All Statuses").trim();

      const allMode =
        (sF === "" || sF.toLowerCase() === "all stages") &&
        (uF === "" || uF.toLowerCase() === "all sub stages") &&
        (tF === "" || tF.toLowerCase() === "all statuses");

      await runWithManualCalc(ctx, async (app, wasManual) => {
        try { wsLo.protection.unprotect(); } catch (_) {}

        if (allMode) {
          wsLo.getRange(`10:${lotsEndRow()}`).rowHidden = false;
        } else {
          const vals = rBlk.values; // B=0 (Stage), C=1 (Sub Stage), J=8 (Status)
          const sLow = sF.toLowerCase(), uLow = uF.toLowerCase(), tLow = tF.toLowerCase();
          const useS = sF !== "" && sLow !== "all stages";
          const useU = uF !== "" && uLow !== "all sub stages";
          const useT = tF !== "" && tLow !== "all statuses";

          // Build contiguous show/hide runs
          let runStart = 0;
          let runHide = null;
          const flush = (endIdx) => {
            if (runHide === null) return;
            wsLo.getRange(`${10 + runStart}:${10 + endIdx}`).rowHidden = runHide;
          };

          for (let i = 0; i < vals.length; i++) {
            const row = vals[i];
            const bVal = String(row[0] || "").trim();
            const cVal = String(row[1] || "").trim();
            const jVal = String(row[8] || "").trim();
            if (bVal || cVal || !isBlank(row[2])) totalUsed++;

            let show = true;
            if (useS) show = bVal.toLowerCase() === sLow;
            if (show && useU) show = cVal.toLowerCase() === uLow;
            if (show && useT) show = jVal.toLowerCase() === tLow;
            if (show && (bVal || !isBlank(row[2]))) visibleCnt++;

            const wantHide = !show;
            if (wantHide !== runHide) {
              flush(i - 1);
              runStart = i;
              runHide = wantHide;
            }
          }
          flush(vals.length - 1);
        }

        try { wsLo.protection.protect(protectOptsFor("Lots")); } catch (_) {}
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
    });

    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(totalUsed > 0 ? `Filtered Lots: ${visibleCnt} of ${totalUsed} shown (${sec}s)` : `Lots filter updated (${sec}s)`, "ok");
  } catch (err) {
    setStatus(`Lot filter failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function resetLotsRow8Filters() {
  if (!inExcel || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsLo = ctx.workbook.worksheets.getItem("Lots");
      safeSuspendScreenOnly(app);
      try { wsLo.protection.unprotect(); } catch (_) {}
      wsLo.getRange("B8").values = [["All Stages"]];
      wsLo.getRange("C8").values = [["All Sub Stages"]];
      wsLo.getRange("J8").values = [["All Statuses"]];
      try {
        const wsCFReset = ctx.workbook.worksheets.getItem("Cashflow");
        wsCFReset.getRange("C5").values = [["All stages"]];
      } catch (_) {}
      try {
        const wsLiSync = ctx.workbook.worksheets.getItem("Lists");
        const stg50 = Array.from({ length: 50 }, (_, i) => {
          const stObj = (deal.setup.stages || []).find((s) => Number(s.idx) === i + 1);
          return [stObj && stObj.name ? String(stObj.name).trim() : `Stage ${i + 1}`];
        });
        wsLiSync.getRange("AH4:AH53").values = stg50;
      } catch (_) {}
      wsLo.getRange(`10:${lotsEndRow()}`).rowHidden = false;
      try { wsLo.protection.protect(protectOptsFor("Lots")); } catch (_) {}
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });
    setStatus("All Lot filters reset.", "ok");
  } catch (err) {
    setStatus(`Reset filters failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function rebuildSubStageListInContext(ctx, skipProtect = false) {
  const wsLo = ctx.workbook.worksheets.getItem("Lots");
  const wsList = ctx.workbook.worksheets.getItem("Lists");
  const rSub = wsLo.getRange(`C10:C${lotsEndRow()}`).load("values");
  const rCurF = wsLo.getRange("C8").load("values");
  await ctx.sync();

  const seen = new Map();
  for (const r of rSub.values) {
    const s = String(r[0] || "").trim();
    if (s && !seen.has(s.toLowerCase())) seen.set(s.toLowerCase(), s);
  }
  const items = Array.from(seen.values()).sort((a, b) => {
    const na = Number(a), nb = Number(b);
    if (Number.isFinite(na) && Number.isFinite(nb)) return na - nb;
    if (Number.isFinite(na)) return -1;
    if (Number.isFinite(nb)) return 1;
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" });
  });

  const out = Array.from({ length: 1500 }, (_, i) => [i < items.length ? items[i] : ""]);
  if (!skipProtect) wsList.protection.unprotect();
  wsList.getRange("AG5:AG1504").values = out;
  if (!skipProtect) wsList.protection.protect(protectOptsFor("Lists"));

  const curF = String(rCurF.values[0][0] || "All Sub Stages").trim();
  if (curF && curF.toLowerCase() !== "all sub stages" && !seen.has(curF.toLowerCase())) {
    if (!skipProtect) wsLo.protection.unprotect();
    wsLo.getRange("C8").values = [["All Sub Stages"]];
    if (!skipProtect) wsLo.protection.protect(protectOptsFor("Lots"));
  }
  await ctx.sync();
}

async function rebuildSubStageList() {
  if (!inExcel || busy) return;
  busy = true;
  try {
    await Excel.run((ctx) => rebuildSubStageListInContext(ctx));
  } catch (_) {
  } finally {
    busy = false;
  }
}

// ---------- 4. SMART INCREMENTAL LOTS SYNC (PRESERVES ALL EXISTING LOT DATA!) ----------

function lotRowHasUserData(rowArr) {
  // rowArr = [B:stage, C:sub, D:lotNo, E:area, F:price, H:rebates, J:status, K:comments]
  for (let i = 1; i < rowArr.length; i++) {
    if (!isBlank(rowArr[i])) return true;
  }
  return false;
}

async function syncLotsWithSetup(autoFromSetup = false) {
  if (!inExcel || busy) return;
  if (isRevenueTiedToLots) {
    if (!autoFromSetup) setStatus("Revenue is Tied to Lots — edit Lots directly or switch Tie OFF on Revenue.", "err");
    return;
  }
  busy = true;
  const t0 = performance.now();

  try {
    let plan = null;
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const rNStg = wsSet.getRange("H20").load("values");
      const rNames = wsSet.getRange("H22:H71").load("values");
      const rTgtLots = wsSet.getRange("L22:L71").load("values");
      const rLots = wsLo.getRange(`B10:K${lotsEndRow()}`).load("values");
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));
      const stageNames = [];
      const stageNameMap = new Map(); // lower -> 0-based stage idx
      const targets = [];
      for (let s = 0; s < nStages; s++) {
        const nm = String(rNames.values[s][0] || `Stage ${s + 1}`).trim();
        stageNames.push(nm);
        stageNameMap.set(nm.toLowerCase(), s);
        targets.push(Math.max(0, Math.round(Number(rTgtLots.values[s][0]) || 0)));
      }

      // Parse all existing lot rows grouped by stage (preserving exact row order within each stage)
      const byStage = Array.from({ length: nStages }, () => []);
      const otherRows = [];
      let existingTotal = 0;

      for (const r of rLots.values) {
        // B=0, C=1, D=2, E=3, F=4, H=6, J=8, K=9
        const rec = [r[0], r[1], r[2], r[3], r[4], r[6], r[8], r[9]];
        if (rec.every((x) => isBlank(x))) continue;
        existingTotal++;
        const stgKey = String(rec[0] || "").trim().toLowerCase();
        if (stageNameMap.has(stgKey)) {
          byStage[stageNameMap.get(stgKey)].push(rec);
        } else {
          otherRows.push(rec);
        }
      }

      // Check deltas per stage
      let addedTotal = 0;
      let removedTotal = 0;
      let dataRowsDeleted = 0;
      const deletionsSummary = [];
      const revertMap = []; // { stageIdx0, oldCount }

      for (let s = 0; s < nStages; s++) {
        const curArr = byStage[s];
        const cur = curArr.length;
        const tgt = targets[s];
        if (tgt > cur) {
          addedTotal += (tgt - cur);
        } else if (tgt < cur) {
          const dropCnt = cur - tgt;
          removedTotal += dropCnt;
          let stageDataDrops = 0;
          for (let i = tgt; i < cur; i++) {
            if (lotRowHasUserData(curArr[i])) stageDataDrops++;
          }
          if (stageDataDrops > 0) {
            dataRowsDeleted += stageDataDrops;
            deletionsSummary.push(`${stageNames[s]}: ${cur} → ${tgt} (${stageDataDrops} with data)`);
            revertMap.push({ stageIdx0: s, oldCount: cur });
          }
        }
      }

      if (addedTotal === 0 && removedTotal === 0) {
        plan = { noOp: true };
        return;
      }

      // Build new stage-ordered output array (1-row blank separator between non-empty stages)
      const finalRows = [];
      for (let s = 0; s < nStages; s++) {
        const curArr = byStage[s];
        const tgt = targets[s];
        const outStage = curArr.slice(0, Math.min(curArr.length, tgt));
        for (let add = outStage.length; add < tgt; add++) {
          // ONLY Stage column (Col B) pre-populated; all other columns blank for user input!
          outStage.push([stageNames[s], "", "", "", "", "", "", ""]);
        }
        if (outStage.length > 0) {
          if (finalRows.length > 0) finalRows.push(["", "", "", "", "", "", "", ""]);
          for (const rec of outStage) finalRows.push(rec);
        }
      }
      if (otherRows.length > 0) {
        if (finalRows.length > 0) finalRows.push(["", "", "", "", "", "", "", ""]);
        for (const rec of otherRows) finalRows.push(rec);
      }

      if (finalRows.length > lotsMaxRows) {
        throw new Error(`Needs ${finalRows.length} rows on Lots tab, exceeding ${lotsMaxRows.toLocaleString("en-AU")} row limit.`);
      }

      plan = {
        noOp: false,
        addedTotal,
        removedTotal,
        dataRowsDeleted,
        deletionsSummary,
        revertMap,
        finalRows,
        t0,
      };
    });

    if (!plan || plan.noOp) {
      if (!autoFromSetup) setStatus("Lots tab already matches Setup stage counts.", "ok");
      busy = false;
      return;
    }

    // If reducing lots would delete populated lot data -> STOP and show prominent confirmation warning!
    if (plan.dataRowsDeleted > 0) {
      pendingLotSyncPlan = plan;
      $("lot-del-msg").innerHTML =
        `Reducing lot counts will permanently delete <strong>${plan.dataRowsDeleted} populated lot row${plan.dataRowsDeleted === 1 ? "" : "s"}</strong>:<br>` +
        plan.deletionsSummary.map((s) => `&bull; ${escapeHtml(s)}`).join("<br>");
      $("lot-del-warn").classList.remove("hidden");
      setStatus("Confirmation needed before deleting populated lot rows.", "err");
      busy = false;
      return;
    }

    // Zero data loss -> commit immediately!
    busy = false;
    await commitLotSyncPlan(plan);
  } catch (err) {
    setStatus(`Lots sync failed: ${friendlyErr(err)}`, "err");
    busy = false;
  }
}

async function commitLotSyncPlan(plan) {
  if (!inExcel || busy) return;
  busy = true;
  pendingLotSyncPlan = null;
  $("lot-del-warn").classList.add("hidden");
  const t0 = performance.now();

  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const aBF = Array.from({ length: lotsMaxRows }, () => ["", "", "", "", ""]);
      const aH = Array.from({ length: lotsMaxRows }, () => [""]);
      const aJK = Array.from({ length: lotsMaxRows }, () => ["", ""]);

      for (let i = 0; i < Math.min(lotsMaxRows, plan.finalRows.length); i++) {
        const r = plan.finalRows[i];
        aBF[i] = [r[0] ?? "", r[1] ?? "", r[2] ?? "", r[3] ?? "", r[4] ?? ""];
        aH[i][0] = r[5] ?? "";
        aJK[i] = [r[6] ?? "", r[7] ?? ""];
      }

      safeSuspend(app);
      try { wsLo.protection.unprotect(); } catch (_) {}
      wsLo.getRange(`10:${lotsEndRow()}`).rowHidden = false;
      wsLo.getRange(`B10:F${lotsEndRow()}`).values = aBF;
      wsLo.getRange(`H10:H${lotsEndRow()}`).values = aH;
      wsLo.getRange(`J10:K${lotsEndRow()}`).values = aJK;
      try { wsLo.protection.protect(protectOptsFor("Lots")); } catch (_) {}
      await ctx.sync();

      await rebuildSubStageListInContext(ctx);
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    const parts = [];
    if (plan.addedTotal > 0) parts.push(`+${plan.addedTotal} blank stage row${plan.addedTotal === 1 ? "" : "s"}`);
    if (plan.removedTotal > 0) parts.push(`-${plan.removedTotal} row${plan.removedTotal === 1 ? "" : "s"}`);
    setStatus(`Lots synced (${parts.join(", ")}) in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    busy = false;
    await applyLotsRow8Filter();
  } catch (err) {
    setStatus(`Lots commit failed: ${friendlyErr(err)}`, "err");
    busy = false;
  }
}

async function cancelAndRevertLotSync() {
  const plan = pendingLotSyncPlan;
  pendingLotSyncPlan = null;
  $("lot-del-warn").classList.add("hidden");
  if (!plan || !plan.revertMap || plan.revertMap.length === 0 || !inExcel) {
    setStatus("Cancelled — Lots tab left unchanged.");
    return;
  }
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      try { wsSet.protection.unprotect(); } catch (_) {}
      for (const item of plan.revertMap) {
        wsSet.getRange(`L${22 + item.stageIdx0}`).values = [[item.oldCount]];
      }
      try { wsSet.protection.protect(protectOptsFor("Setup")); } catch (_) {}
      await ctx.sync();
      ctx.workbook.application.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });
    setStatus("Cancelled — Setup lot counts reverted to match Lots tab.", "ok");
  } catch (err) {
    setStatus(`Revert warning: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 5. COST LINE MANAGER (FAST <1-2s) ----------

async function applyCostLinesFromInputs() {
  if (!inExcel) { setStatus("Open inside Excel to update cost rows.", "err"); return; }
  if (busy) return;

  const key = $("sel-cost-sec").value;
  const spec = getCostSections()[key];
  const reqG = parseInt($("in-g-cnt").value, 10);
  const reqR = spec.multiStage ? parseInt($("in-r-cnt").value, 10) : 0;

  if (!Number.isFinite(reqG) || reqG < spec.minG || reqG > spec.maxG) {
    setStatus(`${spec.gLbl} count must be between ${spec.minG} and ${spec.maxG}.`, "err");
    return;
  }
  const maxStageCap = spec.maxStageRows || 250;
  const stageOff = spec.stageOffset || 50;
  if (spec.multiStage && (!Number.isFinite(reqR) || reqR < 0 || currentNStages * reqR > maxStageCap)) {
    setStatus(`Per-stage rows must be 0-${Math.floor(maxStageCap / Math.max(1, currentNStages))} for ${currentNStages} stages.`, "err");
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

      const oldR = spec.multiStage ? (currentSelectors[spec.rKey] ?? 0) : 0;

      if (spec.isComplexLandChild) {
        const rL3 = wsC.getRange("L3").load("values");
        await ctx.sync();
        const nParcels = Math.max(1, Math.min(8, Number(rL3.values[0][0]) || 2));
        await runWithManualCalc(ctx, async (_app, wasManual) => {
          try { wsC.protection.unprotect(); } catch (_) {}
          wsC.getRange(spec.gCell).values = [[reqG]];
          if (spec.gCell === "C34") {
            for (let p = 1; p <= nParcels; p++) hideBlockRange(wsC, 35 + (p - 1) * 11 + 3, reqG, 5);
          } else {
            const acqCnt = Math.max(0, Math.min(6, reqG - 2));
            for (let p = 1; p <= nParcels; p++) hideBlockRange(wsC, 150 + (p - 1) * 12 + 4, acqCnt, 6);
          }
          try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
          if (wasManual) app.calculate(Excel.CalculationType.recalculate);
        });
        return;
      }

      // Fast Path A: non-staged OR v19/v20/v21 decoupled Global-only edit
      if (!spec.multiStage || (isV19Decoupled && reqR === oldR)) {
        safeSuspend(app);
        try { wsC.protection.unprotect(); } catch (_) {}
        wsC.getRange(spec.gCell).values = [[reqG]];
        const cap = spec.multiStage ? stageOff : spec.maxRows;
        hideBlockRange(wsC, spec.rStart, reqG, cap);
        if (spec.isCustom && isV44 && custSections[spec.custIdx - 1]) {
          custSections[spec.custIdx - 1].rows = reqG;
          if (isV45) custSections[spec.custIdx - 1].stageRows = reqR;
          await syncCustomSectionsVisibility(ctx, wsC);
          renderCustomSectionsUI();
        }
        try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
        await ctx.sync();
        return;
      }

      // Fast Path B: Stage row count changed (remap ONLY active stage span)
      const rNStg = wsSet.getRange("H20").load("values");
      const rGCell = wsC.getRange(spec.gCell).load("values");
      const rRCell = wsC.getRange(spec.rCell).load("values");
      await ctx.sync();

      const nStages = Number(rNStg.values[0][0]) || 10;
      currentNStages = nStages;
      const curG = Number(rGCell.values[0][0]) || 0;
      const curR = Number(rRCell.values[0][0]) || 0;
      if (nStages * reqR > maxStageCap) {
        throw new Error(`Capacity exceeded: max ${Math.floor(maxStageCap / Math.max(1, nStages))} rows/stage for ${nStages} stages.`);
      }

      const rStart = spec.rStart;
      const readStartOffset = isV19Decoupled ? stageOff : 0;
      const oldSpan = isV19Decoupled ? (nStages * curR) : (curG + nStages * curR);
      const newSpan = isV19Decoupled ? (nStages * reqR) : (reqG + nStages * reqR);
      const touchCount = Math.min((spec.maxRows || 300) - readStartOffset, Math.max(oldSpan, newSpan));

      let wR1, wR2, ilEndCol, cc, outB, outDG, outIL, outQ, outV;
      if (touchCount > 0) {
        cc = getCostCols();
        ilEndCol = isV24CostGST ? "M" : "L";
        const defGst = spec.defaultGst || "Y";
        wR1 = rStart + readStartOffset;
        wR2 = wR1 + touchCount - 1;
        const rgB = wsC.getRange(`${cc.glCol}${wR1}:${cc.glCol}${wR2}`).load("formulas");
        const rgDG = wsC.getRange(`D${wR1}:G${wR2}`).load("formulas");
        const rgIL = wsC.getRange(`I${wR1}:${ilEndCol}${wR2}`).load("formulas");
        const rgQ = wsC.getRange(`${cc.fundCol}${wR1}:${cc.fundCol}${wR2}`).load("formulas");
        const rgV = wsC.getRange(`${cc.notesCol}${wR1}:${cc.notesCol}${wR2}`).load("formulas");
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
        const emptyRow = () => ({
          b: "",
          dg: ["", "", "", ""],
          il: isV24CostGST ? ["", "", "N", "Y", defGst] : ["", "", "N", "Y"],
          q: "",
          v: "",
        });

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

        outB = Array.from({ length: touchCount }, () => [""]);
        outDG = Array.from({ length: touchCount }, () => ["", "", "", ""]);
        outIL = Array.from({ length: touchCount }, () => (isV24CostGST ? ["", "", "N", "Y", defGst] : ["", "", "N", "Y"]));
        outQ = Array.from({ length: touchCount }, () => [""]);
        outV = Array.from({ length: touchCount }, () => [""]);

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
      }

      await runWithManualCalc(ctx, async (_app, wasManual) => {
        try { wsC.protection.unprotect(); } catch (_) {}
        wsC.getRange(spec.gCell).values = [[reqG]];
        wsC.getRange(spec.rCell).values = [[reqR]];
        if (touchCount > 0) {
          wsC.getRange(`${cc.glCol}${wR1}:${cc.glCol}${wR2}`).formulas = outB;
          wsC.getRange(`D${wR1}:G${wR2}`).formulas = outDG;
          wsC.getRange(`I${wR1}:${ilEndCol}${wR2}`).formulas = outIL;
          wsC.getRange(`${cc.fundCol}${wR1}:${cc.fundCol}${wR2}`).formulas = outQ;
          wsC.getRange(`${cc.notesCol}${wR1}:${cc.notesCol}${wR2}`).formulas = outV;
        }
        if (isV19Decoupled) {
          hideBlockRange(wsC, rStart, reqG, stageOff);
          hideBlockRange(wsC, rStart + stageOff, nStages * reqR, maxStageCap);
        } else {
          hideBlockRange(wsC, rStart, reqG + nStages * reqR, 300);
        }
        if (spec.isCustom && isV45 && custSections[spec.custIdx - 1]) {
          custSections[spec.custIdx - 1].rows = reqG;
          custSections[spec.custIdx - 1].stageRows = reqR;
          await syncCustomSectionsVisibility(ctx, wsC);
        }
        try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {}
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
    });

    currentSelectors[spec.gKey] = reqG;
    if (spec.multiStage) currentSelectors[spec.rKey] = reqR;
    if (spec.isCustom) renderCustomSectionsUI();
    renderCostMgrState();
    setStatus(`${spec.label} updated (${spec.multiStage ? `${reqG}G / ${reqR} per stg` : `${reqG} rows`}) in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
  } catch (err) {
    setStatus(`Cost update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 6. SUPERLOTS, LOANS & POPULATE LOTS / REVENUE ----------

async function applySuperlots(rawVal) {
  if (!inExcel || busy) return;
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
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      await runWithManualCalc(ctx, async () => {
        try { wsR.protection.unprotect(); } catch (_) {}
        wsR.getRange("F60").values = [[nextVal]];
        hideBlockRange(wsR, 62, nextVal, 50);
        try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
      });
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
  if (!inExcel || busy) return;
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
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const lc = getLoanCtrl();
      await runWithManualCalc(ctx, async () => {
        try { wsL.protection.unprotect(); } catch (_) {}
        wsL.getRange(lc.nLoans).values = [[nextVal]];
        for (const base of [14, 39, 66, 91]) hideBlockRange(wsL, base, nextVal, 20);
        try { wsL.protection.protect(protectOptsFor("Loans")); } catch (_) {}
      });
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

async function populateLotsFromRevenue() {
  if (!inExcel || busy) return;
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
      let rowsNeeded = 0, stagesWithLots = 0;
      const stageCounts = [];
      for (let s = 0; s < nStages; s++) {
        const cnt = Math.max(0, Math.round(Number(rRev.values[s][0]) || 0));
        stageCounts.push(cnt);
        if (cnt > 0) { rowsNeeded += cnt; stagesWithLots++; }
      }
      if (rowsNeeded <= 0) throw new Error("Revenue / Setup has 0 residential lots. Enter stage lot counts first.");
      if (rowsNeeded + Math.max(0, stagesWithLots - 1) > lotsMaxRows) {
        throw new Error(`Needs ${rowsNeeded + stagesWithLots - 1} rows, exceeding ${lotsMaxRows.toLocaleString("en-AU")} lot limit.`);
      }

      const aBF = Array.from({ length: lotsMaxRows }, () => ["", "", "", "", ""]);
      const aH = Array.from({ length: lotsMaxRows }, () => [""]);
      const aJK = Array.from({ length: lotsMaxRows }, () => ["", ""]);
      const lotStride = Math.max(...stageCounts) >= 1000 ? 10000 : 1000;

      let p = 0;
      for (let s = 0; s < nStages; s++) {
        const cnt = stageCounts[s];
        if (cnt <= 0) continue;
        const stgName = String(rNames.values[s][0] || `Stage ${s + 1}`).trim();
        const avgSize = isBlank(rRev.values[s][1]) ? "" : rRev.values[s][1];
        const avgPrice = isBlank(rRev.values[s][2]) ? "" : rRev.values[s][2];
        stagesPop++;
        for (let i = 1; i <= cnt; i++) {
          aBF[p] = [stgName, "", (s + 1) * lotStride + i, avgSize, avgPrice];
          aJK[p] = ["Unsold", ""];
          p++;
          totalCreated++;
        }
        if (p < lotsMaxRows) p++;
      }

      safeSuspend(app);
      try { wsLo.protection.unprotect(); } catch (_) {}
      wsLo.getRange("B8").values = [["All Stages"]];
      wsLo.getRange("C8").values = [["All Sub Stages"]];
      wsLo.getRange("J8").values = [["All Statuses"]];
      try {
        const wsCFReset = ctx.workbook.worksheets.getItem("Cashflow");
        wsCFReset.getRange("C5").values = [["All stages"]];
      } catch (_) {}
      try {
        const wsLiSync = ctx.workbook.worksheets.getItem("Lists");
        const stg50 = Array.from({ length: 50 }, (_, i) => {
          const stObj = (deal.setup.stages || []).find((s) => Number(s.idx) === i + 1);
          return [stObj && stObj.name ? String(stObj.name).trim() : `Stage ${i + 1}`];
        });
        wsLiSync.getRange("AH4:AH53").values = stg50;
      } catch (_) {}
      wsLo.getRange(`10:${lotsEndRow()}`).rowHidden = false;
      wsLo.getRange(`B10:F${lotsEndRow()}`).values = aBF;
      wsLo.getRange(`H10:H${lotsEndRow()}`).values = aH;
      wsLo.getRange(`J10:K${lotsEndRow()}`).values = aJK;
      try { wsLo.protection.protect(protectOptsFor("Lots")); } catch (_) {}
      await ctx.sync();

      await rebuildSubStageListInContext(ctx);
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    setStatus(`Populated ${totalCreated.toLocaleString("en-AU")} lots across ${stagesPop} stages in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Populate Lots failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function populateRevenueFromLots() {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Summarising Lots schedule into Setup & Revenue...");

  try {
    let updatedStages = 0, totalLots = 0;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");

      const rNStg = wsSet.getRange("H20").load("values");
      const rNames = wsSet.getRange("H22:H71").load("values");
      const rSetupLots = wsSet.getRange("L22:L71").load("values");
      const rRevEFG = wsR.getRange("E7:G56").load("formulas");
      const rLots = wsLo.getRange(`B10:I${lotsEndRow()}`).load("values");
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));
      const stats = new Map();
      for (const row of rLots.values) {
        const stgName = String(row[0] || "").trim().toLowerCase();
        if (!stgName) continue;
        if (!stats.has(stgName)) stats.set(stgName, { count: 0, areaSum: 0, areaN: 0, priceSum: 0, priceN: 0 });
        const st = stats.get(stgName);
        st.count++;
        const area = Number(row[3]), net = Number(row[7]);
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

// ---------- 7. JS SECANT RLV SOLVER ----------

async function solveRLV(mode = "margin") {
  if (!inExcel || busy) return;
  const isIrrMode = mode === "irr" && isV43;
  busy = true;
  $("btn-solve-rlv-setup").disabled = true;
  if ($("btn-solve-rlv-irr-setup")) $("btn-solve-rlv-irr-setup").disabled = true;
  $("btn-solve-rlv-def").disabled = true;
  const t0 = performance.now();
  setStatus(isIrrMode ? `Solving Residual Land Value (Target ${currentRlvIrrBasis})...` : "Solving Residual Land Value (Target Margin)...");

  try {
    let resultMsg = "";
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsF = ctx.workbook.worksheets.getItem("Funding");
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsRLV = ctx.workbook.worksheets.getItem("RLV");
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const secs = getCostSections(isV27InlineLand, selectedLandMode);
      const wsLP = (isV26MultiLand && !isV27InlineLand) ? ctx.workbook.worksheets.getItem("Land Parcels") : null;

      const reprot = await unprotectSheets(ctx, wsLP ? ["Costs", "Land Parcels", "RLV"] : ["Costs", "RLV"]);

      const rPx = wsC.getRange("C4"), rPxEx = wsC.getRange(getCostCols().priceExCell);
      const rLandMode = wsC.getRange("J3");
      const rTgt = wsSet.getRange("C16"), rSlope = wsRLV.getRange("E6");
      const rGap = wsF.getRange("E20"), rMargin = wsF.getRange("E19");
      const rRev = wsF.getRange("E9"), rDevCost = wsF.getRange("E14");
      const rTgtIrr = isIrrMode ? wsSet.getRange("C47").load("values") : null;
      const rBasis = isIrrMode ? wsSet.getRange("C48").load("values") : null;
      const rProjIrr = isIrrMode ? wsF.getRange("H4") : null;
      const rEqIrr = isIrrMode ? wsSum.getRange(getSumRows().eqIrr) : null;

      rPx.load(["formulas", "values"]);
      rPxEx.load("values"); rLandMode.load("values"); rTgt.load("values"); rSlope.load("values"); rGap.load("values");
      const rLpCnt = isV27InlineLand ? wsC.getRange("L3").load("values") : wsLP ? wsLP.getRange("C4").load("values") : null;
      const rLpPrices = wsLP ? wsLP.getRange("E8:E17").load(["formulas", "values"]) : null;
      const rV27Prices = isV27InlineLand ? Array.from({ length: 8 }, (_, i) => wsC.getRange(`C${36 + i * 11}`).load(["formulas", "values"])) : null;
      await ctx.sync();

      const isComplexLand = isV26MultiLand && String(rLandMode.values[0][0] || "").trim().toLowerCase() === "complex";
      const origFormula = rPx.formulas[0][0];
      const origNum = Number(rPx.values[0][0]) || 0;
      const origLpFormulas = rV27Prices ? rV27Prices.map((r) => [r.formulas[0][0]]) : rLpPrices ? rLpPrices.formulas.map((r) => [r[0]]) : null;
      const origLpVals = rV27Prices ? rV27Prices.map((r) => Number(r.values[0][0]) || 0) : rLpPrices ? rLpPrices.values.map((r) => Number(r[0]) || 0) : null;
      const maxP = isV27InlineLand ? 8 : 10;
      const nParcels = rLpCnt ? Math.max(1, Math.min(maxP, Number(rLpCnt.values[0][0]) || 2)) : 1;
      const tgt = isIrrMode ? (Number(rTgtIrr.values[0][0]) || 0.2) : (Number(rTgt.values[0][0]) || 0.2);
      const irrBasis = isIrrMode && String(rBasis.values[0][0] || "Project IRR") === "Equity IRR" ? "Equity IRR" : "Project IRR";
      let p0 = Number(rPxEx.values[0][0]) || 0;
      const ratio = (p0 > 0 && origNum > 0) ? (origNum / p0) : 1;
      const lpTotalEntered = origLpVals ? origLpVals.slice(0, nParcels).reduce((a, b) => a + b, 0) : 0;

      app.calculate(Excel.CalculationType.recalculate);
      if (isIrrMode) {
        (irrBasis === "Equity IRR" ? rEqIrr : rProjIrr).load("values");
      } else {
        rGap.load("values"); rSlope.load("values");
      }
      await ctx.sync();

      const setLandEx = (priceEx) => {
        if (isComplexLand && origLpVals) {
          if (isV27InlineLand) {
            const scale = (baseP0 > 0 && lpTotalEntered > 0) ? (priceEx / baseP0) : 0;
            const per = priceEx / nParcels;
            for (let i = 0; i < nParcels; i++) {
              wsC.getRange(`C${36 + i * 11}`).values = [[scale > 0 ? origLpVals[i] * scale : per]];
            }
          } else if (wsLP) {
            const out = origLpFormulas.map((r) => [r[0]]);
            if (baseP0 > 0 && lpTotalEntered > 0) {
              const scale = priceEx / baseP0;
              for (let i = 0; i < nParcels; i++) out[i][0] = origLpVals[i] * scale;
            } else {
              const per = priceEx / nParcels;
              for (let i = 0; i < nParcels; i++) out[i][0] = per;
            }
            wsLP.getRange("E8:E17").formulas = out;
          }
        } else {
          rPx.values = [[priceEx * ratio]];
        }
      };

      const baseP0 = p0;
      let runs = 1;

      const evalPrice = async (priceEx) => {
        setLandEx(priceEx);
        app.calculate(Excel.CalculationType.recalculate);
        if (isIrrMode) {
          (irrBasis === "Equity IRR" ? rEqIrr : rProjIrr).load("values");
          await ctx.sync();
          runs++;
          const val = Number((irrBasis === "Equity IRR" ? rEqIrr : rProjIrr).values[0][0]);
          const irr = Number.isFinite(val) ? val : -1;
          return { gap: irr - tgt, metric: irr };
        }
        rGap.load("values"); rMargin.load("values");
        await ctx.sync();
        runs++;
        return { gap: Number(rGap.values[0][0]) || 0, metric: Number(rMargin.values[0][0]) || 0 };
      };

      try {
        if (isIrrMode) {
          const rIrrRef = irrBasis === "Equity IRR" ? rEqIrr : rProjIrr;
          const m0raw = Number(rIrrRef.values[0][0]);
          let m0 = Number.isFinite(m0raw) ? m0raw : -1;
          let g0 = m0 - tgt;
          const pSeed = Math.max(10000, p0 > 0 ? p0 * (g0 > 0 ? 1.15 : 0.85) : 1000000);
          let p1 = pSeed;
          let ev = await evalPrice(p1);
          let g1 = ev.gap, m = ev.metric;
          while (Math.abs(g1) >= 0.0005 && runs < 14) {
            if (Math.abs(g1 - g0) < 1e-6) break;
            const p2 = Math.max(0, Math.min(p1 * 4 + 1e7, p1 - g1 * (p1 - p0) / (g1 - g0)));
            if (p1 === 0 && p2 === 0) break;
            p0 = p1; g0 = g1; p1 = p2;
            ev = await evalPrice(p1);
            g1 = ev.gap; m = ev.metric;
          }
          if (p1 <= 0 && m < tgt - 0.001) {
            ev = await evalPrice(0);
            m = ev.metric;
          }
          let stText = "";
          if (p1 <= 0 && m < tgt - 0.001) stText = `Target ${irrBasis} not achievable even at nil land cost`;
          else if (Math.abs(m - tgt) < 0.0015) stText = `Converged (within 0.15% of target ${irrBasis})`;
          else stText = `Approximate - ${irrBasis} ${(m * 100).toFixed(1)}% vs target ${(tgt * 100).toFixed(1)}%`;

          wsRLV.getRange("E27").values = [[m]];
          wsRLV.getRange("E28").values = [[p1]];
          wsRLV.getRange("E31").values = [[stText]];
          resultMsg = `RLV (${irrBasis}): ${fmtCurrency(p1)} ex GST (${runs} runs · ${((performance.now() - t0) / 1000).toFixed(1)}s)`;
        } else {
          let g0 = Number(rGap.values[0][0]) || 0;
          let slope = Number(rSlope.values[0][0]) || -1.2;
          if (slope >= -0.01) slope = -1.2;
          let p1 = Math.max(0, p0 - g0 / slope);
          let ev = await evalPrice(p1);
          let g1 = ev.gap, m = ev.metric;
          while (Math.abs(g1) >= 500 && runs < 12) {
            if (Math.abs(g1 - g0) < 1) break;
            const p2 = Math.max(0, p1 - g1 * (p1 - p0) / (g1 - g0));
            if (p1 === 0 && p2 === 0) break;
            p0 = p1; g0 = g1; p1 = p2;
            ev = await evalPrice(p1);
            g1 = ev.gap; m = ev.metric;
          }
          let stText = "";
          if (p1 <= 0 && m < tgt - 0.0005) stText = "Target margin not achievable even at nil land cost";
          else if (Math.abs(m - tgt) < 0.001) stText = "Converged (within 0.1% of target)";
          else stText = `Approximate - margin ${(m * 100).toFixed(1)}% vs target ${(tgt * 100).toFixed(1)}%`;

          wsRLV.getRange("E13").values = [[m]];
          wsRLV.getRange("E14").values = [[p1]];
          wsRLV.getRange("E18").values = [[stText]];
          wsRLV.getRange("E22").values = [[runs]];
          resultMsg = `RLV solved: ${fmtCurrency(p1)} ex GST (${runs} runs · ${((performance.now() - t0) / 1000).toFixed(1)}s)`;
        }
      } finally {
        if (isComplexLand && origLpFormulas) {
          if (isV27InlineLand) {
            for (let i = 0; i < 8; i++) wsC.getRange(`C${36 + i * 11}`).formulas = [[origLpFormulas[i][0]]];
          } else if (wsLP) {
            wsLP.getRange("E8:E17").formulas = origLpFormulas;
          }
        } else {
          rPx.formulas = [[origFormula]];
        }
        app.calculate(Excel.CalculationType.recalculate);
        rRev.load("values"); rDevCost.load("values");
        await ctx.sync();
        if (isIrrMode) {
          wsRLV.getRange("E32").values = [[Number(rRev.values[0][0]) || 0]];
          wsRLV.getRange("E33").values = [[Number(rDevCost.values[0][0]) || 0]];
          wsRLV.getRange("E34").values = [[tgt]];
          wsRLV.getRange("E30").values = [[nowExcelSerial()]];
        } else {
          wsRLV.getRange("E19").values = [[Number(rRev.values[0][0]) || 0]];
          wsRLV.getRange("E20").values = [[Number(rDevCost.values[0][0]) || 0]];
          wsRLV.getRange("E21").values = [[tgt]];
          wsRLV.getRange("E17").values = [[nowExcelSerial()]];
        }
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
    if ($("btn-solve-rlv-irr-setup")) $("btn-solve-rlv-irr-setup").disabled = false;
    $("btn-solve-rlv-def").disabled = false;
  }
}

// ---------- 7B. GENERIC GOAL SEEK SOLVER (Preview -> Apply / Discard) ----------

async function runGoalSeekPreview(argVar = null, argMetric = null, argRawTgt = null) {
  if (!inExcel || busy) return;
  const variable = argVar || "land";
  const metric = argMetric || "margin";
  const rawTgt = Number.isFinite(Number(argRawTgt)) ? Number(argRawTgt) : NaN;
  if (!Number.isFinite(rawTgt)) { setStatus("Enter a valid numeric Goal Seek target.", "err"); return; }
  const target = metric === "profit" ? rawTgt * 1e6 : rawTgt / 100;

  busy = true;
  pendingGoalSeek = null;
  goalSeekPreviewText = "";
  setStatus("Running Goal Seek preview...");
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsF = ctx.workbook.worksheets.getItem("Funding");
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const reprot = await unprotectSheets(ctx, variable === "rev" ? ["Revenue"] : ["Costs"]);

      const srGs = getSumRows();
      const rMetric = metric === "margin" ? wsF.getRange("E19")
        : metric === "proj_irr" ? wsF.getRange("H4")
        : metric === "eq_irr" ? wsSum.getRange(srGs.eqIrr)
        : wsSum.getRange(srGs.profit);

      let origVals = null;
      let targetRng = null;
      if (variable === "land") {
        targetRng = wsC.getRange("C4");
      } else if (variable === "rev") {
        targetRng = wsR.getRange("G7:G56");
      } else {
        targetRng = wsC.getRange("G567:G866");
      }
      targetRng.load(["formulas", "values"]);
      await ctx.sync();
      origVals = targetRng.formulas.map((r) => [...r]);
      const baseNums = targetRng.values.map((r) => Number(r[0]));

      const applyFactor = async (x) => {
        if (variable === "land") {
          targetRng.values = [[x]];
        } else {
          const out = origVals.map((r, i) => {
            const v = baseNums[i];
            if (typeof r[0] === "string" && r[0].startsWith("=")) return [r[0]];
            return [Number.isFinite(v) && v !== 0 ? v * x : r[0]];
          });
          targetRng.formulas = out;
        }
        app.calculate(Excel.CalculationType.recalculate);
        rMetric.load("values");
        await ctx.sync();
        const m = Number(rMetric.values[0][0]);
        return Number.isFinite(m) ? m : NaN;
      };

      let x0 = variable === "land" ? (Number(baseNums[0]) || 1e6) : 1.0;
      let x1 = variable === "land" ? Math.max(0, x0 * 1.1 + 50000) : 1.05;
      let m0 = await applyFactor(x0);
      let m1 = await applyFactor(x1);
      for (let it = 0; it < 12; it++) {
        if (!Number.isFinite(m1) || Math.abs(m1 - target) < (metric === "profit" ? 10000 : 0.0005)) break;
        if (!Number.isFinite(m0) || Math.abs(m1 - m0) < 1e-7) break;
        let x2 = x1 - (m1 - target) * (x1 - x0) / (m1 - m0);
        if (variable === "land") x2 = Math.max(0, x2);
        else x2 = Math.max(0.2, Math.min(3.0, x2));
        x0 = x1; m0 = m1; x1 = x2;
        m1 = await applyFactor(x1);
      }

      // Restore original values until user clicks Apply
      targetRng.formulas = origVals;
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
      await reprotectSheets(ctx, reprot);

      const desc = variable === "land"
        ? `Land Price: ${fmtCurrency(baseNums[0] || 0)} -> ${fmtCurrency(x1)}`
        : variable === "rev"
        ? `Avg Lot Price scale: ${(x1 * 100).toFixed(1)}% (${x1 >= 1 ? "+" : ""}${((x1 - 1) * 100).toFixed(1)}%)`
        : `Civil Cost scale: ${(x1 * 100).toFixed(1)}% (${x1 >= 1 ? "+" : ""}${((x1 - 1) * 100).toFixed(1)}%)`;
      const ach = metric === "profit" ? fmtCurrency(m1) : `${(m1 * 100).toFixed(2)}%`;
      pendingGoalSeek = { variable, x1, baseNums, origVals };
      goalSeekPreviewText = `${desc}\nAchieves: ${ach} (target ${rawTgt}${metric === "profit" ? "M" : "%"})`;
      setStatus("Goal Seek preview ready. Click Apply or Discard.", "ok");
    });
  } catch (err) {
    setStatus(`Goal Seek failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyGoalSeekPending() {
  if (!pendingGoalSeek || !inExcel || busy) return;
  const { variable, x1, baseNums, origVals } = pendingGoalSeek;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const sheetName = variable === "rev" ? "Revenue" : "Costs";
      const ws = ctx.workbook.worksheets.getItem(sheetName);
      const addr = variable === "land" ? "C4" : variable === "rev" ? "G7:G56" : "G567:G866";
      const reprot = await unprotectSheets(ctx, [sheetName]);
      safeSuspend(ctx.workbook.application);
      if (variable === "land") {
        ws.getRange(addr).values = [[x1]];
      } else {
        ws.getRange(addr).formulas = origVals.map((r, i) => {
          const v = baseNums[i];
          if (typeof r[0] === "string" && r[0].startsWith("=")) return [r[0]];
          return [Number.isFinite(v) && v !== 0 ? v * x1 : r[0]];
        });
      }
      await ctx.sync();
      await reprotectSheets(ctx, reprot);
    });
    pendingGoalSeek = null;
    goalSeekPreviewText = "";
    setStatus("Goal Seek solution applied.", "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Apply failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

function discardGoalSeekPending() {
  pendingGoalSeek = null;
  goalSeekPreviewText = "";
  setStatus("Goal Seek preview discarded.");
}

// ---------- 8. CRITICAL PATH TIMING LINKS ----------

async function linkTimingFromCriticalPath(scope = "all") {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Linking timing formulas to Critical Path...");

  try {
    let costCnt = 0, revCnt = 0;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsCP = isV40 ? ctx.workbook.worksheets.getItem("Critical Path") : null;

      const rNStg = wsSet.getRange("H20").load("values");
      const rCpMode = wsCP ? wsCP.getRange("G17").load("values") : null;
      const rCpTypes = wsCP ? wsCP.getRange("F36:BC36").load("values") : null;
      const stgCol = getCostCols().stageCol;
      let blocks = [];
      if (scope === "all") {
        const secs = getCostSections(isV27InlineLand, selectedLandMode);
        blocks = [
          { key: "PROF", rStart: secs.prof.rStart, rEnd: secs.prof.rStart + 299 },
          { key: "CIVIL", rStart: secs.civil.rStart, rEnd: secs.civil.rStart + 299 },
          { key: "STAT", rStart: secs.stat.rStart, rEnd: secs.stat.rStart + 299 },
        ].map((b) => ({
          ...b,
          rgD: wsC.getRange(`D${b.rStart}:D${b.rEnd}`).load("values"),
          rgG: wsC.getRange(`G${b.rStart}:G${b.rEnd}`).load("values"),
          rgS: wsC.getRange(`${stgCol}${b.rStart}:${stgCol}${b.rEnd}`).load("values"),
          rgIK: wsC.getRange(`I${b.rStart}:K${b.rEnd}`).load("formulas"),
        }));
      }
      await ctx.sync();

      const nStages = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || 10));
      const isDetailedCp = rCpMode ? String(rCpMode.values[0][0] || "Basic") === "Detailed" : false;
      const isPrecinctStg = (stgIdx) => isV40 && isDetailedCp && stgIdx >= 1 && stgIdx <= 50 && String(rCpTypes.values[0][stgIdx - 1] || "Single") === "Precinct";
      safeSuspend(app);
      if (scope === "all") { try { wsC.protection.unprotect(); } catch (_) {} }
      try { wsR.protection.unprotect(); } catch (_) {}

      if (scope === "all") {
        for (const blk of blocks) {
          const outIK = blk.rgIK.formulas.map((r) => [r[0], r[1], r[2]]);
          let dirty = false;
          for (let i = 0; i < outIK.length; i++) {
            const rn = blk.rStart + i;
            const stg = Number(blk.rgS.values[i][0]);
            if (Number.isFinite(stg) && stg < 0) {
              if (String(outIK[i][0] || "").includes("INDEX(Prog_") || String(outIK[i][1] || "").includes("INDEX(Prog_")) {
                outIK[i] = ["", "", outIK[i][2]];
                dirty = true;
              }
              continue;
            }
            const hasContent = !isBlank(blk.rgD.values[i][0]) || !isBlank(blk.rgG.values[i][0]);
            if (!Number.isFinite(stg) || !hasContent) continue;

            if (stg >= 1) {
              const prec = isPrecinctStg(stg);
              if (blk.key === "PROF") outIK[i] = [`=IF($${stgCol}${rn}>0,N(INDEX(Prog_ProfStart,$${stgCol}${rn})),1)`, `=IF($${stgCol}${rn}>0,N(INDEX(Prog_ProfSpan,$${stgCol}${rn})),1)`, prec ? "M" : outIK[i][2]];
              else if (blk.key === "CIVIL") outIK[i] = [`=IF($${stgCol}${rn}>0,N(INDEX(Prog_CivStart,$${stgCol}${rn})),1)`, `=IF($${stgCol}${rn}>0,N(INDEX(Prog_CivSpan,$${stgCol}${rn})),1)`, prec ? "M" : outIK[i][2]];
              else outIK[i] = [`=IF($${stgCol}${rn}>0,N(INDEX(Prog_StatM,$${stgCol}${rn})),1)`, prec ? `=IF($${stgCol}${rn}>0,N(INDEX(Prog_CivSpan,$${stgCol}${rn})),1)` : 1, prec ? "A" : outIK[i][2]];
              dirty = true; costCnt++;
            } else if (stg === 0 && (blk.key === "PROF" || blk.key === "CIVIL")) {
              outIK[i] = blk.key === "PROF"
                ? ["=INDEX(Prog_ProfStart,1)", "=INDEX(Prog_ProfSpan,1)", outIK[i][2]]
                : ["=INDEX(Prog_CivStart,1)", "=INDEX(Prog_CivSpan,1)", outIK[i][2]];
              dirty = true; costCnt++;
            }
          }
          if (dirty) wsC.getRange(`I${blk.rStart}:K${blk.rEnd}`).formulas = outIK;
        }
      }

      const revJ = [], revL = [];
      const rlCp = getRevLayout();
      for (let s = 1; s <= nStages; s++) {
        const rn = 6 + s;
        revJ.push([`=N(INDEX(Prog_PreSale,$B${rn}))`]);
        revL.push([`=N(INDEX(Prog_Settle,$B${rn}))`]);
        if (isPrecinctStg(s)) {
          wsR.getRange(`${rlCp.spanCol}${rn}`).formulas = [[`=N(INDEX(Prog_CivSpan,$B${rn}))`]];
          wsR.getRange(`${rlCp.m1Col}${rn}`).values = [[""]];
          if (rlCp.freqCol) wsR.getRange(`${rlCp.freqCol}${rn}`).values = [["A"]];
        }
        revCnt++;
      }
      wsR.getRange(`${rlCp.presaleCol}7:${rlCp.presaleCol}${6 + nStages}`).formulas = revJ;
      wsR.getRange(`${rlCp.settleCol}7:${rlCp.settleCol}${6 + nStages}`).formulas = revL;

      if (scope === "all") { try { wsC.protection.protect(protectOptsFor("Costs")); } catch (_) {} }
      try { wsR.protection.protect(protectOptsFor("Revenue")); } catch (_) {}
      await ctx.sync();
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();
    });

    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(scope === "revenue" ? `Linked ${revCnt} Revenue stages in ${sec}s` : `Linked ${costCnt} cost rows & ${revCnt} Revenue stages in ${sec}s`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Critical Path link failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function clearSheetAutoFilter(sheetName) {
  if (!inExcel || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const ws = ctx.workbook.worksheets.getItem(sheetName);
      const prot = await unprotectSheets(ctx, [sheetName]);
      safeSuspendScreenOnly(app);
      ws.autoFilter.load("enabled");
      await ctx.sync();
      if (ws.autoFilter.enabled) ws.autoFilter.clearCriteria();
      else ws.autoFilter.apply(ws.getRange("B7:P5007"));
      if (sheetName === "Actuals") {
        ws.getRange("C6").values = [[""]];
        ws.getRange("E6").values = [[""]];
        ws.getRange("G6").values = [[""]];
        ws.getRange("8:5007").rowHidden = false;
      }
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    setStatus(`All ${sheetName} filters cleared.`, "ok");
  } catch (err) {
    setStatus(`Filter reset failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 9. WORKBOOK READER, SAVE-AS EXPORT & PRE-IMPORT DIFF / IMPORT ----------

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
  const rProbeT121 = wsC.getRange("T121").load("formulas");
  const rProbeW62 = wsC.getRange("W62").load("formulas");
  const rProbeX62 = wsC.getRange("X62").load("formulas");
  const rProbeY62 = wsC.getRange("Y62").load("formulas");
  const rProbeY251 = wsC.getRange("Y251").load("formulas");
  const rProbeG67 = wsC.getRange("G67").load("values");
  const rProbeG256 = wsC.getRange("G256").load("values");
  const rProbeJ3 = wsC.getRange("J3").load("values");
  const rProbeL3 = wsC.getRange("L3").load("values");
  const rProbeJ125 = wsC.getRange("J125").load("values");
  const rProbeL4 = wsSet.getRange("L4").load("values");
  const rProbeV1 = wsC.getRange("V1").load("values");
  const rProbeLoB5 = wsLo.getRange("B5").load("formulas");
  await ctx.sync();
  const dealLotsMax = String(rProbeLoB5.formulas[0][0] || "").includes("5009") ? 5000 : 1500;
  const tv = parseTemplateVersion(rProbeV1.values[0][0]);

  const g256Val = String(rProbeG256.values[0][0] || "").trim();
  const j3Val = String(rProbeJ3.values[0][0] || "").trim();
  const l3Num = Number(rProbeL3.values[0][0]);
  const v27 = (g256Val === "Ex GST" || g256Val === "Inc GST") && String(rProbeY251.formulas[0][0] || "").toUpperCase().includes("MATCH(C251") && (j3Val === "Simple" || j3Val === "Complex") && Number.isFinite(l3Num) && l3Num >= 1;
  const v47 = v27 && tv >= 47;
  const v46 = v27 && tv >= 46;
  const v45 = v27 && tv >= 45;
  const v44 = v27 && tv >= 44;
  const v43 = v27 && tv >= 43;
  const v40 = v27 && tv >= 40;
  const v39 = v27 && tv >= 39;
  const v36 = v27 && tv >= 36;
  const v35 = v27 && tv >= 35;
  const v34 = v27 && tv >= 34;
  const v33 = v27 && tv >= 33;
  const v32 = v27 && tv >= 32;
  const v31 = v27 && tv >= 31;
  const v24 = v27 || ["Ex GST", "Inc GST"].includes(String(rProbeG67.values[0][0] || "").trim());
  const cc = getCostCols(v24, v27, v44, v45);
  const lay = getCostLayout(v27);
  const secs = getCostSections(v27, "Simple", false);
  const f121 = String((v24 ? rProbeT121 : rProbe).formulas[0][0] || "");
  const decoupled = v27 || (f121.includes("$C$69") && !f121.includes("$C$68"));
  const escL4Val = String(rProbeL4.values[0][0] || "").trim();
  const protoA = escL4Val === "Simple" || escL4Val === "Complex";
  const v25 = v27 || (v24 && String(rProbeY62.formulas[0][0] || "").toUpperCase().includes("MATCH(C62"));
  const v26 = v27 || (v25 && (j3Val === "Simple" || j3Val === "Complex"));
  const contProbe = v27 ? rProbeY251 : v25 ? rProbeY62 : v24 ? rProbeX62 : rProbeW62;
  const contOnCosts = v27 || String(contProbe.formulas[0][0] || "").toUpperCase().includes("MATCH(C62");
  isV19Decoupled = decoupled;
  isV23ProtoA = protoA;
  isV23ContOnCosts = contOnCosts;
  isV24CostGST = v24;
  isV25MarginCol = v25;
  isV26MultiLand = v26;
  isV27InlineLand = v27;

  const sSetupCD = wsSet.getRange("C5:D58").load("formulas");
  const sSetupEscSmp = wsSet.getRange("J5:L6").load("formulas");
  const sSetupEscMat = wsSet.getRange(v35 ? "H9:Q14" : "H9:AA14").load("values");
  const sSetupNStg = wsSet.getRange("H20").load("values");
  const sSetupStg = wsSet.getRange("H22:M71").load(["formulas", "values"]);
  const sActM = wsCR.getRange("D5").load("formulas");
  const cContSettings = wsC.getRange(`${lay.contMethCell}:F${lay.contMethCell.slice(1)}`).load("formulas");
  const cCommSettings = wsC.getRange(lay.commRange).load("formulas");
  const cContV43 = v43 ? wsC.getRange("AA251:AF251").load("values") : null;
  const cCommPreV43 = v43 ? wsC.getRange("AA1180:AA1181").load("values") : null;

  const cPrice = wsC.getRange(lay.priceCell).load("formulas");
  const cSelCells = [
    wsC.getRange(lay.landGCell), wsC.getRange(lay.acqGCell),
    wsC.getRange(secs.prof.gCell), wsC.getRange(secs.prof.rCell),
    wsC.getRange(secs.civil.gCell), wsC.getRange(secs.civil.rCell),
    wsC.getRange(secs.stat.gCell), wsC.getRange(secs.stat.rCell),
    wsC.getRange(secs.mkt.gCell), wsC.getRange(secs.hold.gCell),
    wsC.getRange(secs.bond.gCell), wsC.getRange(secs.bond.rCell),
  ];
  cSelCells.forEach((r) => r.load("values"));
  const cGstBasis = {};
  if (v24) {
    for (const k of GST_CATEGORY_KEYS) {
      if (k === "land" && !v26) continue;
      cGstBasis[k] = wsC.getRange(secs[k].gstBasisCell).load("values");
    }
  }
  const wsLP = (v26 && !v27) ? ctx.workbook.worksheets.getItem("Land Parcels") : null;
  const rLpHead = wsLP ? wsLP.getRange("C4:I4").load("values") : null;
  const rLpRows = wsLP ? wsLP.getRange("C8:P17").load("formulas") : null;
  const rV27ParcelCtrl = v27 ? [wsC.getRange("C34").load("values"), wsC.getRange("C149").load("values"), wsC.getRange("B35:N122").load("formulas"), wsC.getRange(`B150:${cc.acqEndCol}245`).load("formulas")] : null;
  const rRevStgP = v26 ? wsR.getRange(`${getRevLayout(v31, v27, v39).parcelCol}7:${getRevLayout(v31, v27, v39).parcelCol}56`).load("values") : null;
  const rRevSupP = v26 ? wsR.getRange(`${getRevLayout(v31, v27, v39).parcelCol}62:${getRevLayout(v31, v27, v39).parcelCol}111`).load("values") : null;

  const cLand = wsC.getRange(lay.landTranchesRange).load("formulas");
  const cAcq = wsC.getRange(`B${lay.acqStart}:${cc.acqEndCol}${lay.acqStart + 19}`).load("formulas");
  const cCont = wsC.getRange(`I${lay.contAmtCell.slice(1)}:${cc.contEndCol}${lay.contAmtCell.slice(1)}`).load("formulas");
  const cContMan = wsC.getRange(lay.contManCell).load("formulas");
  const cProf = wsC.getRange(`B${lay.profStart}:${cc.rowEndCol}${lay.profStart + 299}`).load("formulas");
  const cCiv = wsC.getRange(`B${lay.civilStart}:${cc.rowEndCol}${lay.civilStart + 299}`).load("formulas");
  const cStat = wsC.getRange(`B${lay.statStart}:${cc.rowEndCol}${lay.statStart + 299}`).load("formulas");
  const cMkt = wsC.getRange(`B${lay.mktStart}:${cc.rowEndCol}${lay.mktStart + 27}`).load("formulas");
  const cHoldOvr = wsC.getRange(lay.holdOvrRange).load("formulas");
  const cHoldFreqs = v31 ? wsC.getRange("K1216:K1219").load("values") : null;
  const cHold = wsC.getRange(`B${lay.holdStart}:${cc.rowEndCol}${lay.holdStart + 25}`).load("formulas");
  const cBond = wsC.getRange(`B${lay.bondStart}:${cc.rowEndCol}${lay.bondStart + 299}`).load("formulas");
  const cCustRead = v44 ? getCustBases(v45).map((b) => [
    wsC.getRange(`D${b}`).load("values"),
    wsC.getRange(`C${b + 1}`).load("values"),
    wsC.getRange(`G${b}`).load("values"),
    wsC.getRange(v45 ? `B${b + 4}:W${b + 63}` : `B${b + 3}:W${b + 42}`).load("formulas"),
    v45 ? wsC.getRange(`C${b + 2}`).load("values") : null,
  ]) : null;

  const rl = getRevLayout(v31, v27, v39);
  const rRevStg = wsR.getRange(rl.stgRange).load(["formulas", "values"]);
  const rTieC4 = wsR.getRange("C4").load("values");
  const rTieD4 = wsR.getRange("D4").load("values");
  const rNSup = wsR.getRange("F60").load("values");
  const rRevSup = wsR.getRange(rl.supRange).load("formulas");
  const wsJVRead = v39 ? ctx.workbook.worksheets.getItemOrNullObject("JV Waterfall") : null;
  const rJvCfg = wsJVRead ? wsJVRead.getRange("D5:G17").load("formulas") : null;

  const rCPAssump = wsCP.getRange(v34 ? "G5:G17" : "G5:G14").load("formulas");
  const rCPModes = v34 ? wsCP.getRange("K6:K15").load("values") : null;
  const rCPSalesYr = v34 ? wsCP.getRange("F23:Y23").load("formulas") : null;
  const rCPMatrix = v34 ? wsCP.getRange(v40 ? "F27:BC36" : "F27:BC35").load("formulas") : null;
  const rCPAlign = v34 ? wsCP.getRange("M105:M154").load("values") : null;
  const rCPOvr = v34 ? null : wsCP.getRange("F19:G68").load("formulas");

  const lcRead = getLoanCtrl(v46);
  const rLnHead = wsL.getRange("D4:D6").load("formulas");
  const rLnV46Head = v46 ? wsL.getRange("AA4:AJ4").load("values") : null;
  const rLnBaseD9 = v46 ? wsL.getRange("D9").load("formulas") : null;
  const rLnBase = wsL.getRange("K9:IP9").load("formulas");
  const rLnTop = wsL.getRange("C14:S33").load("formulas");
  const rLnBot = wsL.getRange("D39:R58").load("formulas");
  const rLnUseOvr = wsL.getRange("D174").load("formulas");
  const rLnFinOvr = wsL.getRange("D177:E416").load("formulas");

  const rLots = wsLo.getRange(`B10:K${9 + dealLotsMax}`).load("values");
  const rAct = wsA.getRange("C8:I5007").load("values");

  await ctx.sync();

  const clean = (v) => (isBlank(v) ? null : v);
  const getCD = (rn, colIdx = 0) => clean(sSetupCD.formulas[rn - 5][colIdx]);
  const nStages = Number(sSetupNStg.values[0][0]) || 10;
  const nSuper = Number(rNSup.values[0][0]) || 0;
  const nLoans = v46 && rLnV46Head ? (Number(rLnV46Head.values[0][8]) || 0) : (Number(rLnHead.formulas[0][0]) || 0);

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
    if (!isBlank(mFormula) && !(typeof mFormula === "string" && mFormula.startsWith("="))) item.nda = mFormula;
    stagesSetup.push(item);
  }

  const fundIdx = v24 ? 16 : 15;
  const stdNotesIdx = v24 ? 21 : 20;
  const acqNotesIdx = v44 ? 21 : v24 ? 16 : 15;
  const contNotesIdx = v44 ? 14 : v24 ? 9 : 8;
  const glColIdx = v44 ? 1 : 0;

  const readSingleRow = (row, rn, idx, hasFund, notesIdx, defaultGst) => {
    const item = { idx };
    const pairs = [
      ["gl", glColIdx], ["desc", 2], ["qty_basis", 3], ["qty", 4],
      ["amt", 5], ["start_m", 7], ["span", 8], ["scurve", 9], ["esc", 10]
    ];
    if (hasFund) pairs.push(["fund_stg", fundIdx]);
    if (notesIdx !== null) pairs.push(["notes", notesIdx]);
    let any = false;
    for (const [k, ci] of pairs) {
      const v = normRowFormula(row[ci], rn);
      if (!isBlank(v)) { item[k] = v; any = true; }
    }
    if (any && v24) item.gst = normGstFlag(row[11], defaultGst);
    return any ? item : null;
  };

  const readMultiCostRows = (mat, rStart, gCnt, rCnt, defaultGst) => {
    const out = [];
    for (let i = 0; i < gCnt; i++) {
      const item = readSingleRow(mat[i], rStart + i, i + 1, true, stdNotesIdx, defaultGst);
      if (item) out.push(item);
    }
    const stageCount = Math.min(250, nStages * rCnt);
    const stageOffset = decoupled ? 50 : gCnt;
    for (let j = 0; j < stageCount; j++) {
      const matIdx = stageOffset + j;
      if (matIdx >= mat.length) break;
      const item = readSingleRow(mat[matIdx], rStart + matIdx, gCnt + j + 1, true, stdNotesIdx, defaultGst);
      if (item) out.push(item);
    }
    return out;
  };

  const readSimpleCostRows = (mat, rStart, count, hasFund, notesIdx, defaultGst) => {
    const out = [];
    for (let i = 0; i < Math.min(count, mat.length); i++) {
      const item = readSingleRow(mat[i], rStart + i, i + 1, hasFund, notesIdx, defaultGst);
      if (item) out.push(item);
    }
    return out;
  };

  const landTranches = [];
  for (let i = 0; i < sel.land; i++) {
    const row = cLand.formulas[i];
    const t = { idx: i + 1 };
    for (const [k, ci] of [["gl", glColIdx], ["desc", 2], ["type", 3], ["pct", 4], ["amt", 5], ["month", 6]]) {
      if (!isBlank(row[ci])) t[k] = row[ci];
    }
    landTranches.push(t);
  }
  const lbRow = cLand.formulas[20];

  const revTied = String((contOnCosts ? rTieC4.values[0][0] : rTieD4.values[0][0]) || "").trim().toUpperCase() === "TIED TO LOTS";
  const revStages = [];
  for (let i = 0; i < nStages; i++) {
    const rn = 7 + i;
    const rowF = rRevStg.formulas[i], rowV = rRevStg.values[i];
    const st = { idx: i + 1 };
    if (!isBlank(rowV[0])) st.lots = rowV[0];
    if (revTied) {
      if (!isBlank(rowV[1])) st.avg_size = rowV[1];
      if (!isBlank(rowV[2])) st.avg_price = rowV[2];
    } else {
      const vs = normRowFormula(rowF[1], rn); if (!isBlank(vs)) st.avg_size = vs;
      const vp = normRowFormula(rowF[2], rn); if (!isBlank(vp)) st.avg_price = vp;
    }
    if (v39) {
      const rb = normRowFormula(rowF[3], rn);
      if (!isBlank(rb)) st.rebate = rb;
      for (const [k, ci] of [
        ["presale_m", 6], ["settle_m", 8], ["settle_span", 9], ["m1_settle_pct", 11],
        ["esc", 13], ["gl", 15]
      ]) {
        const v = normRowFormula(rowF[ci], rn);
        if (!isBlank(v)) st[k] = v;
      }
      st.settle_freq = String(rowV[12] || "M").trim().toUpperCase() || "M";
    } else {
      for (const [k, ci] of [
        ["presale_m", 5], ["settle_m", 7], ["settle_span", 8], ["m1_settle_pct", 10],
        ["esc", v31 ? 12 : 11], ["gl", v31 ? 14 : 13]
      ]) {
        const v = normRowFormula(rowF[ci], rn);
        if (!isBlank(v)) st[k] = v;
      }
      if (v31) {
        st.settle_freq = String(rowV[11] || "M").trim().toUpperCase() || "M";
      }
    }
    if (v26 && rRevStgP) {
      const pp = clean(rRevStgP.values[i][0]);
      if (pp !== null) st.parent_parcel = pp;
    }
    revStages.push(st);
  }

  const revSuperlots = [];
  for (let i = 0; i < nSuper; i++) {
    const rn = 62 + i;
    const row = rRevSup.formulas[i];
    const sl = { idx: i + 1 };
    if (v39) {
      for (const [k, ci] of [
        ["name", 0], ["area_ha", 2], ["price_ex_gst", 4], ["rebate", 5], ["presale_m", 8],
        ["settle_m", 10], ["settle_span", 11], ["m1_settle_pct", 13],
        ["esc", 15], ["gl", 17]
      ]) {
        const v = normRowFormula(row[ci], rn);
        if (!isBlank(v)) sl[k] = v;
      }
      sl.settle_freq = String(row[14] || "M").trim().toUpperCase() || "M";
    } else {
      for (const [k, ci] of [
        ["name", 0], ["area_ha", 2], ["price_ex_gst", 4], ["presale_m", 7],
        ["settle_m", 9], ["settle_span", 10], ["m1_settle_pct", 12],
        ["esc", v31 ? 14 : 13], ["gl", v31 ? 16 : 15]
      ]) {
        const v = normRowFormula(row[ci], rn);
        if (!isBlank(v)) sl[k] = v;
      }
      if (v31) {
        sl.settle_freq = String(row[13] || "M").trim().toUpperCase() || "M";
      }
    }
    if (v26 && rRevSupP) {
      const pp = clean(rRevSupP.values[i][0]);
      if (pp !== null) sl.parent_parcel = pp;
    }
    revSuperlots.push(sl);
  }

  const cpAssump = {};
  for (const [k, ri] of [
    ["presale_m", 0], ["sales_rate", 1], ["presale_pct", 2], ["const_m", 3],
    ["da_m", 4], ["cs_m", 5], ["prof_pct", 7], ["stat_m_prior", 8], ["buf_m", 9]
  ]) if (!isBlank(rCPAssump.formulas[ri][0])) cpAssump[k] = rCPAssump.formulas[ri][0];
  if (v34) {
    cpAssump.qps_link = String(rCPAssump.formulas[10][0] || "N").trim().toUpperCase() || "N";
    if (!isBlank(rCPAssump.formulas[11][0])) cpAssump.qps_lead_m = rCPAssump.formulas[11][0];
    cpAssump.mode = String(rCPAssump.formulas[12][0] || "Basic").trim() || "Basic";
    cpAssump.sales_rate_mode = String(rCPModes.values[0][0] || "Global").trim() || "Global";
    cpAssump.qps_lead_mode = String(rCPModes.values[9][0] || "Auto").trim() || "Auto";
  }

  const cpOvrs = [];
  let cpSalesByYear = [];
  const cpStageMatrix = [];
  const cpQpsAligned = [];
  if (v34) {
    cpSalesByYear = rCPSalesYr.formulas[0].map((v) => String(v || "").toUpperCase() === "=PROG_RATE" ? null : v);
    const matKeys = ["sales_rate", "presale_pct", "da_m", "buf_m", "const_m", "cs_m", "prof_pct", "stat_m_prior", "qps_lead_m"];
    const matDefs = ["=PROG_RATE", "=PROG_PCT", "=PROG_DA", "=PROG_BUF", "=PROG_CT", "=PROG_CS", "=PROG_PF", "=PROG_SF", "=PROG_QPSLEAD"];
    for (let i = 0; i < nStages; i++) {
      const entry = { idx: i + 1 };
      let any = false;
      for (let ri = 0; ri < matKeys.length; ri++) {
        const fv = rCPMatrix.formulas[ri][i];
        if (!isBlank(fv) && String(fv).trim().toUpperCase() !== matDefs[ri]) {
          entry[matKeys[ri]] = fv;
          any = true;
        }
      }
      if (v40) {
        const stVal = String(rCPMatrix.formulas[9]?.[i] || "Single").trim();
        if (stVal && stVal !== "Single") { entry.stage_type = stVal; any = true; }
      }
      if (any) cpStageMatrix.push(entry);
      const al = rCPAlign.values[i][0];
      if (al !== "" && al !== null && al !== undefined && Number.isFinite(Number(al))) {
        cpQpsAligned.push({ idx: i + 1, lead_m: Number(al) });
      }
    }
  } else {
    for (let i = 0; i < nStages; i++) {
      const da = rCPOvr.formulas[i][0], co = rCPOvr.formulas[i][1];
      if (!isBlank(da) || !isBlank(co)) {
        const o = { idx: i + 1 };
        if (!isBlank(da)) o.da_ovr = da;
        if (!isBlank(co)) o.const_ovr = co;
        cpOvrs.push(o);
      }
    }
  }

  const baseRateOvrs = {};
  for (let m = 0; m < 240; m++) {
    const v = rLnBase.formulas[0][m];
    const up = String(v || "").trim().toUpperCase();
    if (!isBlank(v) && up !== lcRead.baseRef && up !== "=$D$6" && up !== "=$D$9") baseRateOvrs[String(m + 1)] = v;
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
    if (!isBlank(iv) || !isBlank(fv)) finOvrs.push({ month: m + 1, interest: isBlank(iv) ? 0 : iv, fees: isBlank(fv) ? 0 : fv });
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

  let landParcelsObj = null;
  if (v27 && rV27ParcelCtrl) {
    const nP = Math.max(1, Math.min(8, l3Num || 2));
    const nTrC = Math.max(1, Math.min(5, Number(rV27ParcelCtrl[0].values[0][0]) || 2));
    const nAcqC = Math.max(2, Math.min(8, Number(rV27ParcelCtrl[1].values[0][0]) || 4));
    const aggD = String(rProbeJ125.values[0][0] || "N").trim().toUpperCase() === "Y" ? "Y" : "N";
    const lpF = rV27ParcelCtrl[2].formulas;
    const acqF = rV27ParcelCtrl[3].formulas;
    const parcels = [];
    for (let p = 0; p < nP; p++) {
      const bi = p * 11;
      const ai = p * 12;
      const hdr = lpF[bi];
      const px = lpF[bi + 1];
      const trs = [];
      for (let t = 0; t < nTrC; t++) {
        const tr = lpF[bi + 3 + t];
        trs.push({ idx: t + 1, gl: clean(tr[glColIdx]), desc: clean(tr[2]), type: clean(tr[3]), pct: clean(tr[4]), amt: clean(tr[5]), month: clean(tr[6]) });
      }
      const acqRows = [];
      for (let k = 0; k < Math.max(0, nAcqC - 2); k++) {
        const ar = acqF[ai + 4 + k];
        acqRows.push({
          idx: k + 1, gl: clean(ar[glColIdx]), desc: clean(ar[2]), qty_basis: clean(ar[3]), qty: clean(ar[4]), amt: clean(ar[5]),
          start_m: clean(ar[7]), span: clean(ar[8]), scurve: clean(ar[9]), esc: clean(ar[10]), gst: normGstFlag(ar[11], "Y"), notes: clean(ar[acqNotesIdx]),
        });
      }
      parcels.push({
        idx: p + 1,
        name: clean(hdr[1]) || `Parcel ${p + 1}`,
        gst_treatment: clean(hdr[2]) || "Taxable Supply (Full GST)",
        gst_basis: normGstBasis(hdr[4]),
        ms_override: clean(hdr[6]),
        price: clean(px[1]),
        tranches: trs,
        settlement_month: clean(lpF[bi + 8][6]),
        duty_month: clean(acqF[ai + 2][7]),
        duty_override: clean(acqF[ai + 3][5]),
        duty_notes: clean(acqF[ai + 3][acqNotesIdx]),
        acq_rows: acqRows,
      });
    }
    landParcelsObj = { num_parcels: nP, tranches_per_parcel: nTrC, acq_rows_per_parcel: nAcqC, aggregate_duty: aggD, parcels };
  } else if (v26 && rLpHead && rLpRows) {
    const nP = Math.max(1, Math.min(10, Number(rLpHead.values[0][0]) || 2));
    const aggD = String(rLpHead.values[0][6] || "N").trim().toUpperCase() === "Y" ? "Y" : "N";
    const parcels = [];
    for (let i = 0; i < nP; i++) {
      const pr = rLpRows.formulas[i];
      parcels.push({
        idx: i + 1,
        name: clean(pr[0]) || `Parcel ${i + 1}`,
        gst_treatment: clean(pr[1]) || "Taxable Supply (Full GST)",
        price: clean(pr[2]),
        ms_override: clean(pr[6]),
        dep_pct: clean(pr[7]),
        dep_m: clean(pr[8]),
        settle_m: clean(pr[9]),
        notes: clean(pr[13]),
      });
    }
    landParcelsObj = { num_parcels: nP, aggregate_duty: aggD, parcels };
  }

  const jvObj = (wsJVRead && !wsJVRead.isNullObject && rJvCfg) ? (() => {
    const jf = rJvCfg.formulas;
    const numOrNull = (v) => (typeof v === "number" && Number.isFinite(v)) ? v : null;
    return {
      mode: String(jf[0][0] || "Equity Waterfall").trim() === "Landowner PDA" ? "Landowner PDA" : "Equity Waterfall",
      party_a_name: clean(jf[1][0]) || "Capital Partner (LP)",
      party_b_name: clean(jf[1][3]) || "Developer (GP)",
      party_a_split: numOrNull(jf[2][0]) ?? 0.8,
      dm_fee_basis: clean(jf[3][0]) || "None",
      dm_fee_rate: numOrNull(jf[3][3]) ?? 0,
      tier1_hurdle: numOrNull(jf[6][0]) ?? 0.12,
      tier2_hurdle: numOrNull(jf[7][0]) ?? 0.2,
      tier2_party_a_pct: numOrNull(jf[7][2]) ?? 0.7,
      tier3_party_a_pct: numOrNull(jf[8][2]) ?? 0.5,
      pda_land_credit: numOrNull(jf[10][0]),
      pda_priority_floor: numOrNull(jf[11][0]),
      pda_residual_a_pct: numOrNull(jf[12][0]) ?? 0.5,
    };
  })() : null;

  const suLay = getSetupLayout(v32, contOnCosts, protoA);
  return {
    meta: {
      schema_version: v47 ? "1.15" : v46 ? "1.14" : v45 ? "1.13" : v44 ? "1.12" : v43 ? "1.11" : v40 ? "1.10" : v39 ? "1.9" : v35 ? "1.8" : v34 ? "1.7" : v33 ? "1.6" : v32 ? "1.5" : v31 ? "1.4" : v27 ? "1.3" : v26 ? "1.2" : v24 ? "1.1" : "1.0",
      exported_at: new Date().toISOString().slice(0, 19),
      source_workbook: wbProps.name || "Workbook.xlsx",
    },
    setup: {
      project_name: getCD(5), project_ref: getCD(6), state: getCD(7), address: getCD(8),
      project_type: getCD(9), option: getCD(10), status: getCD(11), prepared_by: getCD(12),
      start_date: excelSerialToIso(getCD(13)), site_area_ha: getCD(14), nda_ha: getCD(15),
      target_margin: getCD(16), horizon_months: getCD(17),
      project_mode: protoA ? getCD(18) : getCD(20),
      ...(v32 ? { lga: getCD(19) } : {}),
      num_stages: nStages, actuals_to_month: clean(sActM.formulas[0][0]),
      escalation_mode: protoA ? escL4Val : "Simple",
      cost_esc_rate: protoA ? clean(sSetupEscSmp.formulas[0][0]) : getCD(25),
      cost_esc_start_m: protoA ? clean(sSetupEscSmp.formulas[0][2]) : getCD(26),
      rev_esc_rate: protoA ? clean(sSetupEscSmp.formulas[1][0]) : getCD(27),
      rev_esc_start_m: protoA ? clean(sSetupEscSmp.formulas[1][2]) : getCD(28),
      ...(protoA ? {
        escalation_matrix: {
          resi_rev: sSetupEscMat.values[0].map((x) => (Number.isFinite(Number(x)) ? Number(x) : 0)),
          superlot_rev: sSetupEscMat.values[1].map((x) => (Number.isFinite(Number(x)) ? Number(x) : 0)),
          prof: sSetupEscMat.values[2].map((x) => (Number.isFinite(Number(x)) ? Number(x) : 0)),
          civil: sSetupEscMat.values[3].map((x) => (Number.isFinite(Number(x)) ? Number(x) : 0)),
          stat: sSetupEscMat.values[4].map((x) => (Number.isFinite(Number(x)) ? Number(x) : 0)),
          other: sSetupEscMat.values[5].map((x) => (Number.isFinite(Number(x)) ? Number(x) : 0)),
        },
      } : {}),
      gst_treatment: getCD(suLay.gstTreat),
      ms_val_override: getCD(suLay.msOvr),
      gst_lag_months: getCD(suLay.gstLag),
      cont_method: contOnCosts ? clean(cContSettings.formulas[0][0]) : (protoA ? getCD(26) : getCD(38)),
      cont_rate: contOnCosts ? clean(cContSettings.formulas[0][3]) : (protoA ? getCD(27) : getCD(39)),
      resi_comm_at: contOnCosts ? clean(cCommSettings.formulas[0][0]) : (protoA ? getCD(29, 0) : getCD(42, 0)),
      resi_comm_rate: contOnCosts ? clean(cCommSettings.formulas[0][1]) : (protoA ? getCD(29, 1) : getCD(42, 1)),
      super_comm_at: contOnCosts ? clean(cCommSettings.formulas[1][0]) : (protoA ? getCD(30, 0) : getCD(43, 0)),
      super_comm_rate: contOnCosts ? clean(cCommSettings.formulas[1][1]) : (protoA ? getCD(30, 1) : getCD(43, 1)),
      lt_val_override: getCD(suLay.ltOvr),
      wa_mrit: getCD(suLay.waMrit),
      cr_val_override: getCD(suLay.crOvr),
      cr_rate: getCD(suLay.crRate),
      ...(v43 ? {
        discount_rate: getCD(46),
        target_irr: getCD(47),
        rlv_irr_basis: getCD(48) || "Project IRR",
        project_number: getCD(49),
        prepared_for: getCD(50),
        developer: getCD(51),
        land_owner: getCD(52),
      } : {}),
      stages: stagesSetup,
    },
    costs: {
      land_price_inc_gst: clean(cPrice.formulas[0][0]),
      ...(v26 ? { land_mode: j3Val || "Simple", land_parcels: landParcelsObj } : {}),
      selectors: sel,
      ...(v24 ? {
        gst_basis: Object.fromEntries(
          GST_CATEGORY_KEYS.filter((k) => k !== "land" || v26).map((k) => [k, normGstBasis(cGstBasis[k].values[0][0])])
        ),
      } : {}),
      land_tranches: landTranches,
      land_balance: { gl: clean(lbRow[glColIdx]), desc: clean(lbRow[2]), month: clean(lbRow[6]) },
      acq_duty: {
        calc_start_m: clean(cAcq.formulas[0][7]),
        override_amt: clean(cAcq.formulas[1][5]),
        override_start_m: clean(cAcq.formulas[1][7]),
        override_notes: clean(cAcq.formulas[1][acqNotesIdx]),
      },
      acq_rows: readSimpleCostRows(cAcq.formulas.slice(2), lay.acqRowsStart, Math.max(0, sel.acq - 2), false, acqNotesIdx, "Y"),
      contingency: {
        manual_override: clean(cContMan.formulas[0][0]),
        start_m: clean(cCont.formulas[0][0]), span: clean(cCont.formulas[0][1]),
        scurve: clean(cCont.formulas[0][2]), esc: clean(cCont.formulas[0][3]), notes: clean(cCont.formulas[0][contNotesIdx]),
        ...(v43 && cContV43 ? {
          custom_cats: {
            prof: String(cContV43.values[0][0] || "Y").toUpperCase() === "Y",
            civ:  String(cContV43.values[0][1] || "Y").toUpperCase() === "Y",
            stat: String(cContV43.values[0][2] || "Y").toUpperCase() === "Y",
            mkt:  String(cContV43.values[0][3] || "N").toUpperCase() === "Y",
            hold: String(cContV43.values[0][4] || "N").toUpperCase() === "Y",
          },
          civil_rate: Number(cContV43.values[0][5]) || 0,
        } : {}),
      },
      ...(v43 && cCommPreV43 ? {
        resi_comm_pre_pct: Number(cCommPreV43.values[0][0]) ?? 0.5,
        super_comm_pre_pct: Number(cCommPreV43.values[1][0]) ?? 0.5,
      } : {}),
      prof_rows: readMultiCostRows(cProf.formulas, lay.profStart, sel.prof_g, sel.prof_r, "Y"),
      civil_rows: readMultiCostRows(cCiv.formulas, lay.civilStart, sel.civil_g, sel.civil_r, "Y"),
      stat_rows: readMultiCostRows(cStat.formulas, lay.statStart, sel.stat_g, sel.stat_r, "N"),
      mkt_rows: readSimpleCostRows(cMkt.formulas, lay.mktStart, Math.max(0, sel.mkt - 2), true, stdNotesIdx, "Y"),
      hold_overrides: { lt_override: clean(cHoldOvr.formulas[0][0]), cr_override: clean(cHoldOvr.formulas[2][0]) },
      ...(v31 && cHoldFreqs ? {
        hold_freqs: {
          lt_calc: String(cHoldFreqs.values[0][0] || "A").trim().toUpperCase() || "A",
          lt_ovr: String(cHoldFreqs.values[1][0] || "A").trim().toUpperCase() || "A",
          cr_calc: String(cHoldFreqs.values[2][0] || "Q").trim().toUpperCase() || "Q",
          cr_ovr: String(cHoldFreqs.values[3][0] || "Q").trim().toUpperCase() || "Q",
        },
      } : {}),
      hold_rows: readSimpleCostRows(cHold.formulas, lay.holdStart, Math.max(0, sel.hold - 4), true, stdNotesIdx, "Y"),
      bond_rows: readMultiCostRows(cBond.formulas, lay.bondStart, sel.bond_g, sel.bond_r, "N"),
      ...(v44 && cCustRead ? {
        custom_sections: cCustRead.map((arr, i) => {
          const bases = getCustBases(v45);
          const gCnt = Math.max(0, Math.min(v45 ? 10 : 40, Number(arr[1].values[0][0]) || 0));
          const sCnt = v45 && arr[4] ? Math.max(0, Math.min(50, Number(arr[4].values[0][0]) || 0)) : 0;
          const rows = [];
          const mat = arr[3].formulas;
          for (let r = 0; r < gCnt; r++) {
            const it = readSingleRow(mat[r], bases[i] + (v45 ? 4 : 3) + r, r + 1, true, 21, "Y");
            if (it) { if (!v45) { const stgV = clean(mat[r][0]); if (stgV !== null) it.stage = stgV; } else { it.scope = "global"; } rows.push(it); }
          }
          if (v45 && sCnt > 0) {
            const lim = Math.min(50, sCnt * nStages);
            for (let r = 0; r < lim; r++) {
              const it = readSingleRow(mat[10 + r], bases[i] + 14 + r, r + 1, true, 21, "Y");
              if (it) { it.scope = "stage"; rows.push(it); }
            }
          }
          return {
            idx: i + 1,
            name: String(arr[0].values[0][0] || `Custom Section ${i + 1}`).trim(),
            rows_count: gCnt,
            ...(v45 ? { stage_rows_count: sCnt } : {}),
            gst_basis: normGstBasis(arr[2].values[0][0]),
            rows,
          };
        }).filter((cs) => cs.rows_count > 0 || (cs.stage_rows_count || 0) > 0 || cs.rows.length > 0),
      } : {}),
    },
    revenue: { tie_to_lots: revTied, stages: revStages, num_superlots: nSuper, superlots: revSuperlots },
    critical_path: v34
      ? { assumptions: cpAssump, sales_by_year: cpSalesByYear, stage_matrix: cpStageMatrix, qps_aligned_lead: cpQpsAligned, overrides: cpOvrs }
      : { assumptions: cpAssump, overrides: cpOvrs },
    loans: {
      num_loans: v46 && rLnV46Head ? (Number(rLnV46Head.values[0][8]) || 0) : nLoans,
      debt_preferred: v46 && rLnV46Head ? String(rLnV46Head.values[0][9] || "Y") : clean(rLnHead.formulas[1][0]),
      default_base_rate: v46 && rLnBaseD9 ? clean(rLnBaseD9.formulas[0][0]) : clean(rLnHead.formulas[2][0]),
      use_override: clean(rLnUseOvr.formulas[0][0]),
      ...(v46 && rLnV46Head ? {
        cost_scope: {
          prof: String(rLnV46Head.values[0][0] || "Y").toUpperCase() !== "N",
          civ:  String(rLnV46Head.values[0][1] || "Y").toUpperCase() !== "N",
          cont: String(rLnV46Head.values[0][2] || "Y").toUpperCase() !== "N",
          stat: String(rLnV46Head.values[0][3] || "Y").toUpperCase() !== "N",
          mkt:  String(rLnV46Head.values[0][4] || "Y").toUpperCase() !== "N",
          hold: String(rLnV46Head.values[0][5] || "Y").toUpperCase() !== "N",
          bond: String(rLnV46Head.values[0][6] || "Y").toUpperCase() !== "N",
          cust: String(rLnV46Head.values[0][7] || "Y").toUpperCase() !== "N",
        },
      } : {}),
      base_rate_overrides: baseRateOvrs, facilities, finance_overrides: finOvrs,
    },
    lots,
    actuals,
    ...(jvObj ? { jv: jvObj } : {}),
  };
}

// Export with native Windows Save-As file picker (location + filename), falling back to inline filename prompt
async function exportDealJSON() {
  if (!inExcel) { setStatus("Open inside Excel to export the active workbook.", "err"); return; }
  if (busy) return;
  busy = true;
  $("btn-top-export").disabled = true;
  setStatus("Reading deal inputs from workbook...");

  try {
    const deal = await Excel.run((ctx) => readWorkbookDeal(ctx));
    const jsonText = JSON.stringify(deal, null, 2);
    const suggestedName = `${sanitizeFileName(deal.setup.project_name)}_Deal.json`;
    const kb = (jsonText.length / 1024).toFixed(1);

    if (typeof window.showSaveFilePicker === "function") {
      try {
        const handle = await window.showSaveFilePicker({
          suggestedName,
          types: [{ description: "xFEASO Deal JSON", accept: { "application/json": [".json"] } }],
        });
        const writable = await handle.createWritable();
        await writable.write(jsonText);
        await writable.close();
        setStatus(`Saved ${handle.name} (${kb} KB · ${deal.setup.num_stages} stg · ${deal.lots.length} lots)`, "ok");
        return;
      } catch (pickerErr) {
        if (pickerErr && pickerErr.name === "AbortError") {
          setStatus("Export cancelled.");
          return;
        }
        // Host blocked showSaveFilePicker -> fall through to inline filename prompt
      }
    }

    pendingExportText = jsonText;
    $("in-export-name").value = suggestedName;
    $("export-fallback").classList.remove("hidden");
    setStatus(`Ready (${kb} KB) — enter filename and click Download JSON.`);
  } catch (err) {
    setStatus(`Export failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
    $("btn-top-export").disabled = false;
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

function estimateCostBlockTotal(deal, rowsKey, gKey, rKey, catKey = null) {
  const rows = (deal.costs && deal.costs[rowsKey]) || [];
  const sel = (deal.costs && deal.costs.selectors) || {};
  const gCnt = Number(sel[gKey]) || 0, rCnt = Number(sel[rKey]) || 0;
  const revStages = (deal.revenue && deal.revenue.stages) || [];
  const totLots = revStages.reduce((a, s) => a + (Number(s.lots) || 0), 0);
  const isInc = catKey && normGstBasis(deal.costs?.gst_basis?.[catKey]) === "Inc GST";
  const defGst = (catKey && getCostSections()[catKey]?.defaultGst) || "Y";

  let total = 0;
  for (const row of rows) {
    const amt = Number(row.amt);
    if (!Number.isFinite(amt)) continue;
    let qty = 1;
    if (String(row.qty_basis || "").toLowerCase() === "per lot") {
      if (gKey && rKey && Number(row.idx) > gCnt && rCnt > 0) {
        const stgIdx = Math.floor((Number(row.idx) - gCnt - 1) / rCnt);
        qty = Number((revStages[stgIdx] || {}).lots) || 0;
      } else qty = totLots;
    } else if (Number.isFinite(Number(row.qty))) qty = Number(row.qty);
    const gstDiv = isInc && normGstFlag(row.gst, defGst) === "Y" ? (1 + (Number(currentGstRate) || 0.1)) : 1;
    total += (qty * amt) / gstDiv;
  }
  return total;
}

function diffCostRows(curRows, newRows) {
  const norm = (r) => {
    const o = {};
    for (const k of ["gl", "desc", "qty_basis", "qty", "amt", "start_m", "span", "scurve", "esc", "gst", "fund_stg", "notes"]) {
      if (r[k] !== undefined && r[k] !== null && r[k] !== "") o[k] = k === "gst" ? normGstFlag(r[k]) : r[k];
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
  for (const k of new Set([...Object.keys(s1), ...Object.keys(s2)])) if (!sameJson(s1[k], s2[k])) setupChg++;
  rows.push({ sec: "Setup", changed: setupChg > 0, detail: setupChg ? `${setupChg} field${setupChg > 1 ? "s" : ""} changed` : "Unchanged" });

  const lp1 = Number(curDeal.costs?.land_price_inc_gst) || 0, lp2 = Number(newDeal.costs?.land_price_inc_gst) || 0;
  const landSame = sameJson(curDeal.costs?.land_price_inc_gst, newDeal.costs?.land_price_inc_gst) &&
    sameJson(curDeal.costs?.land_tranches, newDeal.costs?.land_tranches) &&
    sameJson(curDeal.costs?.land_balance, newDeal.costs?.land_balance);
  rows.push({ sec: "Land Price", changed: !landSame, detail: landSame ? "Unchanged" : `${fmtSignedCurrency(lp2 - lp1)} (${fmtCurrency(lp2)})` });

  const gb1 = curDeal.costs?.gst_basis || {}, gb2 = newDeal.costs?.gst_basis || {};
  const gbChg = GST_CATEGORY_KEYS.filter((k) => normGstBasis(gb1[k]) !== normGstBasis(gb2[k]));
  if (gbChg.length > 0) {
    rows.push({ sec: "GST Basis", changed: true, detail: gbChg.map((k) => `${k}: ${normGstBasis(gb2[k])}`).join(", ") });
  }

  for (const [label, key, gKey, rKey, catKey] of [
    ["Professional", "prof_rows", "prof_g", "prof_r", "prof"],
    ["Civil", "civil_rows", "civil_g", "civil_r", "civil"],
    ["Statutory", "stat_rows", "stat_g", "stat_r", "stat"],
    ["Mkt / Hold / Acq", null, null, null, null],
    ["Bonds", "bond_rows", "bond_g", "bond_r", "bond"],
  ]) {
    if (key === null) {
      const tot = diffCostRows(curDeal.costs?.acq_rows, newDeal.costs?.acq_rows).totalChanges +
        diffCostRows(curDeal.costs?.mkt_rows, newDeal.costs?.mkt_rows).totalChanges +
        diffCostRows(curDeal.costs?.hold_rows, newDeal.costs?.hold_rows).totalChanges;
      rows.push({ sec: label, changed: tot > 0, detail: tot ? `${tot} line${tot > 1 ? "s" : ""} changed` : "Unchanged" });
      continue;
    }
    const d = diffCostRows(curDeal.costs?.[key], newDeal.costs?.[key]);
    const delta = estimateCostBlockTotal(newDeal, key, gKey, rKey, catKey) - estimateCostBlockTotal(curDeal, key, gKey, rKey, catKey);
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
        setStatus("Not a valid xFEASO Deal JSON file (missing setup/costs/revenue).", "err");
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
      const valRes = validateDealJson(parsed);
      const valBox = $("import-val-box");
      if (valBox) {
        if (valRes.errors.length > 0) {
          valBox.className = "val-box err";
          valBox.innerHTML = `<strong>Validation Failed (${valRes.errors.length})</strong>` +
            valRes.errors.map((e) => `<div>&bull; ${escapeHtml(e)}</div>`).join("") +
            valRes.warnings.map((w) => `<div>&sdot; Warning: ${escapeHtml(w)}</div>`).join("");
        } else if (valRes.warnings.length > 0) {
          valBox.className = "val-box warn";
          valBox.innerHTML = `<strong>Valid with ${valRes.warnings.length} warning${valRes.warnings.length === 1 ? "" : "s"}</strong>` +
            valRes.warnings.map((w) => `<div>&bull; ${escapeHtml(w)}</div>`).join("");
        } else {
          valBox.className = "val-box ok";
          valBox.innerHTML = `<strong>Schema Check Passed</strong> (v${escapeHtml(String(parsed?.meta?.schema_version || "1.0"))})`;
        }
        valBox.classList.remove("hidden");
      }
      $("btn-confirm-import").disabled = valRes.errors.length > 0;
      $("import-modal")?.classList.add("hidden");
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
      const pT121 = wsC.getRange("T121").load("formulas");
      const pW62 = wsC.getRange("W62").load("formulas");
      const pX62 = wsC.getRange("X62").load("formulas");
      const pY62 = wsC.getRange("Y62").load("formulas");
      const pY251 = wsC.getRange("Y251").load("formulas");
      const pG67 = wsC.getRange("G67").load("values");
      const pG256 = wsC.getRange("G256").load("values");
      const pJ3 = wsC.getRange("J3").load("values");
      const pL3 = wsC.getRange("L3").load("values");
      const pL4 = wsSet.getRange("L4").load("values");
      const pR = wsR.getRange("E7").load("formulas");
      const pLoB5 = wsLo.getRange("B5").load("formulas");
      const pV1 = wsC.getRange("V1").load("values");
      await ctx.sync();
      const dstLotsMax = String(pLoB5.formulas[0][0] || "").includes("5009") ? 5000 : 1500;
      const dstLotsEnd = 9 + dstLotsMax;
      lotsMaxRows = dstLotsMax;
      isV30Lots5k = dstLotsMax === 5000;
      const g256Now = String(pG256.values[0][0] || "").trim();
      const j3Now = String(pJ3.values[0][0] || "").trim();
      const l3Now = Number(pL3.values[0][0]);
      const v27 = (g256Now === "Ex GST" || g256Now === "Inc GST") && String(pY251.formulas[0][0] || "").toUpperCase().includes("MATCH(C251") && (j3Now === "Simple" || j3Now === "Complex") && Number.isFinite(l3Now) && l3Now >= 1;
      const tv = parseTemplateVersion(pV1.values[0][0]);
      const v47 = v27 && tv >= 47;
      const v46 = v27 && tv >= 46;
      const v45 = v27 && tv >= 45;
      const v44 = v27 && tv >= 44;
      const v43 = v27 && tv >= 43;
      const v40 = v27 && tv >= 40;
      const v39 = v27 && tv >= 39;
      const v36 = v27 && tv >= 36;
      const v35 = v27 && tv >= 35;
      const v34 = v27 && tv >= 34;
      const v33 = v27 && tv >= 33;
      const v32 = v27 && tv >= 32;
      const v31 = v27 && tv >= 31;
      isV47 = v47;
      isV46 = v46;
      isV45 = v45;
      isV44 = v44;
      isV43 = v43;
      isV40 = v40;
      isV39 = v39;
      isV36CfLayout = v36;
      isV35Cashflow = v35;
      isV34CritPath = v34;
      isV33EscNSR = v33;
      isV32Lga = v32;
      isV31SpreadFreq = v31;
      const v24 = v27 || ["Ex GST", "Inc GST"].includes(String(pG67.values[0][0] || "").trim());
      const cc = getCostCols(v24, v27, v44, v45);
      const lay = getCostLayout(v27);
      const secs = getCostSections(v27, "Simple");
      const srcVer = String(deal?.meta?.schema_version || "1.0");
      const srcSchemaV11 = cmpSemVer(srcVer, "1.1") >= 0 || Boolean(deal?.costs?.gst_basis);
      const f121Now = String((v24 ? pT121 : pC).formulas[0][0] || "");
      const decoupled = v27 || (f121Now.includes("$C$69") && !f121Now.includes("$C$68"));
      const linkedLots = String(pR.formulas[0][0] || "").toUpperCase().includes("SETUP!L22");
      const escL4Now = String(pL4.values[0][0] || "").trim();
      const protoA = escL4Now === "Simple" || escL4Now === "Complex";
      const v25 = v27 || (v24 && String(pY62.formulas[0][0] || "").toUpperCase().includes("MATCH(C62"));
      const v26 = v27 || (v25 && (j3Now === "Simple" || j3Now === "Complex"));
      const contProbe = v27 ? pY251 : v25 ? pY62 : v24 ? pX62 : pW62;
      const contOnCosts = v27 || String(contProbe.formulas[0][0] || "").toUpperCase().includes("MATCH(C62");
      isV19Decoupled = decoupled;
      isV20LinkedLots = linkedLots;
      isV23ProtoA = protoA;
      isV23ContOnCosts = contOnCosts;
      isV24CostGST = v24;
      isV25MarginCol = v25;
      isV26MultiLand = v26;
      isV27InlineLand = v27;

      const srcSchemaV13 = cmpSemVer(srcVer, "1.3") >= 0;
      const shiftCostsRowV27 = (rn) => (rn <= 4 ? rn : rn <= 32 ? rn + 1 : rn <= 57 ? rn + 91 : rn + 189);
      const shiftCostsRefFormula = (val) => {
        if (!v27 || srcSchemaV13 || typeof val !== "string" || !val.startsWith("=") || !val.includes("Costs!")) return val;
        return val.replace(/(Costs!\$?[A-Z]{1,3}\$?)(\d+)/g, (_, p, r) => `${p}${shiftCostsRowV27(Number(r))}`);
      };
      const shiftBareCostsFormula = (val) => {
        if (!v27 || srcSchemaV13 || typeof val !== "string" || !val.startsWith("=")) return val;
        return val.replace(
          /(?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|(?<![A-Za-z0-9_!'$])(\$?[A-Z]{1,3}\$?)(\d+)(?![A-Za-z0-9_!(])/g,
          (full, p, r) => {
            if (full.includes("!")) return full.startsWith("Costs!") ? shiftCostsRefFormula(full) : full;
            return `${p}${shiftCostsRowV27(Number(r))}`;
          }
        );
      };
      const setOne = (ws, addr, val, rn = 0, isRev = false) => {
        ws.getRange(addr).formulas = [[shiftRevFormula(shiftCostsRefFormula(expandRowFormula(val, rn)), isRev, srcVer, v31, v39)]];
      };

      safeSuspendScreenOnly(app);
      // 1. Setup
      setStatus("1/6 Importing Setup & Stages...");
      const st = deal.setup || {};
      const rv = deal.revenue || {};
      const nStages = Number(st.num_stages) || 10;
      const horizon = Number(st.horizon_months) || 120;
      const isLive = String(st.project_mode || "FEASIBILITY").toUpperCase() === "LIVE";
      const escMode = String(st.escalation_mode || "Simple").trim().toLowerCase() === "complex" ? "Complex" : "Simple";

      // Common Card 1 cells (identical C5:C17 + H20 across all versions)
      for (const [addr, val] of [
        ["C5", st.project_name], ["C6", st.project_ref], ["C7", st.state || "QLD"],
        ["C8", st.address], ["C9", st.project_type || "Residential subdivision"],
        ["C10", st.option], ["C11", st.status || "Feasibility"], ["C12", st.prepared_by],
        ["C13", st.start_date ? isoToExcelSerial(st.start_date) : ""],
        ["C14", st.site_area_ha], ["C15", st.nda_ha], ["C16", st.target_margin ?? 0.2],
        ["C17", horizon], ["H20", nStages],
      ]) setOne(wsSet, addr, val);
      if (v43) {
        if (st.discount_rate !== undefined) setOne(wsSet, "C46", st.discount_rate);
        if (st.target_irr !== undefined) setOne(wsSet, "C47", st.target_irr);
        if (st.rlv_irr_basis) setOne(wsSet, "C48", st.rlv_irr_basis);
        if (st.project_number !== undefined) setOne(wsSet, "C49", st.project_number);
        if (st.prepared_for !== undefined) setOne(wsSet, "C50", st.prepared_for);
        if (st.developer !== undefined) setOne(wsSet, "C51", st.developer);
        if (st.land_owner !== undefined) setOne(wsSet, "C52", st.land_owner);
      }

      if (protoA) {
        setOne(wsSet, "C18", st.project_mode || "FEASIBILITY");
        setOne(wsSet, "L4", escMode);
        setOne(wsSet, "J5", st.cost_esc_rate);
        setOne(wsSet, "L5", st.cost_esc_start_m);
        setOne(wsSet, "J6", st.rev_esc_rate);
        setOne(wsSet, "L6", st.rev_esc_start_m);

        // Escalation matrix (use deal's matrix if provided; otherwise seed cleanly from Simple rates!)
        const defC = Number.isFinite(Number(st.cost_esc_rate)) ? Number(st.cost_esc_rate) : 0.03;
        const defR = Number.isFinite(Number(st.rev_esc_rate)) ? Number(st.rev_esc_rate) : 0.03;
        const em = st.escalation_matrix || {};
        const escCols = v35 ? 10 : 20;
        const padEsc = (arr, fallback) => Array.from({ length: escCols }, (_, i) => {
          const v = Array.isArray(arr) ? arr[i] : undefined;
          return v !== undefined && v !== null && v !== "" ? Number(v) : fallback;
        });
        wsSet.getRange(v35 ? "H9:Q14" : "H9:AA14").values = [
          padEsc(em.resi_rev, defR),
          padEsc(em.superlot_rev, defR),
          padEsc(em.prof, defC),
          padEsc(em.civil, defC),
          padEsc(em.stat, defC),
          padEsc(em.other, defC),
        ];

        const suLay = getSetupLayout(v32, contOnCosts, protoA);
        if (v32) {
          const stCode = String(st.state || "QLD").trim().toUpperCase() || "QLD";
          setOne(wsSet, "C19", st.lga || `${stCode} – State Default`);
        }

        // GST Acquisition
        setOne(wsSet, `C${suLay.gstTreat}`, st.gst_treatment);
        setOne(wsSet, `C${suLay.msOvr}`, st.ms_val_override);
        setOne(wsSet, `C${suLay.gstLag}`, st.gst_lag_months);

        if (contOnCosts) {
          // v23_v2 / v32: Holding Costs on Setup; Contingency & Commissions on Costs!
          setOne(wsSet, `C${suLay.ltOvr}`, st.lt_val_override);
          setOne(wsSet, `C${suLay.waMrit}`, st.wa_mrit ?? "Y");
          setOne(wsSet, `C${suLay.crOvr}`, st.cr_val_override);
          if (!v32 || (st.cr_rate !== undefined && st.cr_rate !== null && st.cr_rate !== "")) {
            setOne(wsSet, `C${suLay.crRate}`, st.cr_rate);
          }

          setOne(wsC, lay.contMethCell, st.cont_method);
          setOne(wsC, `F${lay.contMethCell.slice(1)}`, st.cont_rate);
          const commRow = Number(lay.commRange.match(/\d+/)[0]);
          setOne(wsC, `E${commRow}`, st.resi_comm_at);
          setOne(wsC, `F${commRow}`, st.resi_comm_rate);
          setOne(wsC, `E${commRow + 1}`, st.super_comm_at);
          setOne(wsC, `F${commRow + 1}`, st.super_comm_rate);
        } else {
          // v23 first draft fallback
          for (const [addr, val] of [
            ["C26", st.cont_method], ["C27", st.cont_rate],
            ["C29", st.resi_comm_at], ["D29", st.resi_comm_rate],
            ["C30", st.super_comm_at], ["D30", st.super_comm_rate],
            ["C34", st.lt_val_override], ["C36", st.wa_mrit ?? "Y"],
            ["C39", st.cr_val_override], ["C41", st.cr_rate],
          ]) setOne(wsSet, addr, val);
        }
      } else {
        // Legacy v18–v22 Setup coordinates
        for (const [addr, val] of [
          ["C20", st.project_mode || "FEASIBILITY"],
          ["C25", st.cost_esc_rate], ["C26", st.cost_esc_start_m],
          ["C27", st.rev_esc_rate], ["C28", st.rev_esc_start_m],
          ["C31", st.gst_treatment], ["C33", st.ms_val_override], ["C34", st.gst_lag_months],
          ["C38", st.cont_method], ["C39", st.cont_rate],
          ["C42", st.resi_comm_at], ["D42", st.resi_comm_rate],
          ["C43", st.super_comm_at], ["D43", st.super_comm_rate],
          ["C47", st.lt_val_override], ["C50", st.wa_mrit],
          ["C56", st.cr_val_override], ["C58", st.cr_rate],
        ]) setOne(wsSet, addr, val);
      }
      if (st.actuals_to_month !== undefined) setOne(wsCR, "D5", st.actuals_to_month);

      const stgNames = Array.from({ length: 50 }, (_, i) => [`Stage ${i + 1}`]);
      const lotsCol = Array.from({ length: 50 }, () => [""]);
      for (const item of st.stages || []) {
        const idx = Number(item.idx);
        if (idx >= 1 && idx <= 50) {
          if (item.name !== undefined) stgNames[idx - 1][0] = item.name;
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
      wsSet.getRange("H22:H71").formulas = stgNames;
      wsSet.getRange("L22:L71").formulas = lotsCol;
      wsC.getRange(cc.liveCols).columnHidden = !isLive;
      wsA.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      wsCR.visibility = isLive ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      await ctx.sync();

      safeSuspendScreenOnly(app);
      // 2. Critical Path & Revenue
      setStatus("2/6 Importing Critical Path & Revenue...");
      const cp = deal.critical_path || {};
      const cpa = cp.assumptions || {};
      for (const [addr, val] of [
        ["G5", cpa.presale_m], ["G6", cpa.sales_rate], ["G7", cpa.presale_pct],
        ["G8", cpa.const_m], ["G9", cpa.da_m], ["G10", cpa.cs_m],
        ["G12", cpa.prof_pct], ["G13", cpa.stat_m_prior], ["G14", cpa.buf_m],
      ]) if (val !== undefined) setOne(wsCP, addr, val);

      if (v34) {
        setOne(wsCP, "G15", cpa.qps_link !== undefined && String(cpa.qps_link).toUpperCase() === "Y" ? "Y" : "N");
        setOne(wsCP, "G16", cpa.qps_lead_m !== undefined ? cpa.qps_lead_m : 0);
        setOne(wsCP, "K15", cpa.qps_lead_mode !== undefined && String(cpa.qps_lead_mode).toLowerCase() === "manual" ? "Manual" : "Auto");
        const hasLegacyOvr = Array.isArray(cp.overrides) && cp.overrides.length > 0;
        const hasMatrix = Array.isArray(cp.stage_matrix) && cp.stage_matrix.length > 0;
        const impMode = cpa.mode ? (String(cpa.mode).toLowerCase() === "detailed" ? "Detailed" : "Basic") : ((hasMatrix || hasLegacyOvr) ? "Detailed" : "Basic");
        const impSrMode = cpa.sales_rate_mode || (Array.isArray(cp.sales_by_year) && cp.sales_by_year.some((x) => x !== null && x !== undefined && x !== "") ? "By Year" : "Global");
        setOne(wsCP, "G17", impMode);
        setOne(wsCP, "K6", impSrMode);

        const yrRow = Array.from({ length: 20 }, (_, yi) => {
          const v = Array.isArray(cp.sales_by_year) ? cp.sales_by_year[yi] : null;
          return (v === null || v === undefined || v === "") ? "=Prog_Rate" : v;
        });
        wsCP.getRange("F23:Y23").formulas = [yrRow];

        const matKeys = ["sales_rate", "presale_pct", "da_m", "buf_m", "const_m", "cs_m", "prof_pct", "stat_m_prior", "qps_lead_m"];
        const matDefs = ["=Prog_Rate", "=Prog_Pct", "=Prog_DA", "=Prog_Buf", "=Prog_CT", "=Prog_CS", "=Prog_PF", "=Prog_SF", "=Prog_QPSLead"];
        const matRows = v40 ? 10 : 9;
        const mat = Array.from({ length: matRows }, (_, ri) => Array.from({ length: 50 }, () => ri === 9 ? "Single" : matDefs[ri]));
        if (hasMatrix) {
          for (const entry of cp.stage_matrix) {
            const idx = Number(entry.idx);
            if (idx >= 1 && idx <= 50) {
              for (let ri = 0; ri < matKeys.length; ri++) {
                if (entry[matKeys[ri]] !== undefined && entry[matKeys[ri]] !== null && entry[matKeys[ri]] !== "") {
                  mat[ri][idx - 1] = entry[matKeys[ri]];
                }
              }
              if (v40 && (entry.stage_type === "Precinct" || entry.stage_type === "Single")) {
                mat[9][idx - 1] = entry.stage_type;
              }
            }
          }
        } else if (hasLegacyOvr) {
          for (const o of cp.overrides) {
            const idx = Number(o.idx);
            if (idx >= 1 && idx <= 50) {
              if (o.da_ovr !== undefined && o.da_ovr !== "") mat[2][idx - 1] = o.da_ovr;
              if (o.const_ovr !== undefined && o.const_ovr !== "") mat[4][idx - 1] = o.const_ovr;
            }
          }
        }
        wsCP.getRange(v40 ? "F27:BC36" : "F27:BC35").formulas = mat;

        const alOut = Array.from({ length: 50 }, () => [""]);
        for (const a of cp.qps_aligned_lead || []) {
          const idx = Number(a.idx);
          if (idx >= 1 && idx <= 50 && Number.isFinite(Number(a.lead_m))) alOut[idx - 1][0] = Number(a.lead_m);
        }
        wsCP.getRange("M105:M154").values = alOut;
      } else {
        const cpMat = Array.from({ length: 50 }, () => ["", ""]);
        for (const o of cp.overrides || []) {
          const idx = Number(o.idx);
          if (idx >= 1 && idx <= 50) {
            if (o.da_ovr !== undefined) cpMat[idx - 1][0] = o.da_ovr;
            if (o.const_ovr !== undefined) cpMat[idx - 1][1] = o.const_ovr;
          }
        }
        wsCP.getRange("F19:G68").formulas = cpMat;
      }

      const rl = getRevLayout(v31, v27, v39);
      const rvE = Array.from({ length: 50 }, () => [""]);
      const rvFG = Array.from({ length: 50 }, () => ["", ""]);
      const rvH = Array.from({ length: 50 }, () => [""]);
      const rvP = Array.from({ length: 50 }, () => ["M"]);
      for (const s of rv.stages || []) {
        const idx = Number(s.idx);
        if (idx >= 1 && idx <= 50) {
          const rn = 6 + idx;
          if (s.lots !== undefined) rvE[idx - 1][0] = shiftRevFormula(expandRowFormula(s.lots, rn), true, srcVer, v31, v39);
          if (s.avg_size !== undefined) rvFG[idx - 1][0] = shiftRevFormula(expandRowFormula(s.avg_size, rn), true, srcVer, v31, v39);
          if (s.avg_price !== undefined) rvFG[idx - 1][1] = shiftRevFormula(expandRowFormula(s.avg_price, rn), true, srcVer, v31, v39);
          if (v39 && s.rebate !== undefined && s.rebate !== null) rvH[idx - 1][0] = shiftRevFormula(expandRowFormula(s.rebate, rn), true, srcVer, v31, v39);
          if (s.presale_m !== undefined) setOne(wsR, `${rl.presaleCol}${rn}`, s.presale_m, rn, true);
          if (s.settle_m !== undefined) setOne(wsR, `${rl.settleCol}${rn}`, s.settle_m, rn, true);
          if (s.settle_span !== undefined) setOne(wsR, `${rl.spanCol}${rn}`, s.settle_span, rn, true);
          if (s.m1_settle_pct !== undefined) setOne(wsR, `${rl.m1Col}${rn}`, s.m1_settle_pct, rn, true);
          if (s.esc !== undefined) setOne(wsR, `${rl.escCol}${rn}`, s.esc, rn, true);
          if (s.gl !== undefined) setOne(wsR, `${rl.glCol}${rn}`, s.gl, rn, true);
          if (s.settle_freq !== undefined) rvP[idx - 1][0] = String(s.settle_freq || "M").trim().toUpperCase() || "M";
        }
      }
      if (v39) wsR.getRange(`${rl.rebateCol}7:${rl.rebateCol}56`).formulas = rvH;
      if (v31) wsR.getRange(`${rl.freqCol}7:${rl.freqCol}56`).values = rvP;
      if (rv.tie_to_lots === true) {
        const setLF = Array.from({ length: 50 }, (_, i) => [`=IF(ROW()-21<=In_NStages,COUNTIF(Lot_Stage,H${22 + i}),"")`]);
        const revEF = Array.from({ length: 50 }, (_, i) => [`=IF(Setup!L${22 + i}="","",Setup!L${22 + i})`]);
        const revFGF = Array.from({ length: 50 }, (_, i) => {
          const rn = 7 + i;
          return [
            `=IF(D${rn}="Y",IFERROR(ROUND(AVERAGEIFS(Lot_Area,Lot_Stage,C${rn},Lot_Area,">0"),0),0),"")`,
            `=IF(D${rn}="Y",IFERROR(ROUND(AVERAGEIFS(Lot_Net,Lot_Stage,C${rn},Lot_Net,">0"),0),0),"")`,
          ];
        });
        wsSet.getRange("L22:L71").formulas = setLF;
        wsSet.getRange("L22:L71").format.protection.locked = true;
        wsR.getRange("E7:E56").formulas = revEF;
        wsR.getRange("F7:G56").formulas = revFGF;
        wsR.getRange("F7:G56").format.protection.locked = true;
        wsR.getRange(contOnCosts ? "C4" : "D4").values = [["TIED TO LOTS"]];
      } else {
        wsSet.getRange("L22:L71").format.protection.locked = false;
        if (!linkedLots) wsR.getRange("E7:E56").formulas = rvE;
        wsR.getRange("F7:G56").formulas = rvFG;
        wsR.getRange("F7:G56").format.protection.locked = false;
        wsR.getRange(contOnCosts ? "C4" : "D4").values = [["MANUAL"]];
      }

      const nSup = Number(rv.num_superlots) || 0;
      setOne(wsR, "F60", nSup);
      const supClearCols = v39
        ? ["C", "E", "G", "H", rl.presaleCol, rl.settleCol, rl.spanCol, rl.m1Col, rl.freqCol, rl.escCol, rl.glCol, rl.parcelCol, rl.notesCol]
        : ["C", "E", "G", "J", "L", "M", "O", "P", "Q", "S", "U", "V"];
      for (const col of supClearCols) wsR.getRange(`${col}62:${col}111`).values = Array.from({ length: 50 }, () => [""]);
      const supPFreq = Array.from({ length: 50 }, () => ["M"]);
      for (const sl of rv.superlots || []) {
        const idx = Number(sl.idx);
        if (idx >= 1 && idx <= 50) {
          const rn = 61 + idx;
          if (sl.name !== undefined) setOne(wsR, `C${rn}`, sl.name, rn, true);
          if (sl.area_ha !== undefined) setOne(wsR, `E${rn}`, sl.area_ha, rn, true);
          if (sl.price_ex_gst !== undefined) setOne(wsR, `G${rn}`, sl.price_ex_gst, rn, true);
          if (v39 && sl.rebate !== undefined && sl.rebate !== null) setOne(wsR, `${rl.rebateCol}${rn}`, sl.rebate, rn, true);
          if (sl.presale_m !== undefined) setOne(wsR, `${rl.presaleCol}${rn}`, sl.presale_m, rn, true);
          if (sl.settle_m !== undefined) setOne(wsR, `${rl.settleCol}${rn}`, sl.settle_m, rn, true);
          if (sl.settle_span !== undefined) setOne(wsR, `${rl.spanCol}${rn}`, sl.settle_span, rn, true);
          if (sl.m1_settle_pct !== undefined) setOne(wsR, `${rl.m1Col}${rn}`, sl.m1_settle_pct, rn, true);
          if (sl.esc !== undefined) setOne(wsR, `${rl.escCol}${rn}`, sl.esc, rn, true);
          if (sl.gl !== undefined) setOne(wsR, `${rl.glCol}${rn}`, sl.gl, rn, true);
          if (sl.settle_freq !== undefined) supPFreq[idx - 1][0] = String(sl.settle_freq || "M").trim().toUpperCase() || "M";
        }
      }
      if (v31) wsR.getRange(`${rl.freqCol}62:${rl.freqCol}111`).values = supPFreq;
      await ctx.sync();

      safeSuspendScreenOnly(app);
      // 3. Costs
      setStatus("3/6 Importing Costs...");
      const cs = deal.costs || {};
      const sel = cs.selectors || {};
      const landMode = v26 && String(cs.land_mode || "Simple").trim().toLowerCase() === "complex" ? "Complex" : "Simple";
      setOne(wsC, "C4", cs.land_price_inc_gst);
      if (v24) {
        const gb = cs.gst_basis || {};
        for (const k of GST_CATEGORY_KEYS) {
          if (k === "land" && !v26) continue;
          const defB = k === "land" ? "Inc GST" : "Ex GST";
          wsC.getRange(secs[k].gstBasisCell).values = [[gb[k] ? normGstBasis(gb[k]) : defB]];
        }
      }
      if (v27) {
        wsC.getRange("J3").values = [[landMode]];
        const lpObj = cs.land_parcels || {};
        const nP = Math.max(1, Math.min(8, Number(lpObj.num_parcels) || 2));
        const nTrC = Math.max(1, Math.min(5, Number(lpObj.tranches_per_parcel) || 2));
        const nAcqC = Math.max(2, Math.min(8, Number(lpObj.acq_rows_per_parcel) || 4));
        wsC.getRange("L3").values = [[nP]];
        wsC.getRange("C34").values = [[nTrC]];
        wsC.getRange("C149").values = [[nAcqC]];
        wsC.getRange("J125").values = [[String(lpObj.aggregate_duty || "N").toUpperCase() === "Y" ? "Y" : "N"]];
        for (const p of lpObj.parcels || []) {
          const idx = Number(p.idx);
          if (idx < 1 || idx > 8) continue;
          const b = 35 + (idx - 1) * 11;
          const a = 150 + (idx - 1) * 12;
          if (p.name !== undefined) setOne(wsC, `C${b}`, p.name);
          if (p.gst_treatment !== undefined) setOne(wsC, `D${b}`, p.gst_treatment);
          if (p.gst_basis !== undefined) setOne(wsC, `F${b}`, normGstBasis(p.gst_basis));
          if (p.ms_override !== undefined) setOne(wsC, `H${b}`, p.ms_override);
          if (p.price !== undefined) setOne(wsC, `C${b + 1}`, p.price);
          if (Array.isArray(p.tranches)) {
            for (const t of p.tranches) {
              const ti = Number(t.idx);
              if (ti < 1 || ti > 5) continue;
              const rn = b + 2 + ti;
              if (t.gl !== undefined) setOne(wsC, `${cc.glCol}${rn}`, t.gl);
              if (t.desc !== undefined) setOne(wsC, `D${rn}`, t.desc);
              if (t.type !== undefined) setOne(wsC, `E${rn}`, t.type === "Settlement" ? "Progress Pmt" : t.type);
              if (t.pct !== undefined) setOne(wsC, `F${rn}`, t.pct);
              if (t.amt !== undefined) setOne(wsC, `G${rn}`, t.amt);
              if (t.month !== undefined) setOne(wsC, `H${rn}`, t.month);
            }
          } else if (p.dep_pct !== undefined || p.dep_m !== undefined) {
            if (p.dep_pct !== undefined) setOne(wsC, `F${b + 3}`, p.dep_pct);
            if (p.dep_m !== undefined) setOne(wsC, `H${b + 3}`, p.dep_m);
          }
          const settleM = p.settlement_month ?? p.settle_m;
          if (settleM !== undefined) setOne(wsC, `H${b + 8}`, settleM);
          if (p.duty_month !== undefined) setOne(wsC, `I${a + 2}`, p.duty_month);
          if (p.duty_override !== undefined) setOne(wsC, `G${a + 3}`, p.duty_override);
          if (p.duty_notes !== undefined) setOne(wsC, `${cc.acqNotesCol}${a + 3}`, p.duty_notes);
          for (const ar of p.acq_rows || []) {
            const ki = Number(ar.idx);
            if (ki < 1 || ki > 6) continue;
            const rk = a + 3 + ki;
            if (ar.gl !== undefined) setOne(wsC, `${cc.glCol}${rk}`, ar.gl);
            if (ar.desc !== undefined) setOne(wsC, `D${rk}`, ar.desc);
            if (ar.qty_basis !== undefined) setOne(wsC, `E${rk}`, ar.qty_basis);
            if (ar.qty !== undefined) setOne(wsC, `F${rk}`, ar.qty);
            if (ar.amt !== undefined) setOne(wsC, `G${rk}`, ar.amt);
            if (ar.start_m !== undefined) setOne(wsC, `I${rk}`, ar.start_m);
            if (ar.span !== undefined) setOne(wsC, `J${rk}`, ar.span);
            if (ar.scurve !== undefined) setOne(wsC, `K${rk}`, ar.scurve);
            if (ar.esc !== undefined) setOne(wsC, `L${rk}`, ar.esc);
            if (ar.gst !== undefined) setOne(wsC, `M${rk}`, normGstFlag(ar.gst, "Y"));
            if (ar.notes !== undefined) setOne(wsC, `${cc.acqNotesCol}${rk}`, ar.notes);
          }
        }
        const parcelList = lpObj.parcels || [];
        const toParcelFormula = (rawName) => {
          const s = String(rawName || "").trim();
          if (!s || s === "Parcel 1") return "=Costs!$C$35";
          const hit = parcelList.find((p) => String(p.name || "").trim().toLowerCase() === s.toLowerCase());
          if (hit && Number(hit.idx) >= 1 && Number(hit.idx) <= 8) {
            return `=Costs!$C$${35 + (Number(hit.idx) - 1) * 11}`;
          }
          return s;
        };
        const stgP = Array.from({ length: 50 }, () => ["=Costs!$C$35"]);
        for (const s of rv.stages || []) {
          const idx = Number(s.idx);
          if (idx >= 1 && idx <= 50 && s.parent_parcel) stgP[idx - 1][0] = toParcelFormula(s.parent_parcel);
        }
        const supP = Array.from({ length: 50 }, () => ["=Costs!$C$35"]);
        for (const sl of rv.superlots || []) {
          const idx = Number(sl.idx);
          if (idx >= 1 && idx <= 50 && sl.parent_parcel) supP[idx - 1][0] = toParcelFormula(sl.parent_parcel);
        }
        wsR.getRange(`${rl.parcelCol}7:${rl.parcelCol}56`).formulas = stgP;
        wsR.getRange(`${rl.parcelCol}62:${rl.parcelCol}111`).formulas = supP;
        wsR.getRange(`${rl.parcelCol}:${rl.parcelCol}`).columnHidden = landMode !== "Complex";
      } else if (v26) {
        wsC.getRange("J3").values = [[landMode]];
        const wsLP = ctx.workbook.worksheets.getItem("Land Parcels");
        const lpObj = cs.land_parcels || {};
        const nP = Math.max(1, Math.min(10, Number(lpObj.num_parcels) || 2));
        wsLP.getRange("C4").values = [[nP]];
        wsLP.getRange("I4").values = [[String(lpObj.aggregate_duty || "N").toUpperCase() === "Y" ? "Y" : "N"]];
        if (Array.isArray(lpObj.parcels) && lpObj.parcels.length > 0) {
          const lpCD = Array.from({ length: 10 }, (_, i) => [`Parcel ${i + 1}`, "Taxable Supply (Full GST)", ""]);
          const lpIL = Array.from({ length: 10 }, () => ["", 0.1, 1, 3]);
          const lpP = Array.from({ length: 10 }, () => [""]);
          for (const p of lpObj.parcels) {
            const idx = Number(p.idx);
            if (idx >= 1 && idx <= 10) {
              const i = idx - 1;
              if (p.name !== undefined) lpCD[i][0] = p.name;
              if (p.gst_treatment !== undefined) lpCD[i][1] = p.gst_treatment;
              if (p.price !== undefined && p.price !== null) lpCD[i][2] = p.price;
              if (p.ms_override !== undefined && p.ms_override !== null) lpIL[i][0] = p.ms_override;
              if (p.dep_pct !== undefined && p.dep_pct !== null) lpIL[i][1] = p.dep_pct;
              if (p.dep_m !== undefined && p.dep_m !== null) lpIL[i][2] = p.dep_m;
              if (p.settle_m !== undefined && p.settle_m !== null) lpIL[i][3] = p.settle_m;
              if (p.notes !== undefined && p.notes !== null) lpP[i][0] = p.notes;
            }
          }
          wsLP.getRange("C8:E17").formulas = lpCD;
          wsLP.getRange("I8:L17").formulas = lpIL;
          wsLP.getRange("P8:P17").formulas = lpP;
        }
        const stgP = Array.from({ length: 50 }, () => ["Parcel 1"]);
        for (const s of rv.stages || []) {
          const idx = Number(s.idx);
          if (idx >= 1 && idx <= 50 && s.parent_parcel) stgP[idx - 1][0] = s.parent_parcel;
        }
        const supP = Array.from({ length: 50 }, () => ["Parcel 1"]);
        for (const sl of rv.superlots || []) {
          const idx = Number(sl.idx);
          if (idx >= 1 && idx <= 50 && sl.parent_parcel) supP[idx - 1][0] = sl.parent_parcel;
        }
        wsR.getRange("U7:U56").values = stgP;
        wsR.getRange("U62:U111").values = supP;
        wsLP.visibility = landMode === "Complex" ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
        wsR.getRange("U:U").columnHidden = landMode !== "Complex";
        hideBlockRange(wsLP, 8, nP, 10);
      }
      for (const [addr, val] of [
        [lay.landGCell, sel.land ?? 2], [lay.acqGCell, sel.acq ?? 5],
        [secs.prof.gCell, sel.prof_g ?? 10], [secs.prof.rCell, sel.prof_r ?? 6],
        [secs.civil.gCell, sel.civil_g ?? 6], [secs.civil.rCell, sel.civil_r ?? 5],
        [secs.stat.gCell, sel.stat_g ?? 0], [secs.stat.rCell, sel.stat_r ?? 6],
        [secs.mkt.gCell, sel.mkt ?? 6], [secs.hold.gCell, sel.hold ?? 6],
        [secs.bond.gCell, sel.bond_g ?? 2], [secs.bond.rCell, sel.bond_r ?? 2],
      ]) setOne(wsC, addr, val);

      const ltB = Array.from({ length: 20 }, () => [""]);
      const ltDH = Array.from({ length: 20 }, () => ["", "", "", "", ""]);
      for (const t of cs.land_tranches || []) {
        const idx = Number(t.idx);
        if (idx >= 1 && idx <= 20) {
          if (t.gl !== undefined) ltB[idx - 1][0] = t.gl;
          if (t.desc !== undefined) ltDH[idx - 1][0] = t.desc;
          if (t.type !== undefined) ltDH[idx - 1][1] = t.type === "Settlement" ? "Progress Pmt" : t.type;
          if (t.pct !== undefined) ltDH[idx - 1][2] = shiftBareCostsFormula(t.pct);
          if (t.amt !== undefined) ltDH[idx - 1][3] = shiftBareCostsFormula(t.amt);
          if (t.month !== undefined) ltDH[idx - 1][4] = shiftBareCostsFormula(t.month);
        }
      }
      const trStart = lay.landBalRow - 20;
      wsC.getRange(`${cc.glCol}${trStart}:${cc.glCol}${lay.landBalRow - 1}`).formulas = ltB;
      wsC.getRange(`D${trStart}:H${lay.landBalRow - 1}`).formulas = ltDH;

      const lb = cs.land_balance || {};
      if (lb.gl !== undefined) setOne(wsC, `${cc.glCol}${lay.landBalRow}`, lb.gl);
      if (lb.desc !== undefined) setOne(wsC, `D${lay.landBalRow}`, lb.desc);
      setOne(wsC, `H${lay.landBalRow}`, shiftBareCostsFormula(lb.month));

      const ad = cs.acq_duty || {};
      setOne(wsC, lay.acqDutyCalcM, shiftBareCostsFormula(ad.calc_start_m));
      setOne(wsC, lay.acqDutyOvrAmt, shiftBareCostsFormula(ad.override_amt));
      if (ad.override_start_m !== undefined) setOne(wsC, lay.acqDutyOvrM, shiftBareCostsFormula(ad.override_start_m));
      setOne(wsC, `${cc.acqNotesCol}${lay.acqDutyOvrNotesRow}`, ad.override_notes);

      const writeCostBlock = (rStart, maxRows, rowsArr, notesCol, fundCol, defaultGst, gCntForDecouple = null) => {
        const rEnd = rStart + maxRows - 1;
        const mB = Array.from({ length: maxRows }, () => [""]);
        const mDG = Array.from({ length: maxRows }, () => ["", "", "", ""]);
        const mIL = Array.from({ length: maxRows }, () => (v24 ? ["", "", "", "", defaultGst] : ["", "", "", ""]));
        const mF = fundCol ? Array.from({ length: maxRows }, () => [""]) : null;
        const mN = notesCol ? Array.from({ length: maxRows }, () => [""]) : null;
        const fixV27CostF = (val, rn) => shiftRevFormula(adaptCostFormula(shiftBareCostsFormula(val), rn, srcSchemaV11, v24), false, srcVer, v31, v39);

        for (const item of rowsArr || []) {
          const rawIdx = Number(item.idx);
          if (rawIdx < 1) continue;
          let slot = rawIdx - 1;
          if (decoupled && gCntForDecouple !== null) {
            slot = rawIdx <= gCntForDecouple ? (rawIdx - 1) : (50 + (rawIdx - gCntForDecouple - 1));
          }
          if (slot < 0 || slot >= maxRows) continue;
          const rn = rStart + slot;
          if (item.gl !== undefined) mB[slot][0] = fixV27CostF(item.gl, rn);
          if (item.desc !== undefined) mDG[slot][0] = fixV27CostF(item.desc, rn);
          if (item.qty_basis !== undefined) mDG[slot][1] = fixV27CostF(item.qty_basis, rn);
          if (item.qty !== undefined) mDG[slot][2] = fixV27CostF(item.qty, rn);
          if (item.amt !== undefined) mDG[slot][3] = fixV27CostF(item.amt, rn);
          if (item.start_m !== undefined) mIL[slot][0] = fixV27CostF(item.start_m, rn);
          if (item.span !== undefined) mIL[slot][1] = fixV27CostF(item.span, rn);
          if (item.scurve !== undefined) mIL[slot][2] = fixV27CostF(item.scurve, rn);
          if (item.esc !== undefined) mIL[slot][3] = fixV27CostF(item.esc, rn);
          if (v24) mIL[slot][4] = normGstFlag(item.gst, defaultGst);
          if (mF && item.fund_stg !== undefined) mF[slot][0] = fixV27CostF(item.fund_stg, rn);
          if (mN && item.notes !== undefined) mN[slot][0] = fixV27CostF(item.notes, rn);
        }
        wsC.getRange(`${cc.glCol}${rStart}:${cc.glCol}${rEnd}`).formulas = mB;
        wsC.getRange(`D${rStart}:G${rEnd}`).formulas = mDG;
        wsC.getRange(`I${rStart}:${v24 ? "M" : "L"}${rEnd}`).formulas = mIL;
        if (mF) wsC.getRange(`${fundCol}${rStart}:${fundCol}${rEnd}`).formulas = mF;
        if (mN) wsC.getRange(`${notesCol}${rStart}:${notesCol}${rEnd}`).formulas = mN;
      };

      writeCostBlock(lay.acqRowsStart, 18, cs.acq_rows, cc.acqNotesCol, null, "Y");
      const cg = cs.contingency || {};
      const contRow = Number(lay.contAmtCell.slice(1));
      setOne(wsC, lay.contManCell, shiftBareCostsFormula(cg.manual_override));
      setOne(wsC, `I${contRow}`, shiftBareCostsFormula(cg.start_m)); setOne(wsC, `J${contRow}`, shiftBareCostsFormula(cg.span));
      setOne(wsC, `K${contRow}`, cg.scurve || "N"); setOne(wsC, `L${contRow}`, cg.esc || "N"); setOne(wsC, `${cc.acqNotesCol}${contRow}`, cg.notes);
      if (v43) {
        if (cg.custom_cats) {
          wsC.getRange("AA251:AE251").values = [[
            cg.custom_cats.prof !== false ? "Y" : "N",
            cg.custom_cats.civ !== false ? "Y" : "N",
            cg.custom_cats.stat !== false ? "Y" : "N",
            cg.custom_cats.mkt ? "Y" : "N",
            cg.custom_cats.hold ? "Y" : "N",
          ]];
        }
        if (cg.civil_rate !== undefined) setOne(wsC, "AF251", cg.civil_rate);
        if (cs.resi_comm_pre_pct !== undefined) setOne(wsC, "AA1180", cs.resi_comm_pre_pct);
        if (cs.super_comm_pre_pct !== undefined) setOne(wsC, "AA1181", cs.super_comm_pre_pct);
      }

      writeCostBlock(lay.profStart, 300, cs.prof_rows, cc.notesCol, cc.fundCol, "Y", Number(sel.prof_g) || 0);
      writeCostBlock(lay.civilStart, 300, cs.civil_rows, cc.notesCol, cc.fundCol, "Y", Number(sel.civil_g) || 0);
      writeCostBlock(lay.statStart, 300, cs.stat_rows, cc.notesCol, cc.fundCol, "N", Number(sel.stat_g) || 0);
      writeCostBlock(lay.mktStart, 28, cs.mkt_rows, cc.notesCol, cc.fundCol, "Y");
      const ho = cs.hold_overrides || {};
      setOne(wsC, lay.ltOvrCell, shiftBareCostsFormula(ho.lt_override)); setOne(wsC, lay.crOvrCell, shiftBareCostsFormula(ho.cr_override));
      if (v31) {
        const hf = cs.hold_freqs || {};
        wsC.getRange("K1216:K1219").values = [
          [String(hf.lt_calc || "A").trim().toUpperCase() || "A"],
          [String(hf.lt_ovr || "A").trim().toUpperCase() || "A"],
          [String(hf.cr_calc || "Q").trim().toUpperCase() || "Q"],
          [String(hf.cr_ovr || "Q").trim().toUpperCase() || "Q"],
        ];
      }
      writeCostBlock(lay.holdStart, 26, cs.hold_rows, cc.notesCol, cc.fundCol, "Y");
      writeCostBlock(lay.bondStart, 300, cs.bond_rows, cc.notesCol, cc.fundCol, "N", Number(sel.bond_g) || 0);
      if (v44 && Array.isArray(cs.custom_sections)) {
        const bases = getCustBases(v45);
        for (const csec of cs.custom_sections) {
          const ci = Number(csec.idx);
          if (ci < 1 || ci > 3) continue;
          const b = bases[ci - 1];
          const gRows = (csec.rows || []).filter((r) => String(r.scope || "global").toLowerCase() !== "stage");
          const sRows = (csec.rows || []).filter((r) => String(r.scope || "").toLowerCase() === "stage");
          const gCnt = Math.max(0, Math.min(v45 ? 10 : 40, Number(csec.rows_count) || gRows.length || 0));
          const sCnt = v45 ? Math.max(0, Math.min(50, Number(csec.stage_rows_count) || 0)) : 0;
          setOne(wsC, `D${b}`, csec.name || `Custom Section ${ci}`);
          setOne(wsC, `C${b + 1}`, gCnt);
          if (v45) setOne(wsC, `C${b + 2}`, sCnt);
          setOne(wsC, `G${b}`, normGstBasis(csec.gst_basis || "Ex GST"));
          if (v45) {
            writeCostBlock(b + 4, 10, gRows.slice(0, 10), "W", cc.fundCol, "Y");
            writeCostBlock(b + 14, 50, sRows.slice(0, 50), "W", cc.fundCol, "Y");
          } else {
            const stgOut = Array.from({ length: 40 }, () => ["Global"]);
            for (const rowIt of csec.rows || []) {
              const ri = Number(rowIt.idx);
              if (ri >= 1 && ri <= 40 && rowIt.stage) stgOut[ri - 1][0] = rowIt.stage;
            }
            wsC.getRange(`B${b + 3}:B${b + 42}`).values = stgOut;
            writeCostBlock(b + 3, 40, csec.rows || [], "W", cc.fundCol, "Y");
          }
          if (custSections[ci - 1]) {
            custSections[ci - 1].name = String(csec.name || `Custom Section ${ci}`).trim();
            custSections[ci - 1].rows = gCnt;
            custSections[ci - 1].stageRows = sCnt;
            custSections[ci - 1].gstBasis = normGstBasis(csec.gst_basis || "Ex GST");
          }
        }
        await syncCustomSectionsVisibility(ctx, wsC);
      }
      await ctx.sync();

      safeSuspendScreenOnly(app);
      // 4. Loans
      setStatus("4/6 Importing Loans...");
      const ln = deal.loans || {};
      const nLoans = Number(ln.num_loans) || 0;
      const lcImp = getLoanCtrl(v46);
      setOne(wsL, lcImp.nLoans, nLoans); setOne(wsL, lcImp.refi, ln.debt_preferred || "Y");
      setOne(wsL, lcImp.baseRate, ln.default_base_rate ?? 0.0485); setOne(wsL, "D174", ln.use_override || "N");
      if (v46 && ln.cost_scope) {
        const sc = ln.cost_scope;
        const flag = (k) => (sc[k] === false ? "N" : "Y");
        wsL.getRange("AA4:AH4").values = [[flag("prof"), flag("civ"), flag("cont"), flag("stat"), flag("mkt"), flag("hold"), flag("bond"), flag("cust")]];
      }

      wsL.getRange("K9:IP9").formulas = [Array.from({ length: 240 }, (_, i) => {
        const ov = (ln.base_rate_overrides || {})[String(i + 1)];
        return ov !== undefined && ov !== null ? ov : lcImp.baseRef;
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
        if (f.manual_land_val !== undefined) lnCI[i][5] = shiftCostsRefFormula(f.manual_land_val);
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
        if (f.commence_m !== undefined) lnOR[i][0] = shiftCostsRefFormula(f.commence_m);
        if (f.mature_m !== undefined) lnOR[i][1] = shiftCostsRefFormula(f.mature_m);
        if (f.qps_cover !== undefined) lnOR[i][2] = f.qps_cover;
        if (f.qps_manual_m !== undefined) lnOR[i][3] = shiftCostsRefFormula(f.qps_manual_m);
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
        if (m >= 1 && m <= 240) { finMat[m - 1][0] = fo.interest ?? ""; finMat[m - 1][1] = fo.fees ?? ""; }
      }
      wsL.getRange("D177:E416").formulas = finMat;
      await ctx.sync();

      safeSuspendScreenOnly(app);
      // 5. Lots & Actuals
      setStatus("5/6 Importing Lots & Actuals...");
      const lotsArr = deal.lots || [];
      const aBF = Array.from({ length: dstLotsMax }, () => ["", "", "", "", ""]);
      const aH = Array.from({ length: dstLotsMax }, () => [""]);
      const aJK = Array.from({ length: dstLotsMax }, () => ["", ""]);
      for (let i = 0; i < Math.min(dstLotsMax, lotsArr.length); i++) {
        const r = lotsArr[i];
        aBF[i] = [r[0] ?? "", r[1] ?? "", r[2] ?? "", r[3] ?? "", r[4] ?? ""];
        aH[i][0] = r[5] ?? "";
        aJK[i] = [r[6] ?? "", r[7] ?? ""];
      }
      wsLo.getRange("B8").values = [["All Stages"]];
      wsLo.getRange("C8").values = [["All Sub Stages"]];
      wsLo.getRange("J8").values = [["All Statuses"]];
      try {
        const wsCFReset = ctx.workbook.worksheets.getItem("Cashflow");
        wsCFReset.getRange("C5").values = [["All stages"]];
      } catch (_) {}
      try {
        const wsLiSync = ctx.workbook.worksheets.getItem("Lists");
        const stg50 = Array.from({ length: 50 }, (_, i) => {
          const stObj = (deal.setup.stages || []).find((s) => Number(s.idx) === i + 1);
          return [stObj && stObj.name ? String(stObj.name).trim() : `Stage ${i + 1}`];
        });
        wsLiSync.getRange("AH4:AH53").values = stg50;
      } catch (_) {}
      wsLo.getRange(`10:${dstLotsEnd}`).rowHidden = false;
      wsLo.getRange(`B10:F${dstLotsEnd}`).values = aBF;
      wsLo.getRange(`H10:H${dstLotsEnd}`).values = aH;
      wsLo.getRange(`J10:K${dstLotsEnd}`).values = aJK;

      const actArr = deal.actuals || [];
      const aAct = Array.from({ length: 5000 }, () => ["", "", "", "", "", "", ""]);
      for (let i = 0; i < Math.min(5000, actArr.length); i++) {
        const r = actArr[i];
        const dt = typeof r[1] === "string" && /^\d{4}-\d{2}-\d{2}/.test(r[1]) ? isoToExcelSerial(r[1]) : (r[1] ?? "");
        aAct[i] = [r[0] ?? "", dt, r[2] ?? "", r[3] ?? "", r[4] ?? "", r[5] ?? "", r[6] ?? ""];
      }
      wsA.getRange("C8:I5007").values = aAct;
      await ctx.sync();

      // 5b. JV Waterfall (v39+)
      if (v39 && deal.jv && typeof deal.jv === "object") {
        const wsJV = ctx.workbook.worksheets.getItemOrNullObject("JV Waterfall");
        await ctx.sync();
        if (!wsJV.isNullObject) {
          const jv = deal.jv;
          if (jv.mode === "Equity Waterfall" || jv.mode === "Landowner PDA") wsJV.getRange("D5").values = [[jv.mode]];
          if (jv.party_a_name !== undefined) wsJV.getRange("D6").values = [[String(jv.party_a_name)]];
          if (jv.party_b_name !== undefined) wsJV.getRange("G6").values = [[String(jv.party_b_name)]];
          if (jv.party_a_split !== undefined) wsJV.getRange("D7").values = [[Number(jv.party_a_split)]];
          if (jv.dm_fee_basis !== undefined) wsJV.getRange("D8").values = [[String(jv.dm_fee_basis)]];
          if (jv.dm_fee_rate !== undefined) wsJV.getRange("G8").values = [[Number(jv.dm_fee_rate)]];
          if (jv.tier1_hurdle !== undefined) wsJV.getRange("D11").values = [[Number(jv.tier1_hurdle)]];
          if (jv.tier2_hurdle !== undefined) wsJV.getRange("D12").values = [[Number(jv.tier2_hurdle)]];
          if (jv.tier2_party_a_pct !== undefined) wsJV.getRange("F12").values = [[Number(jv.tier2_party_a_pct)]];
          if (jv.tier3_party_a_pct !== undefined) wsJV.getRange("F13").values = [[Number(jv.tier3_party_a_pct)]];
          if (jv.pda_land_credit !== undefined && jv.pda_land_credit !== null) wsJV.getRange("D15").values = [[Number(jv.pda_land_credit)]];
          else wsJV.getRange("D15").formulas = [["=Funding!E4"]];
          if (jv.pda_priority_floor !== undefined && jv.pda_priority_floor !== null) wsJV.getRange("D16").values = [[Number(jv.pda_priority_floor)]];
          else wsJV.getRange("D16").formulas = [["=D15"]];
          if (jv.pda_residual_a_pct !== undefined) wsJV.getRange("D17").values = [[Number(jv.pda_residual_a_pct)]];
          await ctx.sync();
        }
      }

      // 6. Rebuild Sub-Stage List, Recalc & Visibility Sync (keep Manual calc until after row/col hides!)
      setStatus("6/6 Recalculating & syncing layout...");
      safeSuspendScreenOnly(app);
      await rebuildSubStageListInContext(ctx, true);
      app.calculate(Excel.CalculationType.recalculate);
      await ctx.sync();

      await syncVisibilityInContext(ctx, nStages, nLoans, horizon, escMode);
      await reprotectSheets(ctx, protState);
      app.calculationMode = Excel.CalculationMode.automatic;
      await ctx.sync();
    });

    pendingDeal = null;
    $("import-confirm").classList.add("hidden");
    $("import-val-box")?.classList.add("hidden");
    $("diff-box").classList.add("hidden");
    await refreshDashboard(true);
    setStatus(`Imported ${pendingFileName || "deal"} cleanly in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
  } catch (err) {
    try {
      await Excel.run(async (c2) => {
        c2.workbook.application.calculationMode = Excel.CalculationMode.automatic;
        c2.workbook.application.calculate(Excel.CalculationType.recalculate);
        await c2.sync();
      });
    } catch (_) {}
    setStatus(`Import failed: ${friendlyErr(err)}`, "err");
    await refreshDashboard(true);
  } finally {
    busy = false;
    $("btn-confirm-import").disabled = false;
  }
}

// ---------- 10. ROW & HORIZON VISIBILITY SYNC ----------

function applyHideRuns(ws, vals, startRow) {
  let runStart = null, runHide = null;
  const flush = (endIdx) => {
    if (runStart === null || runHide === null) return;
    ws.getRange(`${startRow + runStart}:${startRow + endIdx}`).rowHidden = runHide;
  };
  for (let i = 0; i < vals.length; i++) {
    const flag = String(vals[i][0] || "").trim().toLowerCase();
    const want = flag === "hide" ? true : flag === "show" ? false : null;
    if (want !== runHide) { flush(i - 1); runStart = want === null ? null : i; runHide = want; }
  }
  flush(vals.length - 1);
}

async function syncSingleSheet(sheetName) {
  if (!inExcel || busy) return;
  const specMap = {
    "Costs": { range: getCostCols().hideRange, startRow: 2 },
    "Revenue": { range: getRevLayout().hideRange, startRow: 7 },
    "Critical Path": isV34CritPath ? { range: "IL1:IL96", startRow: 1 } : { range: "W1:W75", startRow: 1 },
    "Cost Report": { range: "M12:M212", startRow: 12 },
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
      await runWithManualCalc(ctx, async (app, wasManual) => {
        try { ws.protection.unprotect(); } catch (_) {}
        applyHideRuns(ws, rg.values, sp.startRow);
        try { ws.protection.protect(protectOptsFor(sheetName)); } catch (_) {}
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
    });
    setStatus(`${sheetName} rows synced in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
  } catch (err) {
    setStatus(`Sync failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function syncVisibilityInContext(ctx, nStages, nLoans, horizon, escMode = null) {
  const app = ctx.workbook.application;
  const hideSpecs = [
    { sheet: "Costs", range: getCostCols().hideRange, startRow: 2 },
    { sheet: "Revenue", range: getRevLayout().hideRange, startRow: 7 },
    { sheet: "Critical Path", range: isV34CritPath ? "IL1:IL96" : "W1:W75", startRow: 1 },
    { sheet: "Cost Report", range: "M12:M212", startRow: 12 },
    { sheet: "Gantt", range: "IN7:IN265", startRow: 7 },
  ];

  const loaded = hideSpecs.map((sp) => {
    const ws = ctx.workbook.worksheets.getItem(sp.sheet);
    const rg = ws.getRange(sp.range).load("values");
    return { ...sp, ws, rg };
  });
  await ctx.sync();

  safeSuspendScreenOnly(app);
  for (const item of loaded) applyHideRuns(item.ws, item.rg.values, item.startRow);

  const wsL = ctx.workbook.worksheets.getItem("Loans");
  for (const base of [14, 39, 66, 91]) hideBlockRange(wsL, base, nLoans, 20);

  const wsSS = ctx.workbook.worksheets.getItem("Stage Summary");
  hideBlockRange(wsSS, 6, Math.max(1, Math.min(12, nStages)), 12);

  if (isV23ProtoA) {
    const wsSet = ctx.workbook.worksheets.getItem("Setup");
    syncSetupStageRows(wsSet, nStages);
    syncSetupEscCols(wsSet, escMode || selectedEscMode, horizon);
  }

  if (isV34CritPath) {
    const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
    const rM = wsCP.getRange("G17").load("values");
    const rSM = wsCP.getRange("K6").load("values");
    await ctx.sync();
    syncCriticalPathCols(wsCP, nStages, horizon, String(rM.values[0][0] || "Basic"), String(rSM.values[0][0] || "Global"));
  }
  if (isV35Cashflow) {
    const wsCF = ctx.workbook.worksheets.getItem("Cashflow");
    const rCF = wsCF.getRange("C5:E5").load("values");
    await ctx.sync();
    const stgVal = String(rCF.values[0][0] || "All stages").trim();
    const vVal = String(rCF.values[0][2] || "GL").trim();
    if (vVal !== "Line") {
      syncCashflowStageBreakdown(wsCF, stgVal, nStages);
    }
  }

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
    if (h < 240) ws.getRange(`${idxToCol(ms.firstCol + h)}:${idxToCol(ms.firstCol + 239)}`).columnHidden = true;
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
      const rE = wsSet.getRange("L4").load("values");
      const rN = wsL.getRange(getLoanCtrl().nLoans).load("values");
      await ctx.sync();

      const targets = ["Setup", "Costs", "Revenue", "Critical Path", "Cost Report", "Gantt", "Loans", "Stage Summary", "Calc", "Funding", "Cashflow"];
      const reprot = await unprotectSheets(ctx, targets);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        await syncVisibilityInContext(
          ctx,
          Number(rS.values[0][0]) || 10,
          Number(rN.values[0][0]) || 0,
          Number(rH.values[0][0]) || 120,
          String(rE.values[0][0] || "Simple")
        );
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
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

// ---------- 11. QUICK TAB NAVIGATION ----------

async function jumpToSheet(sheetName) {
  if (!inExcel) {
    setActiveContext(sheetName);
    setStatus(`Preview: switched sidebar context to "${sheetName}".`);
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(sheetName).activate();
      await ctx.sync();
    });
    setActiveContext(sheetName);
  } catch (err) {
    setStatus(`Jump failed: ${friendlyErr(err)}`, "err");
  }
}

// ---------- 12. v0.19 AI PROMPT, SCENARIO SNAPSHOTS, LGA WATCHER, LIVE PANELS & CRITICAL PATH ----------

async function copyAiImportPrompt() {
  const prompt = [
    "You are converting an Australian residential land subdivision feasibility (e.g. Estate Master export or QS/OPC schedule) into an xFEASO Deal JSON file compatible with xFEASO importer v1.10.",
    "",
    "Output ONLY valid JSON (no markdown fences, no commentary) using these exact top-level keys:",
    "- meta: { schema_version: \"1.15\", exported_at: \"YYYY-MM-DDTHH:MM:SS\", source_workbook: \"Estate Master import\" }",
    "- setup: { project_name, project_ref?, state (QLD|NSW|VIC|WA|SA|TAS|ACT|NT), lga?, address?, start_date (YYYY-MM-DD), site_area_ha, nda_ha, target_margin (decimal e.g. 0.20), horizon_months (12..240, default 120), project_mode (\"FEASIBILITY\"|\"LIVE\"), num_stages (1..50), cost_esc_rate, cost_esc_start_m, rev_esc_rate, rev_esc_start_m, escalation_mode (\"Simple\"|\"Complex\"), escalation_matrix (optional 6x10 matrix), gst_treatment (\"Taxable Supply (Full GST)\"|\"Margin Scheme\"|\"GST-Free (Going Concern / Farmland)\"), cont_method, cont_rate, stages: [{ idx (1-based), name, lots, nda? }] }",
    "- costs: { land_mode (\"Simple\"|\"Complex\"), land_price_inc_gst, gst_basis: { land, acq, prof, civil, stat, mkt, hold, bond } (each \"Ex GST\"|\"Inc GST\"), selectors: { land, acq, prof_g, prof_r, civil_g, civil_r, stat_g, stat_r, mkt, hold, bond_g, bond_r }, land_tranches: [{ idx, gl, desc, type, pct?, amt?, month }], acq_rows, prof_rows, civil_rows, stat_rows, mkt_rows, hold_rows, bond_rows, contingency: { method, rate, manual_override? } }",
    "  Each cost row in *_rows uses: { idx (1-based), gl, desc, qty_basis (\"Fixed\"|\"Per Lot\"|\"Per m2\"|\"% Rev\" etc.), qty, amt, start_m, span, scurve (\"M\"|\"Q\"|\"A\"|\"S\"|\"DS\"), esc (\"N\"|\"S\"|\"R\"), gst (\"Y\"|\"N\"), fund_stg?, notes? }. Negative amt allowed for ICP credits (use gst: \"N\").",
    "- revenue: { tie_to_lots (false unless lots[] supplied), stages: [{ idx (1-based), lots, avg_size, avg_price, rebate? ($/lot inc GST), presale_m?, settle_m, settle_span, m1_settle_pct?, settle_freq (\"M\"|\"Q\"|\"A\"), esc (\"N\"|\"S\"|\"R\"), gl?, parent_parcel? }], num_superlots, superlots: [{ idx, name, area_ha, price_ex_gst, rebate? ($ ex GST), presale_m?, settle_m, settle_span, settle_freq, esc, gl?, parent_parcel? }] }",
    "- loans: { num_loans (0..20), facilities: [{ idx, name, type, security, limit_test, lcr?, lvr?, fixed_limit?, rate_basis, rate, est_fee_pct?, line_fee_pct? }] }",
    "- critical_path: (optional) { mode (\"Basic\"|\"Detailed\"), sales_rate_mode (\"Global\"|\"By Year\"|\"By Stage\"), qps_link (\"Y\"|\"N\"), qps_lead_mode (\"Auto\"|\"Manual\"), assumptions: {...}, sales_by_year?: [], stage_matrix?: [{ idx, ..., stage_type?: \"Single\"|\"Precinct\" }] }",
    "- jv: (optional, v39+) { mode (\"Equity Waterfall\"|\"Landowner PDA\"), party_a_name, party_b_name, party_a_split, dm_fee_basis (\"None\"|\"% of Net Revenue\"|\"% of Dev Costs\"|\"Fixed ($)\"), dm_fee_rate, tier1_hurdle, tier2_hurdle, tier2_party_a_pct, tier3_party_a_pct, pda_land_credit?, pda_priority_floor?, pda_residual_a_pct }",
    "- lots: (optional, up to 5000 rows) arrays of [Stage, SubStage, LotNo, Area, PriceIncGST, Status, Comments]",
    "- actuals: (optional, up to 5000 rows) arrays of [GL, DateYYYY-MM-DD, Stage, Description, Supplier, Amount, Ref]",
    "",
    "Escalate codes (v33+/v1.6+): \"N\" = No escalation | \"S\" = Escalate to Start (or Pre-sale) then lock flat | \"R\" = Escalate Running across span. Defaults: Revenue \"S\", Costs \"R\", Bonds \"N\".",
    "Rules: Keep revenue avg_price INCLUSIVE of GST. Use exact GL codes from xFEASO GL Codes tab. Keep settle_m + settle_span <= 240.",
  ].join("\n");

  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(prompt);
    } else {
      throw new Error("clipboard unavailable");
    }
    setStatus("Copied AI Import Prompt (Schema v1.10) to clipboard.", "ok");
  } catch (_) {
    try {
      const ta = document.createElement("textarea");
      ta.value = prompt;
      ta.style.position = "fixed";
      ta.style.opacity = "0";
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      document.body.removeChild(ta);
      setStatus("Copied AI Import Prompt (Schema v1.10) to clipboard.", "ok");
    } catch (err) {
      setStatus(`Copy failed: ${friendlyErr(err)}`, "err");
    }
  }
}

function saveNamedScenarioSnap(rawName, rawNotes) {
  const id = `snap_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
  const name = String(rawName || "").trim() || `Scenario ${scenarioSnaps.length + 1} (${currentNStages}stg/${Math.round(selectedHorizon / 12)}y)`;
  const notes = String(rawNotes || "").trim();
  const ts = new Date().toLocaleString("en-AU", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" });
  const snap = {
    id, name, label: name, notes, ts,
    lots: lastKpis.lots, nrv: lastKpis.nrv, costs: lastKpis.costs,
    profit: lastKpis.profit, margin: lastKpis.margin,
    npv: lastKpis.npv || 0, projIrr: lastKpis.projIrr ?? null, irr: lastKpis.irr,
  };
  scenarioSnaps.unshift(snap);
  if (scenarioSnaps.length > 10) scenarioSnaps = scenarioSnaps.slice(0, 10);
  if (!baselineSnapId) {
    baselineSnapId = id;
    try { localStorage.setItem("xfeaso_snap_base_id", baselineSnapId); } catch (_) {}
  }
  try { localStorage.setItem("xfeaso_snaps", JSON.stringify(scenarioSnaps)); } catch (_) {}
  renderKpiDeltas();
  setStatus(`Saved snapshot "${name}".`, "ok");
}

function setBaselineScenarioSnap(id) {
  baselineSnapId = String(id || "");
  try { localStorage.setItem("xfeaso_snap_base_id", baselineSnapId); } catch (_) {}
  renderKpiDeltas();
  setStatus("Updated baseline snapshot for sidebar deltas.", "ok");
}

function deleteScenarioSnap(id) {
  scenarioSnaps = scenarioSnaps.filter((s) => s.id !== id);
  if (baselineSnapId === id) {
    baselineSnapId = scenarioSnaps[0]?.id || "";
    try { localStorage.setItem("xfeaso_snap_base_id", baselineSnapId); } catch (_) {}
  }
  try { localStorage.setItem("xfeaso_snaps", JSON.stringify(scenarioSnaps)); } catch (_) {}
  renderKpiDeltas();
  setStatus("Deleted scenario snapshot.");
}

function renderScenarioSnaps() { pushSettingsSnapshot(); }

function saveScenarioSnap() { saveNamedScenarioSnap("", ""); }

function clearScenarioSnaps() {
  scenarioSnaps = [];
  baselineSnapId = "";
  try { localStorage.removeItem("xfeaso_snaps"); localStorage.removeItem("xfeaso_snap_base_id"); } catch (_) {}
  renderKpiDeltas();
  setStatus("Cleared scenario snapshots.");
}

async function applyJvVisibility(visible) {
  if (!inExcel || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsJV = ctx.workbook.worksheets.getItemOrNullObject("JV Waterfall");
      wsJV.load("isNullObject");
      await ctx.sync();
      if (wsJV.isNullObject) throw new Error("JV Waterfall tab not found (requires v39+).");
      wsJV.visibility = visible ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      if (visible) wsJV.activate();
      await ctx.sync();
    });
    currentJvVisible = visible;
    setStatus(`JV Waterfall tab ${visible ? "shown" : "hidden"}.`, "ok");
  } catch (err) {
    setStatus(`JV toggle failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyLoanSettings(patch) {
  if (!inExcel || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const lc = getLoanCtrl();
      const prot = await unprotectSheets(ctx, ["Loans"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        if (patch.debtPreferred === "Y" || patch.debtPreferred === "N") {
          wsL.getRange(lc.refi).values = [[patch.debtPreferred]];
          currentDebtPreferred = patch.debtPreferred;
        }
        if (Number.isFinite(Number(patch.baseRate))) {
          wsL.getRange(lc.baseRate).values = [[Number(patch.baseRate)]];
          currentBaseRate = Number(patch.baseRate);
        }
        if (patch.costScope && isV46) {
          const sc = patch.costScope;
          const yn = (k) => (sc[k] === false ? "N" : "Y");
          wsL.getRange("AA4:AH4").values = [[yn("prof"), yn("civ"), yn("cont"), yn("stat"), yn("mkt"), yn("hold"), yn("bond"), yn("cust")]];
          currentLoanCostScope = { prof: sc.prof !== false, civ: sc.civ !== false, cont: sc.cont !== false, stat: sc.stat !== false, mkt: sc.mkt !== false, hold: sc.hold !== false, bond: sc.bond !== false, cust: sc.cust !== false };
        }
        if (patch.finOverride === "Y" || patch.finOverride === "N") {
          wsL.getRange("D174").values = [[patch.finOverride]];
          wsL.getRange("172:416").rowHidden = patch.finOverride !== "Y";
          currentFinOverride = patch.finOverride;
        }
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus("Updated Loans & Funding settings.", "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`Loan settings failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

function renderLoanManagerUI() {
  const sel = $("sel-active-loan");
  if (!sel) return;
  const arr = cachedLoanList || [];
  sel.innerHTML = "";
  if (!arr.length) {
    const opt = document.createElement("option");
    opt.value = "1"; opt.textContent = "(No active facilities)";
    sel.appendChild(opt);
    return;
  }
  for (const ln of arr) {
    const opt = document.createElement("option");
    opt.value = String(ln.idx);
    opt.textContent = `Loan ${ln.idx}: ${ln.name || "Untitled"}`;
    sel.appendChild(opt);
  }
  selectedLoanIdx = Math.max(1, Math.min(arr.length, selectedLoanIdx || 1));
  sel.value = String(selectedLoanIdx);
}

async function moveLoanRow(dir) {
  if (!inExcel || busy) return;
  const from = selectedLoanIdx;
  const to = from + dir;
  if (from < 1 || to < 1 || to > currentNLoans || from > currentNLoans) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const prot = await unprotectSheets(ctx, ["Loans"]);
      const pairs = [
        ["C", "I", 13 + from, 13 + to],
        ["N", "N", 13 + from, 13 + to],
        ["Q", "Q", 13 + from, 13 + to],
        ["S", "S", 13 + from, 13 + to],
        ["D", "E", 38 + from, 38 + to],
        ["G", "M", 38 + from, 38 + to],
        ["O", "R", 38 + from, 38 + to],
      ];
      const loaded = pairs.map(([c1, c2, rA, rB]) => ({
        ra: wsL.getRange(`${c1}${rA}:${c2}${rA}`).load("formulas"),
        rb: wsL.getRange(`${c1}${rB}:${c2}${rB}`).load("formulas"),
      }));
      await ctx.sync();
      safeSuspend(ctx.workbook.application);
      for (const p of loaded) {
        const va = p.ra.formulas;
        const vb = p.rb.formulas;
        p.ra.formulas = vb;
        p.rb.formulas = va;
      }
      await ctx.sync();
      await reprotectSheets(ctx, prot);
    });
    selectedLoanIdx = to;
    setStatus(`Moved Loan ${from} to position ${to}.`, "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Move loan failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function cloneSelectedLoan() {
  if (!inExcel || busy) return;
  if (currentNLoans >= 20) { setStatus("Maximum 20 loan facilities reached.", "err"); return; }
  const src = Math.max(1, Math.min(Math.max(1, currentNLoans), selectedLoanIdx));
  const dst = currentNLoans + 1;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const lc = getLoanCtrl();
      const prot = await unprotectSheets(ctx, ["Loans"]);
      const pairs = [
        ["C", "I", 13 + src, 13 + dst],
        ["N", "N", 13 + src, 13 + dst],
        ["Q", "Q", 13 + src, 13 + dst],
        ["S", "S", 13 + src, 13 + dst],
        ["D", "E", 38 + src, 38 + dst],
        ["G", "M", 38 + src, 38 + dst],
        ["O", "R", 38 + src, 38 + dst],
      ];
      const loaded = pairs.map(([c1, c2, rA, rB]) => ({
        ra: wsL.getRange(`${c1}${rA}:${c2}${rA}`).load("formulas"),
        rb: wsL.getRange(`${c1}${rB}:${c2}${rB}`),
      }));
      await ctx.sync();
      safeSuspend(ctx.workbook.application);
      for (const p of loaded) p.rb.formulas = p.ra.formulas;
      wsL.getRange(`C${13 + dst}`).values = [[`${String(loaded[0].ra.formulas[0][0] || `Loan ${src}`)} (Copy)`]];
      wsL.getRange(lc.nLoans).values = [[dst]];
      for (const base of [14, 39, 66, 91]) hideBlockRange(wsL, base, dst, 20);
      await ctx.sync();
      await reprotectSheets(ctx, prot);
    });
    selectedLoanIdx = dst;
    currentNLoans = dst;
    setStatus(`Cloned Loan ${src} as Loan ${dst}.`, "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Clone loan failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function clearSelectedLoan() {
  if (!inExcel || busy || currentNLoans < 1) return;
  const idx = Math.max(1, Math.min(currentNLoans, selectedLoanIdx));
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const prot = await unprotectSheets(ctx, ["Loans"]);
      safeSuspend(ctx.workbook.application);
      wsL.getRange(`C${13 + idx}:I${13 + idx}`).values = [[`Loan ${idx}`, "Construction Loan", "Stage 1", "Lower of LCR and LVR", "Area", "", "Y"]];
      wsL.getRange(`N${13 + idx}`).values = [[""]];
      wsL.getRange(`Q${13 + idx}`).values = [[""]];
      wsL.getRange(`S${13 + idx}`).values = [[""]];
      await ctx.sync();
      await reprotectSheets(ctx, prot);
    });
    setStatus(`Reset Loan ${idx} inputs.`, "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Clear loan failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function autoBuildStageLoans() {
  if (!inExcel || busy) return;
  const stgCnt = Math.min(19, Math.max(1, currentNStages));
  const totalLoans = 1 + stgCnt;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const lc = getLoanCtrl();
      const prot = await unprotectSheets(ctx, ["Loans"]);
      safeSuspend(ctx.workbook.application);
      const topCI = Array.from({ length: 20 }, (_, i) => {
        if (i === 0) return ["Land Facility", "Land loan", "Land (purchase price)", "LVR only", "Area", "", "N"];
        if (i <= stgCnt) {
          const nm = (cachedStageList[i - 1] && cachedStageList[i - 1].name) || `Stage ${i}`;
          return [`Construction - ${nm}`, "Construction Loan", nm, "Lower of LCR and LVR", "Area", "", "Y"];
        }
        return ["", "", "", "", "", "", ""];
      });
      const colN = Array.from({ length: 20 }, (_, i) => [i >= 1 && i <= stgCnt ? 0.75 : ""]);
      const colQ = Array.from({ length: 20 }, (_, i) => [i === 0 ? 0.5 : i <= stgCnt ? 0.65 : ""]);
      const colS = Array.from({ length: 20 }, () => [""]);
      wsL.getRange("C14:I33").formulas = topCI;
      wsL.getRange("N14:N33").formulas = colN;
      wsL.getRange("Q14:Q33").formulas = colQ;
      wsL.getRange("S14:S33").formulas = colS;
      wsL.getRange(lc.nLoans).values = [[totalLoans]];
      for (const base of [14, 39, 66, 91]) hideBlockRange(wsL, base, totalLoans, 20);
      await ctx.sync();
      await reprotectSheets(ctx, prot);
    });
    currentNLoans = totalLoans;
    selectedLoanIdx = 1;
    setStatus(`Built 1 Land + ${stgCnt} Stage Construction Loans.`, "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Auto-build failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function batchAdjustRevenuePrices(pctVal) {
  if (!inExcel || busy) return;
  const pct = Number(pctVal);
  if (!Number.isFinite(pct) || pct === 0 || Math.abs(pct) > 100) {
    setStatus("Enter a non-zero % adjustment between -100 and +100.", "err");
    return;
  }
  const factor = 1 + pct / 100;
  busy = true;
  try {
    let changed = 0;
    await Excel.run(async (ctx) => {
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const prot = await unprotectSheets(ctx, ["Revenue"]);
      const n = Math.max(1, Math.min(50, currentNStages));
      const rg = wsR.getRange(`G7:G${6 + n}`).load(["formulas", "values"]);
      await ctx.sync();
      safeSuspend(ctx.workbook.application);
      const out = rg.formulas.map((r, i) => {
        const f = r[0];
        if (typeof f === "string" && f.startsWith("=")) return [f];
        const v = Number(rg.values[i][0]);
        if (Number.isFinite(v) && v > 0) { changed++; return [Math.round(v * factor)]; }
        return [f];
      });
      if (changed > 0) {
        wsR.getRange(`G7:G${6 + n}`).formulas = out;
        await ctx.sync();
      }
      await reprotectSheets(ctx, prot);
    });
    setStatus(changed > 0 ? `Scaled ${changed} stage avg price${changed === 1 ? "" : "s"} by ${pct > 0 ? "+" : ""}${pct}%.` : "No manual stage prices to scale (turn off Tie to Lots to edit).", changed > 0 ? "ok" : "");
    if (changed > 0) await refreshKpisOnly();
  } catch (err) {
    setStatus(`Price adjust failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyModuleSheetVisibility(sheetName, visible) {
  const allowed = ["Lots", "Standard Fees", "Sensitivity", "Gantt"];
  if (!inExcel || busy || !allowed.includes(sheetName)) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItemOrNullObject(sheetName);
      ws.load("isNullObject");
      await ctx.sync();
      if (ws.isNullObject) throw new Error(`${sheetName} tab not found.`);
      ws.visibility = visible ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      await ctx.sync();
    });
    currentModuleVis[sheetName] = visible;
    setStatus(`${sheetName} tab ${visible ? "shown" : "hidden"}.`, "ok");
  } catch (err) {
    setStatus(`Tab toggle failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applySetupState(stateCode) {
  if (!inExcel || busy) return;
  const st = String(stateCode || "QLD").trim().toUpperCase();
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const prot = await unprotectSheets(ctx, ["Setup"]);
      wsSet.getRange("C7").values = [[st]];
      await ctx.sync();
      await reprotectSheets(ctx, prot);
    });
    currentState = st;
    busy = false;
    await handleSetupStateChange();
    setStatus(`State set to ${st}.`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    busy = false;
    setStatus(`State update failed: ${friendlyErr(err)}`, "err");
  }
}

async function applySetupGstTreat(treat) {
  if (!inExcel || busy) return;
  const val = String(treat || "").trim();
  if (!val) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const su = getSetupLayout();
      const prot = await unprotectSheets(ctx, ["Setup"]);
      wsSet.getRange(`C${su.gstTreat}`).values = [[val]];
      await ctx.sync();
      await reprotectSheets(ctx, prot);
    });
    currentGstTreat = val;
    setStatus(`Acquisition GST set to ${val}.`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`GST treatment update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

function saveHouseDefaults() {
  const payload = {
    savedAt: new Date().toLocaleDateString("en-AU", { day: "2-digit", month: "short", year: "numeric" }),
    targetMargin: currentTargetMargin,
    discRate: currentDiscRate,
    targetIrr: currentTargetIrr,
    rlvIrrBasis: currentRlvIrrBasis,
    contMethod: currentContMethod,
    contCustomCats: currentContCustomCats,
    contCivRate: currentContCivRate,
    resiCommAt: currentResiCommAt,
    resiCommPrePct: currentResiCommPrePct,
    gstBasis: currentGstBasis,
    debtPreferred: currentDebtPreferred,
    baseRate: currentBaseRate,
    loanCostScope: currentLoanCostScope,
  };
  try { localStorage.setItem("xfeaso_house_defaults", JSON.stringify(payload)); } catch (_) {}
  setStatus("Saved current settings as My House Defaults.", "ok");
}

async function applyHouseDefaults() {
  if (!inExcel || busy) return;
  let d = null;
  try { d = JSON.parse(localStorage.getItem("xfeaso_house_defaults") || "null"); } catch (_) {}
  if (!d) { setStatus("No saved House Defaults found.", "err"); return; }
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const prot = await unprotectSheets(ctx, ["Setup", "Costs", "Loans"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        if (Number.isFinite(Number(d.targetMargin))) { wsSet.getRange("C16").values = [[Number(d.targetMargin)]]; currentTargetMargin = Number(d.targetMargin); }
        if (isV43 && Number.isFinite(Number(d.discRate))) { wsSet.getRange("C46").values = [[Number(d.discRate)]]; currentDiscRate = Number(d.discRate); }
        if (isV43 && Number.isFinite(Number(d.targetIrr))) { wsSet.getRange("C47").values = [[Number(d.targetIrr)]]; currentTargetIrr = Number(d.targetIrr); }
        if (isV43 && d.rlvIrrBasis) { wsSet.getRange("C48").values = [[d.rlvIrrBasis]]; currentRlvIrrBasis = d.rlvIrrBasis; }
        if (d.gstBasis && isV24CostGST) {
          const secs = getCostSections();
          for (const k of GST_CATEGORY_KEYS) {
            if (k === "land" && (!isV26MultiLand || selectedLandMode === "Complex")) continue;
            if (d.gstBasis[k]) {
              const b = normGstBasis(d.gstBasis[k]);
              wsC.getRange(secs[k].gstBasisCell).values = [[b]];
              currentGstBasis[k] = b;
            }
          }
        }
        if (d.contMethod && isV27InlineLand) { wsC.getRange("X251").values = [[d.contMethod]]; currentContMethod = d.contMethod; }
        if (d.resiCommAt && isV27InlineLand) { wsC.getRange("E1180").values = [[d.resiCommAt]]; currentResiCommAt = d.resiCommAt; }
        if (isV43 && Number.isFinite(Number(d.resiCommPrePct))) { wsC.getRange("AA1180").values = [[Number(d.resiCommPrePct)]]; currentResiCommPrePct = Number(d.resiCommPrePct); }
        const lc = getLoanCtrl();
        if (d.debtPreferred === "Y" || d.debtPreferred === "N") { wsL.getRange(lc.refi).values = [[d.debtPreferred]]; currentDebtPreferred = d.debtPreferred; }
        if (Number.isFinite(Number(d.baseRate))) { wsL.getRange(lc.baseRate).values = [[Number(d.baseRate)]]; currentBaseRate = Number(d.baseRate); }
        if (isV46 && d.loanCostScope) {
          const yn = (k) => (d.loanCostScope[k] === false ? "N" : "Y");
          wsL.getRange("AA4:AH4").values = [[yn("prof"), yn("civ"), yn("cont"), yn("stat"), yn("mkt"), yn("hold"), yn("bond"), yn("cust")]];
          currentLoanCostScope = { ...d.loanCostScope };
        }
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus("Applied My House Defaults to workbook.", "ok");
    await refreshDashboard(true);
  } catch (err) {
    setStatus(`Apply defaults failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function handleSetupStateChange() {
  if (!inExcel || busy || !isV32Lga) return;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsList = ctx.workbook.worksheets.getItem("Lists");
      const rState = wsSet.getRange("C7").load("values");
      const rLga = wsSet.getRange("C19").load("values");
      const rTbl = wsList.getRange("AW4:AX90").load("values");
      await ctx.sync();

      const st = String(rState.values[0][0] || "").trim().toUpperCase();
      const curLga = String(rLga.values[0][0] || "").trim();
      if (!st) return;

      const stateRows = [];
      for (const row of rTbl.values) {
        const rs = String(row[0] || "").trim().toUpperCase();
        const rl = String(row[1] || "").trim();
        if (rs === st && rl) stateRows.push(rl);
      }
      if (!stateRows.length) return;
      if (curLga && stateRows.some((x) => x.toLowerCase() === curLga.toLowerCase())) return;

      const defLga = stateRows.find((x) => x.toLowerCase().includes("state default")) || stateRows[0];
      const prot = await unprotectSheets(ctx, ["Setup"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsSet.getRange("C19").values = [[defLga]];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
      setStatus(`State changed to ${st} -> reset LGA to "${defLga}".`, "ok");
    });
  } catch (_) {}
}

function fmtExcelSerialDate(v) {
  const n = Number(v);
  if (!Number.isFinite(n) || n < 1000) return String(v || "—");
  const dt = new Date(Date.UTC(1899, 11, 30) + n * 86400000);
  if (isNaN(dt.getTime())) return "—";
  return dt.toLocaleDateString("en-AU", { day: "2-digit", month: "short", year: "2-digit", timeZone: "UTC" });
}

async function refreshLivePanelStatus() {
  if (!inExcel) {
    const cfSel = $("sel-cf-stage");
    if (cfSel) {
      cfSel.innerHTML = `<option value="All stages">All stages</option><option value="Global">Global</option>` +
        cachedStageList.map((s) => `<option value="${escapeHtml(s.name)}">${escapeHtml(s.name)}</option>`).join("");
    }
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");
      const wsCF = ctx.workbook.worksheets.getItem("Cashflow");
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const rCR = wsCR.getRange("D5:D10").load("values");
      const rCF = wsCF.getRange("C5:E5").load("values");
      const rNStg = wsSet.getRange("H20").load("values");
      const rStgHL = wsSet.getRange("H22:L71").load("values");
      await ctx.sync();

      // Self-heal live stage names from Setup!H22:L71 so Cashflow stage dropdown is never stale
      const liveN = Math.max(1, Math.min(50, Number(rNStg.values[0][0]) || currentNStages || 10));
      currentNStages = liveN;
      cachedStageList = Array.from({ length: liveN }, (_, i) => {
        const row = rStgHL.values[i] || [];
        return { idx: i + 1, name: String(row[0] || `Stage ${i + 1}`).trim(), lots: Number(row[4]) || 0 };
      });
      renderStageManagerUI();

      const actM = Number(rCR.values[0][0]) || 0;
      const obSt = rCR.values[1][0];
      const pmSt = rCR.values[4][0];
      const view = String(rCR.values[5][0] || "Categories").trim();

      if ($("cr-act-m")) $("cr-act-m").textContent = String(actM);
      if ($("cr-ob-status")) $("cr-ob-status").textContent = obSt ? fmtExcelSerialDate(obSt) : "Not locked";
      if ($("cr-pm-status")) $("cr-pm-status").textContent = pmSt ? fmtExcelSerialDate(pmSt) : "None";
      if ($("btn-cr-cat")) $("btn-cr-cat").classList.toggle("active", view.toLowerCase() !== "detail");
      if ($("btn-cr-det")) $("btn-cr-det").classList.toggle("active", view.toLowerCase() === "detail");

      const cfSel = $("sel-cf-stage");
      if (cfSel) {
        const curCf = String(rCF.values[0][0] || "All stages").trim();
        const opts = ["All stages", "Global"];
        for (let i = 0; i < currentNStages; i++) {
          opts.push((cachedStageList[i] && cachedStageList[i].name) ? cachedStageList[i].name : `Stage ${i + 1}`);
        }
        cfSel.innerHTML = opts.map((o) => `<option value="${escapeHtml(o)}">${escapeHtml(o)}</option>`).join("");
        const matchOpt = opts.find((o) => o.toLowerCase() === curCf.toLowerCase());
        if (matchOpt) {
          cfSel.value = matchOpt;
        } else {
          // Orphaned Cashflow!C5 filter -> reset cleanly to All stages so UI & sheet agree
          cfSel.value = "All stages";
          try {
            const pCf = await unprotectSheets(ctx, ["Cashflow"]);
            wsCF.getRange("C5").values = [["All stages"]];
            await reprotectSheets(ctx, pCf);
          } catch (_) {}
        }
      }
      if (isV35Cashflow) {
        renderCfViewUI(String(rCF.values[0][2] || "GL").trim());
      }
    });
  } catch (_) {}
}

async function snapshotBudgetSheet(sheetName) {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Saving ${sheetName} snapshot...`);
  try {
    await Excel.run(async (ctx) => {
      const wsBL = ctx.workbook.worksheets.getItem("Budget Lines");
      const wsTgt = ctx.workbook.worksheets.getItem(sheetName);
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const wsRLV = ctx.workbook.worksheets.getItem("RLV");

      const srSnap = getSumRows();
      const rLines = wsBL.getRange("B4:G1178").load("values");
      const rProfit = wsSum.getRange(srSnap.profit).load("values");
      const rMargin = wsSum.getRange(srSnap.margin).load("values");
      const rIrr = wsSum.getRange(srSnap.eqIrr).load("values");
      const rRlv = wsRLV.getRange("E14").load("values");
      const rCost = wsSum.getRange(srSnap.totCosts).load("values");
      const rNrv = wsSum.getRange(srSnap.nrv).load("values");
      await ctx.sync();

      const prot = await unprotectSheets(ctx, [sheetName]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsTgt.getRange("B16:G1190").values = rLines.values;
        wsTgt.getRange("C5:C12").values = [
          [nowExcelSerial()],
          ["xFEASO"],
          [rProfit.values[0][0]],
          [rMargin.values[0][0]],
          [rIrr.values[0][0]],
          [rRlv.values[0][0]],
          [rCost.values[0][0]],
          [rNrv.values[0][0]],
        ];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus(`Saved ${sheetName} in ${((performance.now() - t0) / 1000).toFixed(1)}s`, "ok");
    refreshLivePanelStatus();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Snapshot failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function rollCostReportMonth() {
  if (!inExcel || busy) return;
  await snapshotBudgetSheet("PM Budget");
  if (busy) return;
  busy = true;
  try {
    let nextM = 1;
    await Excel.run(async (ctx) => {
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");
      const rD5 = wsCR.getRange("D5").load("values");
      await ctx.sync();
      nextM = Math.max(1, Math.min(240, (Number(rD5.values[0][0]) || 0) + 1));
      const prot = await unprotectSheets(ctx, ["Cost Report"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCR.getRange("D5").values = [[nextM]];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus(`Rolled Cost Report to Month ${nextM} (PM Budget saved).`, "ok");
    refreshLivePanelStatus();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Roll month failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function setCostReportView(view) {
  if (!inExcel || busy) return;
  const v = view === "Detail" ? "Detail" : "Categories";
  if ($("btn-cr-cat")) $("btn-cr-cat").classList.toggle("active", v === "Categories");
  if ($("btn-cr-det")) $("btn-cr-det").classList.toggle("active", v === "Detail");
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");
      const prot = await unprotectSheets(ctx, ["Cost Report"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCR.getRange("D10").values = [[v]];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    busy = false;
    await syncSingleSheet("Cost Report");
  } catch (err) {
    busy = false;
    setStatus(`View switch failed: ${friendlyErr(err)}`, "err");
  }
}

async function applyActualsRow6Filters() {
  if (!inExcel || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Applying Actuals Row-6 filters...");
  try {
    let shown = 0, total = 0;
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const ws = ctx.workbook.worksheets.getItem("Actuals");
      const rF = ws.getRange("C6:G6").load("values");
      const rData = ws.getRange("B8:I5007").load("values");
      await ctx.sync();

      const fGl = String(rF.values[0][0] || "").trim().toLowerCase();
      const fStg = String(rF.values[0][2] || "").trim().toLowerCase();
      const fSup = String(rF.values[0][4] || "").trim().toLowerCase();

      const flags = [];
      for (let i = 0; i < rData.values.length; i++) {
        const row = rData.values[i];
        const hasAny = row.some((c) => c !== "" && c !== null && c !== undefined);
        if (!hasAny) {
          flags.push(["show"]);
          continue;
        }
        total++;
        const gl = String(row[1] || "").trim().toLowerCase();   // Col C
        const stg = String(row[3] || "").trim().toLowerCase();  // Col E
        const sup = String(row[5] || "").trim().toLowerCase();  // Col G
        const match =
          (!fGl || gl.includes(fGl)) &&
          (!fStg || stg.includes(fStg)) &&
          (!fSup || sup.includes(fSup));
        if (match) shown++;
        flags.push([match ? "show" : "hide"]);
      }

      safeSuspendScreenOnly(app);
      const prot = await unprotectSheets(ctx, ["Actuals"]);
      applyHideRuns(ws, flags, 8);
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    setStatus(`Actuals filtered: ${shown}/${total} rows shown (${((performance.now() - t0) / 1000).toFixed(1)}s)`, "ok");
  } catch (err) {
    setStatus(`Filter failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

function renderCfViewUI(view) {
  const v = ["Category", "GL", "Line"].includes(view) ? view : "GL";
  currentCfView = v;
  if ($("btn-cf-cat")) $("btn-cf-cat").classList.toggle("active", v === "Category");
  if ($("btn-cf-gl")) $("btn-cf-gl").classList.toggle("active", v === "GL");
  if ($("btn-cf-line")) $("btn-cf-line").classList.toggle("active", v === "Line");
  if ($("cf-meta")) $("cf-meta").textContent = `${v} View`;
}

function renderCustomSectionsUI() {
  const wrap = $("cust-sec-wrap");
  if (!wrap) return;
  wrap.classList.toggle("hidden", !isV44);
  if (!isV44) return;
  const active = custSections.filter((s) => s.rows > 0 || (isV45 && (s.stageRows || 0) > 0));
  if ($("cust-sec-cnt")) $("cust-sec-cnt").textContent = `${active.length}/3`;
  if ($("cust-sec-add-row")) $("cust-sec-add-row").classList.toggle("hidden", active.length >= 3);

  const sel = $("sel-cost-sec");
  if (sel) {
    const prev = sel.value;
    [...sel.querySelectorAll("option[data-cust='1']")].forEach((o) => o.remove());
    for (const cs of active) {
      const opt = document.createElement("option");
      opt.value = `cust${cs.idx}`;
      opt.dataset.cust = "1";
      const totR = isV45 ? (cs.rows + (cs.stageRows || 0) * currentNStages) : cs.rows;
      opt.textContent = `${9 + cs.idx}. ${cs.name} (${totR})`;
      sel.appendChild(opt);
    }
    if ([...sel.options].some((o) => o.value === prev)) sel.value = prev;
  }

  const list = $("cust-sec-list");
  if (!list) return;
  list.innerHTML = "";
  for (const cs of active) {
    const row = document.createElement("div");
    row.className = "cust-sec-row";
    const nm = document.createElement("input");
    nm.type = "text"; nm.className = "input"; nm.value = cs.name; nm.maxLength = 40;
    nm.title = "Rename custom cost section";
    nm.addEventListener("change", () => renameCustomCostSection(cs.idx, nm.value));
    const rm = document.createElement("button");
    rm.type = "button"; rm.className = "btn btn-ghost btn-sm btn-fit btn-danger-ghost btn-cust-hide";
    rm.textContent = "Hide"; rm.title = "Hide custom section (set rows to 0)";
    rm.addEventListener("click", () => removeCustomCostSection(cs.idx));
    row.appendChild(nm);
    row.appendChild(rm);
    list.appendChild(row);
  }
}

async function syncCustomSectionsVisibility(ctx, wsC) {
  if (!isV44) return;
  const bases = getCustBases(isV45);
  const sfBases = getSfCustBases(isV45);
  const wsSum = ctx.workbook.worksheets.getItem("Summary");
  const wsCF = ctx.workbook.worksheets.getItem("Cashflow");
  const wsSF = ctx.workbook.worksheets.getItem("Standard Fees");
  const prot = await unprotectSheets(ctx, ["Summary", "Cashflow", "Standard Fees"]);
  if (!isV45) {
    const anyActive = custSections.some((c) => c.rows > 0);
    wsSum.getRange("29:29").rowHidden = !anyActive;
  }
  for (let i = 0; i < 3; i++) {
    const cs = custSections[i];
    const gN = Number(cs?.rows) || 0;
    const sN = isV45 ? (Number(cs?.stageRows) || 0) : 0;
    const on = gN > 0 || sN > 0;
    const b = bases[i];
    const sb = sfBases[i];
    if (isV45) {
      wsSum.getRange(`${35 + i}:${35 + i}`).rowHidden = !on;
      wsC.getRange(`${b}:${b}`).rowHidden = !on;
      wsC.getRange(`${b + 1}:${b + 2}`).rowHidden = true;
      wsC.getRange(`${b + 3}:${b + 3}`).rowHidden = !on;
      wsC.getRange(`${b + 64}:${b + 64}`).rowHidden = !on;
      hideBlockRange(wsC, b + 4, on ? gN : 0, 10);
      hideBlockRange(wsC, b + 14, on ? Math.min(50, sN * currentNStages) : 0, 50);
      wsCF.getRange(`${141 + i}:${141 + i}`).rowHidden = !on;
      wsSF.getRange(`${sb}:${sb}`).rowHidden = !on;
      wsSF.getRange(`${sb + 1}:${sb + 3}`).rowHidden = !on;
      hideBlockRange(wsSF, sb + 4, on ? Math.min(10, gN) : 0, 10);
      hideBlockRange(wsSF, sb + 14, on ? Math.min(50, sN) : 0, 50);
    } else {
      wsC.getRange(`${b}:${b}`).rowHidden = !on;
      wsC.getRange(`${b + 1}:${b + 1}`).rowHidden = true;
      wsC.getRange(`${b + 2}:${b + 2}`).rowHidden = !on;
      wsC.getRange(`${b + 43}:${b + 43}`).rowHidden = !on;
      hideBlockRange(wsC, b + 3, on ? gN : 0, 40);
      wsCF.getRange(`${141 + i}:${141 + i}`).rowHidden = !on;
      wsSF.getRange(`${sb}:${sb}`).rowHidden = !on;
      wsSF.getRange(`${sb + 1}:${sb + 1}`).rowHidden = !on;
      wsSF.getRange(`${sb + 2}:${sb + 2}`).rowHidden = !on;
      hideBlockRange(wsSF, sb + 3, on ? Math.min(40, gN) : 0, 40);
    }
  }
  await reprotectSheets(ctx, prot);
}

async function addCustomCostSection(rawName) {
  if (!inExcel || !isV44 || busy) return;
  const slot = custSections.find((s) => s.rows <= 0 && (!isV45 || (s.stageRows || 0) <= 0));
  if (!slot) { setStatus("All 3 custom cost sections are already active.", "err"); return; }
  const name = String(rawName || "").trim() || `Custom Section ${slot.idx}`;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const prot = await unprotectSheets(ctx, ["Costs"]);
      const b = getCustBases(isV45)[slot.idx - 1];
      wsC.getRange(`D${b}`).values = [[name]];
      wsC.getRange(`C${b + 1}`).values = [[5]];
      if (isV45) wsC.getRange(`C${b + 2}`).values = [[0]];
      slot.name = name;
      slot.rows = 5;
      slot.stageRows = 0;
      currentSelectors[`cust${slot.idx}`] = 5;
      if (isV45) currentSelectors[`cust${slot.idx}_r`] = 0;
      await syncCustomSectionsVisibility(ctx, wsC);
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    if ($("in-cust-name")) $("in-cust-name").value = "";
    renderCustomSectionsUI();
    $("sel-cost-sec").value = `cust${slot.idx}`;
    renderCostMgrState();
    setStatus(`Added section ${9 + slot.idx}: ${name} (5 Global rows).`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`Add custom section failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function renameCustomCostSection(idx, rawName) {
  const slot = custSections[idx - 1];
  const name = String(rawName || "").trim() || `Custom Section ${idx}`;
  if (!slot || !inExcel || !isV44 || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const prot = await unprotectSheets(ctx, ["Costs"]);
      wsC.getRange(`D${getCustBases(isV45)[idx - 1]}`).values = [[name]];
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    slot.name = name;
    renderCustomSectionsUI();
    setStatus(`Renamed custom section to "${name}".`, "ok");
  } catch (err) {
    setStatus(`Rename failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function removeCustomCostSection(idx) {
  const slot = custSections[idx - 1];
  if (!slot || !inExcel || !isV44 || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const prot = await unprotectSheets(ctx, ["Costs"]);
      const b = getCustBases(isV45)[idx - 1];
      wsC.getRange(`C${b + 1}`).values = [[0]];
      if (isV45) wsC.getRange(`C${b + 2}`).values = [[0]];
      slot.rows = 0;
      slot.stageRows = 0;
      currentSelectors[`cust${idx}`] = 0;
      if (isV45) currentSelectors[`cust${idx}_r`] = 0;
      await syncCustomSectionsVisibility(ctx, wsC);
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    if ($("sel-cost-sec").value === `cust${idx}`) $("sel-cost-sec").value = "bond";
    renderCustomSectionsUI();
    renderCostMgrState();
    setStatus(`Hidden custom section "${slot.name}" (values preserved).`, "ok");
    await refreshKpisOnly();
  } catch (err) {
    setStatus(`Hide custom section failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function buildBoardReportSnapshot() {
  return await Excel.run(async (ctx) => {
    const wsSum = ctx.workbook.worksheets.getItem("Summary");
    const wsSet = ctx.workbook.worksheets.getItem("Setup");
    const wsSS = ctx.workbook.worksheets.getItem("Stage Summary");
    const wsCR = ctx.workbook.worksheets.getItem("Cost Report");
    const wsLn = ctx.workbook.worksheets.getItem("Loans");
    const wsSens = ctx.workbook.worksheets.getItem("Sensitivity");

    const v45 = isV45;
    const v46 = isV46;
    const v47 = isV47;
    const rSumD = wsSum.getRange("D6:D7").load("values");
    const rSumMeta10 = wsSum.getRange("E10:H12").load("values");
    const rSumLots = wsSum.getRange("E19:E20").load("values");
    const rSumRev = wsSum.getRange("H18:H24").load("values");
    const rSumCosts = wsSum.getRange(v45 ? "D27:H40" : "D27:H38").load("values");
    const rSumKpi = wsSum.getRange(v45 ? "H43:H46" : "H41:H44").load("values");
    const rSumInst = wsSum.getRange(v45 ? "D59:H64" : "D57:H62").load("values");
    const rSumFund = wsSum.getRange(v45 ? "D50:I54" : "D48:I52").load("values");
    const rPrep = wsSet.getRange("C12").load("values");
    const rSSHead = wsSS.getRange("F24").load("values");
    const rSS = wsSS.getRange("B6:K24").load("values");
    const rCR = wsCR.getRange("B10:K32").load("values");
    const rLnN = wsLn.getRange(getLoanCtrl(v46).nLoans).load("values");
    const rLnTop = wsLn.getRange("C14:T33").load("values");
    const rLnBot = wsLn.getRange("D39:X58").load("values");
    const rSensHdr = wsSens.getRange("D19:J19").load("values");
    const rSensRows = wsSens.getRange("B20:J26").load("values");
    await ctx.sync();

    const lots = (Number(rSumLots.values[0][0]) || 0) + (Number(rSumLots.values[1][0]) || 0);
    const grossRev = Number(rSumRev.values[0][0]) || 0;         // H18
    const sellingCosts = Number(rSumRev.values[3][0]) || 0;     // H21
    const gstPaid = Number(rSumRev.values[5][0]) || 0;          // H23
    const totalRevAfterGst = Number(rSumRev.values[6][0]) || 0; // H24
    const costMat = rSumCosts.values;
    const totCostIdx = v45 ? 13 : 11;
    const totalCosts = Number(costMat[totCostIdx][4]) || 0;
    const costLines = [];
    for (let i = 0; i < totCostIdx; i++) {
      const lbl = String(costMat[i][0] || "").trim();
      const val = Number(costMat[i][4]) || 0;
      const isCust = v45 && i >= 8 && i <= 10;
      costLines.push({ label: lbl || (isCust ? `Custom ${i - 7}` : ""), total: val, custom: isCust, alwaysShow: !isCust });
    }

    const eqPeak = Number(rSumFund.values[0][5]) || 0;
    const landPeak = Number(rSumFund.values[1][5]) || 0;
    const conPeak = Number(rSumFund.values[2][5]) || 0;
    const totDebtPeak = Number(rSumFund.values[4][5]) || 0;
    const peakBars = [
      { label: "Total Peak Debt", value: totDebtPeak, color: "#1E3A8A" },
      { label: "Peak Developer Equity", value: eqPeak, color: "#15803D" },
      { label: "Peak Construction Debt", value: conPeak, color: "#0369A1" },
      { label: "Peak Land Debt", value: landPeak, color: "#B45309" },
    ];

    const instLabels = [
      "RLV (Target IRR)", "Project IRR (Unlevered)", "Project NPV (Unlevered)",
      "Benefit-Cost Ratio (BCR)", "Cashflow Breakeven", "Peak Gearing (Debt/Cost)"
    ];
    const inst = rSumInst.values.map((r, i) => {
      const v = r[4];
      let disp = "—";
      if (v !== null && v !== undefined && v !== "") {
        const n = Number(v);
        if (i === 0 || i === 2) disp = Number.isFinite(n) ? fmtCurrency(n) : String(v);
        else if (i === 1 || i === 5) disp = Number.isFinite(n) ? `${(n * 100).toFixed(1)}%` : String(v);
        else if (i === 3) disp = Number.isFinite(n) ? `${n.toFixed(2)}x` : String(v);
        else disp = String(v);
      }
      return { label: instLabels[i] || String(r[0] || ""), value: disp };
    });

    // Stage Summary exact columns: B=stage#, C=name, D=lots, E=avgPrice, F=window, G=netRev, H=costs, I=finance, J=contribution, K=$/lot
    const stageRows = [];
    for (const r of rSS.values) {
      const nm = String(r[1] || "").trim();
      if (!nm) continue;
      const isTot = nm.toUpperCase().includes("SUBTOTAL") || nm.toUpperCase().includes("RECONCILED");
      stageRows.push({
        name: nm,
        lots: Number(r[2]) || 0,
        avgPrice: Number(r[3]) || 0,
        window: String(r[4] || ""),
        netRev: Number(r[5]) || 0,
        costs: Number(r[6]) || 0,
        finance: Number(r[7]) || 0,
        profit: Number(r[8]) || 0,
        isTotal: isTot,
      });
    }

    const varRows = [];
    for (const r of rCR.values) {
      const lbl = String(r[0] || r[1] || "").trim();
      if (!lbl || lbl.startsWith("Category")) continue;
      const orig = Number(r[2]) || 0;
      const prev = Number(r[3]) || 0;
      const curr = Number(r[4]) || 0;
      if (Math.abs(orig) < 0.5 && Math.abs(curr) < 0.5 && Math.abs(prev) < 0.5) continue;
      varRows.push({
        label: lbl, orig, prev, curr,
        varOrig: Number(r[5]) || (curr - orig),
        varPrev: Number(r[6]) || (curr - prev),
        actuals: Number(r[7]) || 0,
        isTotal: lbl.toUpperCase().includes("TOTAL"),
      });
    }

    // Loans exact columns: top C14:T33 (C=name[0], D=type[1], T=limit[17]); bot D39:X58 (D=rateType[0], F=allInRate[2], T=peak[16], V=interest[18], W=fees[19], X=term[20])
    const nLoans = Number(rLnN.values[0][0]) || 0;
    const loans = [];
    for (let i = 0; i < Math.min(20, nLoans); i++) {
      const top = rLnTop.values[i];
      const bot = rLnBot.values[i];
      const name = String(top[0] || "").trim();
      const lim = Number(top[17]) || 0;
      if (!name && lim <= 0) continue;
      loans.push({
        slot: i + 1,
        name: name || `Loan ${i + 1}`,
        type: String(top[1] || ""),
        rateType: String(bot[0] || ""),
        rate: Number(bot[2]) || 0,
        limit: lim,
        peak: Number(bot[16]) || 0,
        interestFees: (Number(bot[18]) || 0) + (Number(bot[19]) || 0),
        term: String(bot[20] || "—"),
      });
    }

    const sensCols = rSensHdr.values[0].map((v) => {
      const n = Number(v);
      return Number.isFinite(n) ? `${n > 0 ? "+" : ""}${(n * 100).toFixed(0)}%` : String(v || "");
    });
    const sensRows = [];
    for (const r of rSensRows.values) {
      const n = Number(r[0]);
      if (r[0] === "" || r[0] === null) continue;
      sensRows.push({
        lbl: Number.isFinite(n) ? `${n > 0 ? "+" : ""}${(n * 100).toFixed(0)}%` : String(r[0]),
        vals: r.slice(2, 9),
      });
    }

    let reportBrand = null;
    try { const rawB = localStorage.getItem("xfeaso_report_branding"); if (rawB) reportBrand = JSON.parse(rawB); } catch (_) {}

    return {
      meta: {
        template: `v${v47 ? "47" : v46 ? "46" : v45 ? "45" : "44"}`,
        projectName: String(rSumD.values[0][0] || "Untitled Project"),
        location: String(rSumD.values[1][0] || ""),
        preparedBy: String(rPrep.values[0][0] || ""),
        timespan: String(rSumMeta10.values[0][0] || ""),
        siteText: String(rSumMeta10.values[0][3] || ""),
        gstTreatment: String(rSumMeta10.values[2][0] || ""),
        lots,
        stages: currentNStages,
      },
      kpis: {
        lots, grossRev, sellingCosts, gstPaid, totalRevAfterGst, totalCosts,
        netProfit: Number(rSumKpi.values[0][0]) || 0,
        devMargin: Number(rSumKpi.values[1][0]) || 0,
        rlv: rSumKpi.values[2][0],
        eqIrr: Number(rSumKpi.values[3][0]) || 0,
        projIrr: Number(rSumInst.values[1][4]) || 0,
      },
      costLines, peakBars, inst,
      stageRecon: String(rSSHead.values[0][0] || ""),
      stageRows, varRows, loans,
      sensitivity: { cols: sensCols, rows: sensRows },
      branding: reportBrand,
      scenarios: scenarioSnaps,
      baselineSnapId,
    };
  });
}

let reportDialogObj = null;
async function openBoardReportDialog() {
  if (!inExcel) { setStatus("Open inside Excel to generate the Board Report Pack.", "err"); return; }
  setStatus("Building Board Report Pack snapshot...");
  try {
    const snap = await buildBoardReportSnapshot();
    try { localStorage.setItem("xfeaso_board_report_snapshot", JSON.stringify(snap)); } catch (_) {}
    const baseUrl = window.location.href.split("?")[0].replace(/[^/]*$/, "");
    const dlgUrl = `${baseUrl}report.html?v=${encodeURIComponent(SIDEBAR_VERSION)}`;
    Office.context.ui.displayDialogAsync(dlgUrl, { height: 86, width: 82, displayInIframe: false }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        setStatus(`Could not open Board Report Pack: ${res.error?.message || "popup blocked"}`, "err");
        return;
      }
      reportDialogObj = res.value;
      reportDialogObj.addEventHandler(Office.EventType.DialogMessageReceived, () => {
        try { reportDialogObj.close(); } catch (_) {}
        reportDialogObj = null;
      });
      setStatus("Board Report Pack opened. Click Print / Save PDF.", "ok");
    });
  } catch (err) {
    setStatus(`Board Report failed: ${friendlyErr(err)}`, "err");
  }
}

function syncCashflowStageBreakdown(wsCF, stageVal, nStages) {
  if (isV44) {
    for (let i = 0; i < 3; i++) {
      wsCF.getRange(`${141 + i}:${141 + i}`).rowHidden = !(custSections[i] && custSections[i].rows > 0);
    }
  }
  const stgStart = isV36CfLayout ? 455 : 405;
  const stgEnd = isV36CfLayout ? 706 : 656;
  const isAll = String(stageVal || "All stages").trim().toLowerCase() === "all stages";
  if (!isAll) {
    wsCF.getRange(`${stgStart}:${stgEnd}`).rowHidden = true;
    return;
  }
  const active = Math.max(1, Math.min(50, Number(nStages) || currentNStages || 10));
  const lastVis = (stgStart + 1) + active * 5;
  wsCF.getRange(`${stgStart}:${lastVis}`).rowHidden = false;
  if (lastVis < stgEnd) wsCF.getRange(`${lastVis + 1}:${stgEnd}`).rowHidden = true;
}

async function applyCashflowView(view) {
  const v = ["Category", "GL", "Line"].includes(view) ? view : "GL";
  const wasLine = currentCfView === "Line";
  renderCfViewUI(v);
  if (!inExcel || !isV35Cashflow || busy) return;
  busy = true;
  const t0 = performance.now();
  const lnHdrStart = isV36CfLayout ? 150 : 660;
  const lnDataStart = isV36CfLayout ? 152 : 662;
  const lnDataEnd = isV36CfLayout ? 451 : 961;
  const stgStart = isV36CfLayout ? 455 : 405;
  const stgEnd = isV36CfLayout ? 706 : 656;
  setStatus(v === "Line" ? "Building grouped Line-Item Cashflow above Funding..." : `Switching Cashflow to ${v} view...`);
  try {
    let infoMsg = "";
    await Excel.run(async (ctx) => {
      const wsCF = ctx.workbook.worksheets.getItem("Cashflow");
      const rC5 = wsCF.getRange("C5").load("values");
      const prot = await unprotectSheets(ctx, ["Cashflow"]);

      const resetLineBlock = () => {
        const rng = wsCF.getRange(`B${lnDataStart}:IP${lnDataEnd}`);
        rng.clear(Excel.ClearApplyTo.contents);
        wsCF.getRange(`B${lnDataStart}:I${lnDataEnd}`).format.fill.clear();
        wsCF.getRange(`B${lnDataStart}:IP${lnDataEnd}`).format.font.bold = false;
      };

      if (v === "Category") {
        await ctx.sync();
        const stgVal = String(rC5.values[0][0] || "All stages").trim();
        await runWithManualCalc(ctx, async (a, wasManual) => {
          wsCF.getRange("E5").values = [["Category"]];
          if (wasLine) resetLineBlock();
          wsCF.getRange(`${lnHdrStart}:${lnDataEnd}`).rowHidden = true;
          wsCF.getRange("14:24").rowHidden = false;
          wsCF.getRange("25:144").rowHidden = true;
          syncCashflowStageBreakdown(wsCF, stgVal, currentNStages);
          if (wasManual) a.calculate(Excel.CalculationType.recalculate);
        });
        infoMsg = `Cashflow set to Category view (${((performance.now() - t0) / 1000).toFixed(1)}s)`;
      } else if (v === "GL") {
        const rC = wsCF.getRange("C25:C144").load("values");
        const rI = wsCF.getRange("I25:I144").load("values");
        const rJ = wsCF.getRange("J25:J144").load("values");
        await ctx.sync();
        const stgVal = String(rC5.values[0][0] || "All stages").trim();

        const flags = Array.from({ length: 120 }, () => ["hide"]);
        let hdrIdx = -1, hdrHasData = false;
        for (let i = 0; i < 120; i++) {
          const lbl = String(rC.values[i][0] || "").trim();
          const gl = String(rJ.values[i][0] || "").trim();
          const tot = Number(rI.values[i][0]) || 0;
          if (!gl && lbl) {
            if (hdrIdx >= 0 && hdrHasData) flags[hdrIdx][0] = "show";
            hdrIdx = i;
            hdrHasData = false;
          } else if (gl) {
            if (Math.abs(tot) > 0.5) {
              flags[i][0] = "show";
              hdrHasData = true;
            }
          }
        }
        if (hdrIdx >= 0 && hdrHasData) flags[hdrIdx][0] = "show";

        await runWithManualCalc(ctx, async (a, wasManual) => {
          wsCF.getRange("E5").values = [["GL"]];
          if (wasLine) resetLineBlock();
          wsCF.getRange(`${lnHdrStart}:${lnDataEnd}`).rowHidden = true;
          wsCF.getRange("14:16").rowHidden = false;
          wsCF.getRange("17:19").rowHidden = true;
          wsCF.getRange("20:20").rowHidden = false;
          wsCF.getRange("21:24").rowHidden = true;
          applyHideRuns(wsCF, flags, 25);
          syncCashflowStageBreakdown(wsCF, stgVal, currentNStages);
          if (wasManual) a.calculate(Excel.CalculationType.recalculate);
        });
        infoMsg = `Cashflow set to GL view (${((performance.now() - t0) / 1000).toFixed(1)}s)`;
      } else {
        // Grouped Line View: Stage -> Category -> Line Items + Stage Net Subtotal, ABOVE Funding, blank zeros!
        const wsCa = ctx.workbook.worksheets.getItem("Calc");
        const wsSetCf = ctx.workbook.worksheets.getItem("Setup");
        const rNLive = wsSetCf.getRange("H20").load("values");
        const rHLive = wsSetCf.getRange("H22:L71").load("values");
        const rRev = wsCa.getRange("B10:J109").load("values");
        const rCost = wsCa.getRange("B132:J1091").load("values");
        const rBond = wsCa.getRange("B1315:J1614").load("values");
        const rAcq = wsCa.getRange("B1620:J1637").load("values");
        await ctx.sync();
        const liveNStg = Math.max(1, Math.min(50, Number(rNLive.values[0][0]) || currentNStages || 10));
        currentNStages = liveNStg;
        cachedStageList = Array.from({ length: liveNStg }, (_, i) => {
          const rw = rHLive.values[i] || [];
          return { idx: i + 1, name: String(rw[0] || `Stage ${i + 1}`).trim(), lots: Number(rw[4]) || 0 };
        });

        const stgVal = String(rC5.values[0][0] || "All stages").trim();
        const isAll = stgVal.toLowerCase() === "all stages";
        const isGlob = stgVal.toLowerCase() === "global";
        let targetIdx = -1;
        if (!isAll && !isGlob) {
          const hit = cachedStageList.findIndex((s) => String(s.name || "").trim().toLowerCase() === stgVal.toLowerCase());
          targetIdx = hit >= 0 ? hit + 1 : -1;
        }
        const matchStage = (stgNum) => isAll || (isGlob ? stgNum <= 0 : stgNum === targetIdx);

        const CAT_ORDER = ["REV", "SL", "ACQ", "PROF", "CIVIL", "STAT", "MKT", "HOLD", "BOND"];
        const CAT_LABEL = {
          REV: "Revenue",
          SL: "Superlots",
          ACQ: "Acquisition Costs",
          PROF: "Professional Fees",
          CIVIL: "Civil & Landscaping",
          STAT: "Statutory Fees",
          MKT: "Marketing & Selling",
          HOLD: "Land Holding Costs",
          BOND: "Bonds",
        };
        const mapCatKey = (raw, fallback) => {
          const u = String(raw || fallback || "").toUpperCase();
          if (u.startsWith("PROF")) return "PROF";
          if (u.startsWith("CIV")) return "CIVIL";
          if (u.startsWith("STAT")) return "STAT";
          if (u.startsWith("MKT") || u.startsWith("MARK")) return "MKT";
          if (u.startsWith("HOLD")) return "HOLD";
          if (u.startsWith("BOND")) return "BOND";
          if (u.startsWith("ACQ")) return "ACQ";
          if (u.startsWith("REV")) return "REV";
          if (u.startsWith("SL") || u.startsWith("SUP")) return "SL";
          return fallback || "PROF";
        };

        // Group by stage number (0 = Global, 1..50 = Stage s) -> category key -> items[]
        const stageMap = new Map();
        const addItem = (stgNum, catKey, calcRow, sign, gl) => {
          if (!stageMap.has(stgNum)) stageMap.set(stgNum, new Map());
          const cm = stageMap.get(stgNum);
          if (!cm.has(catKey)) cm.set(catKey, []);
          cm.get(catKey).push({ catKey, calcRow, sign, gl });
        };

        for (let i = 0; i < rRev.values.length; i++) {
          const tot = Number(rRev.values[i][7]) || 0;
          const stgNum = i < 50 ? i + 1 : 0;
          if (Math.abs(tot) > 0.5 && matchStage(stgNum)) {
            addItem(stgNum, i < 50 ? "REV" : "SL", 10 + i, 1, "");
          }
        }
        const scanCosts = (vals, startRow, fallback) => {
          for (let i = 0; i < vals.length; i++) {
            const row = vals[i];
            const stgNum = Math.max(0, Number(row[2]) || 0);
            const rawStg = Number(row[2]);
            const tot = Number(row[7]) || 0;
            if (Number.isFinite(rawStg) && rawStg >= 0 && Math.abs(tot) > 0.5 && matchStage(stgNum)) {
              addItem(stgNum, mapCatKey(row[0], fallback), startRow + i, -1, String(row[8] || "").trim());
            }
          }
        };
        scanCosts(rAcq.values, 1620, "ACQ");
        scanCosts(rCost.values, 132, "PROF");
        scanCosts(rBond.values, 1315, "BOND");

        const stgKeys = Array.from(stageMap.keys()).sort((a, b) => a - b);
        const rows = [];
        let lineCount = 0;
        for (const sk of stgKeys) {
          if (rows.length >= 298) break;
          const stgName = sk === 0
            ? "GLOBAL / PROJECT-WIDE"
            : `${(cachedStageList[sk - 1] && cachedStageList[sk - 1].name) ? cachedStageList[sk - 1].name : `Stage ${sk}`}`.toUpperCase();
          rows.push({ kind: "stg", label: stgName });
          const stgFirstRow = lnDataStart + rows.length; // 1-based sheet row of first content row in stage
          const cm = stageMap.get(sk);
          for (const ck of CAT_ORDER) {
            const list = cm.get(ck);
            if (!list || list.length === 0) continue;
            if (rows.length >= 299) break;
            rows.push({ kind: "cat", label: `  ${CAT_LABEL[ck] || ck}` });
            for (const it of list) {
              if (rows.length >= 299) break;
              rows.push({ kind: "line", ...it });
              lineCount++;
            }
          }
          const stgLastRow = lnDataStart + rows.length - 1;
          if (rows.length < 300 && stgLastRow >= stgFirstRow) {
            rows.push({ kind: "sub", label: sk === 0 ? "  Global Net Cash Flow" : `  ${stgName} Net Cash Flow`, r1: stgFirstRow, r2: stgLastRow });
          }
          if (rows.length < 300) rows.push({ kind: "gap" });
        }

        const colLetters = [];
        for (let c = 11; c <= 250; c++) colLetters.push(idxToCol(c));
        const blank240 = Array(240).fill("");
        const styleOps = [];

        await runWithManualCalc(ctx, async (a, wasManual) => {
          wsCF.getRange("E5").values = [["Line"]];
          resetLineBlock();
          wsCF.getRange("14:144").rowHidden = true;
          wsCF.getRange(`${stgStart}:${stgEnd}`).rowHidden = true;
          if (rows.length > 0) {
            const outB = [], outC = [], outI = [], outJ = [], outM = [];
            for (let k = 0; k < rows.length; k++) {
              const rw = rows[k];
              const tr = lnDataStart + k;
              if (rw.kind === "stg") {
                outB.push([""]); outC.push([rw.label]); outI.push([""]); outJ.push([""]); outM.push(blank240);
                styleOps.push({ tr, kind: "stg" });
              } else if (rw.kind === "cat") {
                outB.push([""]); outC.push([rw.label]); outI.push([""]); outJ.push([""]); outM.push(blank240);
                styleOps.push({ tr, kind: "cat" });
              } else if (rw.kind === "line") {
                const pfx = rw.sign < 0 ? "-" : "";
                outB.push([CAT_LABEL[rw.catKey] || rw.catKey]);
                outC.push([`=Calc!C${rw.calcRow}`]);
                outI.push([`=SUM(K${tr}:IP${tr})`]);
                outJ.push([rw.gl]);
                outM.push(colLetters.map((cl) => `=${pfx}Calc!${cl}${rw.calcRow}`));
              } else if (rw.kind === "sub") {
                outB.push([""]); outC.push([rw.label]); outI.push([`=SUM(I${rw.r1}:I${rw.r2})`]); outJ.push([""]);
                outM.push(colLetters.map((cl) => `=SUM(${cl}${rw.r1}:${cl}${rw.r2})`));
                styleOps.push({ tr, kind: "sub" });
              } else {
                outB.push([""]); outC.push([""]); outI.push([""]); outJ.push([""]); outM.push(blank240);
              }
            }
            const lastR = lnDataStart + rows.length - 1;
            wsCF.getRange(`B${lnDataStart}:B${lastR}`).values = outB;
            wsCF.getRange(`C${lnDataStart}:C${lastR}`).formulas = outC;
            wsCF.getRange(`I${lnDataStart}:I${lastR}`).formulas = outI;
            wsCF.getRange(`J${lnDataStart}:J${lastR}`).values = outJ;
            wsCF.getRange(`K${lnDataStart}:IP${lastR}`).formulas = outM;
            wsCF.getRange(`K${lnDataStart}:IP${lastR}`).numberFormat = Array.from({ length: rows.length }, () => Array(240).fill('$#,##0;($#,##0);""'));
            for (const op of styleOps) {
              if (op.kind === "stg") {
                const rBI = wsCF.getRange(`B${op.tr}:I${op.tr}`);
                rBI.format.fill.color = "#EAEAE6";
                rBI.format.font.bold = true;
              } else if (op.kind === "cat") {
                const rBI = wsCF.getRange(`B${op.tr}:I${op.tr}`);
                rBI.format.fill.color = "#F7F7F5";
                rBI.format.font.bold = true;
              } else if (op.kind === "sub") {
                wsCF.getRange(`C${op.tr}:IP${op.tr}`).format.font.bold = true;
              }
            }
            wsCF.getRange(`${lnHdrStart}:${lastR}`).rowHidden = false;
            if (lastR < lnDataEnd) wsCF.getRange(`${lastR + 1}:${lnDataEnd}`).rowHidden = true;
          } else {
            wsCF.getRange(`C${lnDataStart}`).values = [["No active non-zero lines for this stage filter."]];
            wsCF.getRange(`${lnHdrStart}:${lnDataStart}`).rowHidden = false;
            wsCF.getRange(`${lnDataStart + 1}:${lnDataEnd}`).rowHidden = true;
          }
          if (wasManual) a.calculate(Excel.CalculationType.recalculate);
        });
        infoMsg = `Line view grouped ${lineCount} active lines across ${stgKeys.length} stage group(s) in ${((performance.now() - t0) / 1000).toFixed(1)}s`;
      }

      await reprotectSheets(ctx, prot);
    });
    setStatus(infoMsg, "ok");
  } catch (err) {
    setStatus(`Cashflow view switch failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyCashflowStageFilter(val) {
  if (!inExcel || busy) return;
  busy = true;
  const v = String(val || "All stages");
  let activeView = currentCfView;
  try {
    await Excel.run(async (ctx) => {
      const wsCF = ctx.workbook.worksheets.getItem("Cashflow");
      const rE5 = isV35Cashflow ? wsCF.getRange("E5").load("values") : null;
      const prot = await unprotectSheets(ctx, ["Cashflow"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCF.getRange("C5").values = [[v]];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      if (isV35Cashflow) {
        activeView = String(rE5.values[0][0] || "GL").trim();
        if (activeView !== "Line") {
          safeSuspendScreenOnly(ctx.workbook.application);
          syncCashflowStageBreakdown(wsCF, v, currentNStages);
        }
      }
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    if (isV35Cashflow && activeView === "Line") {
      busy = false;
      await applyCashflowView("Line");
      return;
    }
    setStatus(`Cashflow filter set to "${v}".`, "ok");
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Cashflow filter failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 13. v0.19 CRITICAL PATH MODES, SALES CURVES & QPS EQUITY NEXUS ----------

function renderCpControlsUI() {
  const isDet = String(cpMode || "Basic").toLowerCase() === "detailed";
  const sm = String(cpSalesMode || "Global");
  const isQps = String(cpQpsLink || "N").toUpperCase() === "Y";
  const isAuto = String(cpQpsLeadMode || "Auto").toLowerCase() !== "manual";

  if ($("cp-meta")) $("cp-meta").textContent = isDet ? "Detailed" : "Basic";
  if ($("btn-cp-basic")) $("btn-cp-basic").classList.toggle("active", !isDet);
  if ($("btn-cp-detailed")) $("btn-cp-detailed").classList.toggle("active", isDet);
  if ($("btn-cp-sr-global")) $("btn-cp-sr-global").classList.toggle("active", sm === "Global");
  if ($("btn-cp-sr-year")) $("btn-cp-sr-year").classList.toggle("active", sm === "By Year");
  if ($("btn-cp-sr-stage")) $("btn-cp-sr-stage").classList.toggle("active", sm === "By Stage");
  if ($("btn-cp-reset-stg")) $("btn-cp-reset-stg").classList.toggle("hidden", !isDet);
  if ($("btn-cp-qps-off")) $("btn-cp-qps-off").classList.toggle("active", !isQps);
  if ($("btn-cp-qps-on")) $("btn-cp-qps-on").classList.toggle("active", isQps);
  if ($("cp-qps-wrap")) $("cp-qps-wrap").classList.toggle("hidden", !isQps);
  if ($("btn-cp-qps-auto")) $("btn-cp-qps-auto").classList.toggle("active", isAuto);
  if ($("btn-cp-qps-man")) $("btn-cp-qps-man").classList.toggle("active", !isAuto);
  if ($("btn-cp-align-qps")) $("btn-cp-align-qps").classList.toggle("hidden", !isAuto);
  if ($("btn-cp-reset-qps")) $("btn-cp-reset-qps").classList.toggle("hidden", !isAuto);
}

function syncCriticalPathCols(wsCP, nStages, horizon, mode, salesMode) {
  // NEVER hide cols B:U (indices 2..21)! Manage extra stage/year columns V:BC (22..55).
  const isDet = String(mode || "Basic").toLowerCase() === "detailed";
  const isYr = String(salesMode || "Global") === "By Year";
  const hYrs = Math.max(1, Math.min(20, Math.ceil((Number(horizon) || 120) / 12)));
  const maxVisibleCol = isDet
    ? Math.max(21, 5 + Math.max(1, Math.min(50, Number(nStages) || 10)))
    : (isYr ? Math.max(21, 5 + hYrs) : 21);
  // Ensure V (22)..maxVisibleCol shown, maxVisibleCol+1..BC (55) hidden
  if (maxVisibleCol >= 22) {
    wsCP.getRange(`V:${idxToCol(Math.min(55, maxVisibleCol))}`).columnHidden = false;
  }
  if (maxVisibleCol < 55) {
    wsCP.getRange(`${idxToCol(Math.max(22, maxVisibleCol + 1))}:BC`).columnHidden = true;
  }
}

async function refreshCriticalPathPanel() {
  if (!inExcel || !isV34CritPath) {
    renderCpControlsUI();
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const rG15 = wsCP.getRange("G15").load("values");
      const rG17 = wsCP.getRange("G17").load("values");
      const rK6 = wsCP.getRange("K6").load("values");
      const rK15 = wsCP.getRange("K15").load("values");
      const rS6 = wsCP.getRange("S6:S9").load("values");
      await ctx.sync();

      cpQpsLink = String(rG15.values[0][0] || "N").trim().toUpperCase() === "Y" ? "Y" : "N";
      cpMode = String(rG17.values[0][0] || "Basic").trim().toLowerCase() === "detailed" ? "Detailed" : "Basic";
      cpSalesMode = String(rK6.values[0][0] || "Global").trim() || "Global";
      cpQpsLeadMode = String(rK15.values[0][0] || "Auto").trim().toLowerCase() === "manual" ? "Manual" : "Auto";
      renderCpControlsUI();

      if ($("cp-bn-stage")) $("cp-bn-stage").textContent = String(rS6.values[0][0] || "—");
      if ($("cp-bn-finish")) $("cp-bn-finish").textContent = String(rS6.values[1][0] || "—");
      if ($("cp-bn-counts")) $("cp-bn-counts").textContent = String(rS6.values[3][0] || "—");
      const drvEl = $("cp-bn-driver");
      if (drvEl) {
        const drv = String(rS6.values[2][0] || "—");
        drvEl.textContent = drv;
        drvEl.className = "badge " + (
          drv === "Sales-Led" ? "drv-sales" :
          drv === "QPS-Gated" ? "drv-qps" :
          drv === "Construction-Led" ? "drv-const" :
          drv === "DA-Gated" ? "drv-da" : "badge-muted"
        );
      }
    });
  } catch (_) {}
}

async function applyCriticalPathMode(mode) {
  const m = mode === "Detailed" ? "Detailed" : "Basic";
  cpMode = m;
  renderCpControlsUI();
  if (!inExcel || !isV34CritPath || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Switching Critical Path to ${m} mode...`);
  try {
    await Excel.run(async (ctx) => {
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const prot = await unprotectSheets(ctx, ["Critical Path"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCP.getRange("G17").values = [[m]];
        if (m === "Basic" && cpSalesMode === "By Stage") {
          wsCP.getRange("K6").values = [["Global"]];
          cpSalesMode = "Global";
        }
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      const rV = wsCP.getRange("IL1:IL96").load("values");
      await ctx.sync();
      safeSuspendScreenOnly(ctx.workbook.application);
      applyHideRuns(wsCP, rV.values, 1);
      syncCriticalPathCols(wsCP, currentNStages, selectedHorizon, m, cpSalesMode);
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    setStatus(`Critical Path set to ${m} mode (${((performance.now() - t0) / 1000).toFixed(1)}s)`, "ok");
    refreshCriticalPathPanel();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Critical Path mode switch failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyCriticalPathSalesMode(sm) {
  const want = ["Global", "By Year", "By Stage"].includes(sm) ? sm : "Global";
  cpSalesMode = want;
  if (want === "By Stage" && cpMode !== "Detailed") cpMode = "Detailed";
  renderCpControlsUI();
  if (!inExcel || !isV34CritPath || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus(`Setting Sales Rate Mode to ${want}...`);
  try {
    await Excel.run(async (ctx) => {
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const prot = await unprotectSheets(ctx, ["Critical Path"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCP.getRange("K6").values = [[want]];
        if (want === "By Stage") wsCP.getRange("G17").values = [["Detailed"]];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      const rV = wsCP.getRange("IL1:IL96").load("values");
      await ctx.sync();
      safeSuspendScreenOnly(ctx.workbook.application);
      applyHideRuns(wsCP, rV.values, 1);
      syncCriticalPathCols(wsCP, currentNStages, selectedHorizon, cpMode, want);
      await reprotectSheets(ctx, prot);
      await ctx.sync();
    });
    setStatus(`Sales Rate Mode set to ${want} (${((performance.now() - t0) / 1000).toFixed(1)}s)`, "ok");
    refreshCriticalPathPanel();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Sales Rate Mode failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyCriticalPathQpsLink(yn) {
  const v = yn === "Y" ? "Y" : "N";
  cpQpsLink = v;
  renderCpControlsUI();
  if (!inExcel || !isV34CritPath || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const prot = await unprotectSheets(ctx, ["Critical Path"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCP.getRange("G15").values = [[v]];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus(v === "Y" ? "Civil start now linked to Loans QPS." : "Civil start reverted to % pre-sold.", "ok");
    refreshCriticalPathPanel();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`QPS link toggle failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyCriticalPathQpsLeadMode(lm) {
  const v = lm === "Manual" ? "Manual" : "Auto";
  cpQpsLeadMode = v;
  renderCpControlsUI();
  if (!inExcel || !isV34CritPath || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const prot = await unprotectSheets(ctx, ["Critical Path"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCP.getRange("K15").values = [[v]];
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus(`QPS Lead-In Mode set to ${v}.`, "ok");
    refreshCriticalPathPanel();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`QPS lead-in mode failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function resetCriticalPathStageMatrix() {
  if (!inExcel || !isV34CritPath || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const defaults = ["=Prog_Rate", "=Prog_Pct", "=Prog_DA", "=Prog_Buf", "=Prog_CT", "=Prog_CS", "=Prog_PF", "=Prog_SF", "=Prog_QPSLead"];
      if (isV40) defaults.push("Single");
      const mat = Array.from({ length: defaults.length }, (_, ri) => Array.from({ length: 50 }, () => defaults[ri]));
      const prot = await unprotectSheets(ctx, ["Critical Path"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCP.getRange(isV40 ? "F27:BC36" : "F27:BC35").formulas = mat;
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus("Reset all Detailed stage assumptions to Global links.", "ok");
    refreshCriticalPathPanel();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Reset failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function alignCriticalPathQpsNexus() {
  if (!inExcel || !isV34CritPath || busy) return;
  busy = true;
  const t0 = performance.now();
  setStatus("Solving exact QPS Equity Nexus across active loans...");
  try {
    let alignedCount = 0;
    const summaryParts = [];
    await Excel.run(async (ctx) => {
      const app = ctx.workbook.application;
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const wsLn = ctx.workbook.worksheets.getItem("Loans");
      const wsFn = ctx.workbook.worksheets.getItem("Funding");
      const wsCa = ctx.workbook.worksheets.getItem("Calc");
      const prot = await unprotectSheets(ctx, ["Critical Path"]);

      await runWithManualCalc(ctx, async () => {
        wsCP.getRange("G15").values = [["Y"]];
        wsCP.getRange("K15").values = [["Auto"]];
      });
      cpQpsLink = "Y";
      cpQpsLeadMode = "Auto";

      let prevLead = Array.from({ length: 50 }, () => null);
      for (let pass = 0; pass < 3; pass++) {
        const rLnIQ = wsLn.getRange("IQ14:IS33").load("values");
        const rLnMT = wsLn.getRange("M14:T33").load("values");
        const rLnK = wsLn.getRange("K39:K58").load("values");
        const rCpK = wsCP.getRange("K40:K89").load("values");
        const rCpO = wsCP.getRange("O40:O89").load("values");
        const rCivD = wsCa.getRange("D432:D731").load("values");
        const rCivK = wsCa.getRange("K432:IP731").load("values");
        const loanInScope = [];
        for (let l = 0; l < 20; l++) {
          const rowInScope = 176 + l * 13;
          loanInScope.push(wsFn.getRange(`K${rowInScope}:IP${rowInScope}`).load("values"));
        }
        await ctx.sync();

        // Build stage -> monthly civil spend vectors
        const civByStage = new Map();
        for (let i = 0; i < rCivD.values.length; i++) {
          const stg = Number(rCivD.values[i][0]);
          if (stg >= 1 && stg <= 50) {
            let vec = civByStage.get(stg);
            if (!vec) { vec = new Float64Array(240); civByStage.set(stg, vec); }
            const row = rCivK.values[i];
            for (let m = 0; m < 240; m++) vec[m] += Number(row[m]) || 0;
          }
        }

        const outLead = Array.from({ length: 50 }, () => [""]);
        let changed = false;
        alignedCount = 0;
        summaryParts.length = 0;

        for (let l = 0; l < 20; l++) {
          const sec = String(rLnIQ.values[l][0] || "").trim();
          const stg = Number(rLnIQ.values[l][1]);
          const qpsM = Number(rLnIQ.values[l][2]);
          if (sec !== "S" || !(stg >= 1 && stg <= 50) || !(qpsM > 0)) continue;

          const costBase = Number(rLnMT.values[l][0]) || 0; // M
          const limit = Number(rLnMT.values[l][7]) || 0;    // T
          const eqInRaw = rLnK.values[l][0];
          const eqInPct = (eqInRaw === "" || eqInRaw === null) ? 1 : Math.min(1, Math.max(0, Number(eqInRaw) || 0));
          const eqReq = eqInPct * Math.max(0, costBase - limit);

          const civStart = Math.max(1, Math.min(240, Number(rCpK.values[stg - 1][0]) || 1));
          const civSpan = Math.max(1, Math.min(120, Number(rCpO.values[stg - 1][0]) || 1));

          const fnRow = loanInScope[l].values[0];
          let preCivSpend = 0;
          for (let m = 0; m < civStart - 1; m++) preCivSpend += Math.max(0, Number(fnRow[m]) || 0);
          const remEq = Math.max(0, eqReq - preCivSpend);

          const cVec = civByStage.get(stg) || new Float64Array(240);
          let cumCiv = 0, k = 0;
          for (let t = 0; t < civSpan - 1; t++) {
            const mIdx = civStart - 1 + t;
            if (mIdx >= 240) break;
            cumCiv += Math.max(0, cVec[mIdx] || 0);
            if (cumCiv <= remEq) k = t + 1;
            else break;
          }
          const lead = Math.max(0, Math.min(civSpan - 1, k));
          outLead[stg - 1][0] = lead;
          alignedCount++;
          summaryParts.push(`S${stg}:${lead}m`);
          if (prevLead[stg - 1] !== lead) changed = true;
          prevLead[stg - 1] = lead;
        }

        await runWithManualCalc(ctx, async (a, wasManual) => {
          wsCP.getRange("M105:M154").values = outLead;
          if (wasManual) a.calculate(Excel.CalculationType.recalculate);
        });
        if (!changed) break;
      }

      await reprotectSheets(ctx, prot);
    });
    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(alignedCount > 0 ? `Aligned ${alignedCount} stage(s) (${summaryParts.slice(0, 5).join(", ")}) in ${sec}s` : "No active stage construction loans with QPS > 0 found.", alignedCount > 0 ? "ok" : "");
    refreshCriticalPathPanel();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`QPS Nexus align failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function clearCriticalPathQpsAlign() {
  if (!inExcel || !isV34CritPath || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const prot = await unprotectSheets(ctx, ["Critical Path"]);
      await runWithManualCalc(ctx, async (app, wasManual) => {
        wsCP.getRange("M105:M154").values = Array.from({ length: 50 }, () => [""]);
        if (wasManual) app.calculate(Excel.CalculationType.recalculate);
      });
      await reprotectSheets(ctx, prot);
    });
    setStatus("Cleared exact QPS align — using live Equity Nexus formula.", "ok");
    refreshCriticalPathPanel();
    refreshKpisOnly();
  } catch (err) {
    setStatus(`Clear failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 14. v0.23 INLINE KPI DELTAS & COMMAND PALETTE (Ctrl+K) ----------

function renderKpiDeltas() {
  const base = Array.isArray(scenarioSnaps) && scenarioSnaps.length > 0
    ? (scenarioSnaps.find((s) => s.id && s.id === baselineSnapId) || scenarioSnaps[0])
    : null;
  const setD = (id, text, cls, title) => {
    const el = $(id);
    if (!el) return;
    if (!base || !text) { el.classList.add("hidden"); el.textContent = ""; return; }
    el.textContent = text;
    el.title = title || `vs ${base.name || "Snapshot 1"}`;
    el.className = "kpi-delta mono" + (cls ? ` ${cls}` : "");
  };
  if (!base) {
    ["kpi-nrv-delta", "kpi-costs-delta", "kpi-profit-delta", "kpi-margin-delta", "kpi-irr-delta"].forEach((id) => setD(id, ""));
    return;
  }
  const fmtDM = (diff, higherBetter) => {
    if (!Number.isFinite(diff) || Math.abs(diff) < 500) return { t: "", c: "" };
    const sign = diff > 0 ? "+" : "-";
    const cls = (diff > 0) === higherBetter ? "good" : "bad";
    const abs = Math.abs(diff);
    return { t: `${sign}$${abs >= 1e6 ? (abs / 1e6).toFixed(1) + "M" : Math.round(abs / 1e3) + "k"}`, c: cls };
  };
  const fmtDPp = (diff) => {
    if (!Number.isFinite(diff) || Math.abs(diff) < 0.0005) return { t: "", c: "" };
    return { t: `${diff > 0 ? "+" : ""}${(diff * 100).toFixed(1)}pp`, c: diff > 0 ? "good" : "bad" };
  };
  const dN = fmtDM(lastKpis.nrv - (Number(base.nrv) || 0), true);
  const dC = fmtDM(lastKpis.costs - (Number(base.costs) || 0), false);
  const dP = fmtDM(lastKpis.profit - (Number(base.profit) || 0), true);
  const dM = fmtDPp(lastKpis.margin - (Number(base.margin) || 0));
  const dI = (lastKpis.irr !== null && Number.isFinite(Number(base.irr))) ? fmtDPp(lastKpis.irr - Number(base.irr)) : { t: "", c: "" };
  const ref = `vs ${base.label || "Snap 1"}`;
  setD("kpi-nrv-delta", dN.t, dN.c, ref);
  setD("kpi-costs-delta", dC.t, dC.c, ref);
  setD("kpi-profit-delta", dP.t, dP.c, ref);
  setD("kpi-margin-delta", dM.t, dM.c, ref);
  setD("kpi-irr-delta", dI.t, dI.c, ref);
}

async function jumpToCostSection(secKey) {
  const hdrRows = isV27InlineLand
    ? { land: 3, acq: 125, prof: 256, civil: 563, stat: 870, mkt: 1177, hold: 1213, bond: 1250 }
    : { land: 3, acq: 34, prof: 67, civil: 374, stat: 681, mkt: 988, hold: 1024, bond: 1061 };
  const targetRow = hdrRows[secKey] || 3;
  $("sel-cost-sec").value = secKey;
  renderCostMgrState();
  if (!inExcel) {
    setActiveContext("Costs");
    setStatus(`Preview: jumped to Costs section "${secKey}" (row ${targetRow}).`);
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      wsC.activate();
      wsC.getRange(`${getCostCols().glCol}${targetRow}`).select();
      await ctx.sync();
    });
    setActiveContext("Costs");
  } catch (err) {
    setStatus(`Jump to section failed: ${friendlyErr(err)}`, "err");
  }
}

function getCommandItems() {
  const sheets = ["Summary","Setup","Costs","Revenue","Standard Fees","Critical Path","Loans","Lots","Stage Summary","JV Waterfall","Cashflow","Sensitivity","Chart","Gantt","GL Codes","User Guide","Actuals","Cost Report"];
  const items = sheets.map((sn) => ({ label: `Go to ${sn}`, cat: "Tab", run: () => jumpToSheet(sn) }));
  const costSecs = getCostSections();
  for (const [k, sp] of Object.entries(costSecs)) {
    items.push({
      label: `Cost Section: ${sp.label}`,
      cat: "Costs",
      run: () => jumpToCostSection(k),
    });
  }
  items.push(
    { label: "Open Settings & Preferences", cat: "Action", run: () => openPreferencesDialog("model") },
    { label: "Open Import / Export Settings", cat: "Action", run: () => openPreferencesDialog("io") },
    { label: "Solve Residual Land Value (RLV)", cat: "Action", run: () => solveRLV() },
    { label: "Import Deal JSON...", cat: "Action", run: () => { $("import-modal")?.classList.remove("hidden"); } },
    { label: "Export Deal JSON", cat: "Action", run: () => exportDealJSON() },
    { label: "Board Report Pack (PDF)", cat: "Action", run: () => openBoardReportDialog() },
    { label: "Scenarios & Snapshots", cat: "Action", run: () => openPreferencesDialog("scenarios") },
    { label: "Loans & Funding Settings", cat: "Action", run: () => openPreferencesDialog("loans") },
    { label: "Copy AI Import Prompt (Schema v1.14)", cat: "Action", run: () => copyAiImportPrompt() },
    { label: "Toggle Delivery Tracking (Actuals & Cost Report)", cat: "Action", run: () => applyProjectMode(String(selectedMode).toUpperCase() === "LIVE" ? "FEASIBILITY" : "LIVE") },
    { label: "Link Standard Fees -> Costs", cat: "Action", run: () => openPreferencesDialog("links") },
    { label: "Link Timing from Critical Path", cat: "Action", run: () => linkTimingFromCriticalPath("all") },
    { label: "Sync All Rows & Columns", cat: "Action", run: () => syncLayoutOnly() },
    { label: "Reconcile Stage Renames (Lots & Filters)", cat: "Action", run: () => handleSetupStageRename() },
    { label: "Refresh Dashboard & Checks", cat: "Action", run: () => refreshDashboard() }
  );
  return items;
}

function renderCommandList() {
  const q = String($("cmd-input")?.value || "").trim().toLowerCase();
  const all = getCommandItems();
  cmdMatches = q ? all.filter((it) => it.label.toLowerCase().includes(q) || it.cat.toLowerCase().includes(q)) : all;
  if (cmdSelIdx >= cmdMatches.length) cmdSelIdx = 0;
  const list = $("cmd-list");
  if (!list) return;
  list.innerHTML = "";
  if (cmdMatches.length === 0) {
    list.innerHTML = `<div class="hint-text" style="padding:10px;">No matching commands.</div>`;
    return;
  }
  cmdMatches.forEach((it, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "cmd-item" + (idx === cmdSelIdx ? " active" : "");
    btn.innerHTML = `<span>${escapeHtml(it.label)}</span><span class="cmd-cat">${escapeHtml(it.cat)}</span>`;
    btn.addEventListener("click", () => { closeCommandPalette(); it.run(); });
    list.appendChild(btn);
  });
}

function openCommandPalette() {
  const bg = $("cmd-palette");
  if (!bg) return;
  bg.classList.remove("hidden");
  cmdSelIdx = 0;
  const inp = $("cmd-input");
  if (inp) { inp.value = ""; renderCommandList(); setTimeout(() => inp.focus(), 10); }
}

function closeCommandPalette() {
  $("cmd-palette")?.classList.add("hidden");
}

function wireCommandPalette() {
  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
      e.preventDefault();
      if ($("cmd-palette")?.classList.contains("hidden")) openCommandPalette();
      else closeCommandPalette();
    }
  });
  $("cmd-palette")?.addEventListener("click", (e) => {
    if (e.target === $("cmd-palette")) closeCommandPalette();
  });
  $("cmd-input")?.addEventListener("input", () => { cmdSelIdx = 0; renderCommandList(); });
  $("cmd-input")?.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { e.preventDefault(); closeCommandPalette(); }
    else if (e.key === "ArrowDown") { e.preventDefault(); cmdSelIdx = Math.min(cmdMatches.length - 1, cmdSelIdx + 1); renderCommandList(); }
    else if (e.key === "ArrowUp") { e.preventDefault(); cmdSelIdx = Math.max(0, cmdSelIdx - 1); renderCommandList(); }
    else if (e.key === "Enter" && cmdMatches[cmdSelIdx]) {
      e.preventDefault();
      const chosen = cmdMatches[cmdSelIdx];
      closeCommandPalette();
      chosen.run();
    }
  });
}

// ---------- 15. v0.25 PRE-IMPORT VALIDATOR, JV WATERFALL & SMART CSV ACTUALS ----------

function validateDealJson(deal) {
  const errors = [];
  const warnings = [];
  if (!deal || typeof deal !== "object") return { errors: ["JSON root must be an object."], warnings };
  for (const req of ["setup", "costs", "revenue"]) {
    if (!deal[req] || typeof deal[req] !== "object") errors.push(`Missing required section: "${req}"`);
  }
  const st = deal.setup || {};
  const validStates = new Set(["QLD", "NSW", "VIC", "WA", "SA", "TAS", "ACT", "NT"]);
  if (st.state && !validStates.has(String(st.state).trim().toUpperCase())) {
    errors.push(`Invalid AU state "${st.state}" (expected QLD/NSW/VIC/WA/SA/TAS/ACT/NT).`);
  }
  if (st.horizon_months !== undefined && st.horizon_months !== null) {
    const h = Number(st.horizon_months);
    if (!Number.isFinite(h) || h < 12 || h > 240) errors.push(`horizon_months (${st.horizon_months}) must be 12..240.`);
  }
  const nStg = Number(st.num_stages ?? (st.stages || []).length);
  if (!Number.isFinite(nStg) || nStg < 1 || nStg > 50) errors.push(`num_stages (${st.num_stages}) must be 1..50.`);
  const seenNames = new Set();
  for (const sg of st.stages || []) {
    const nm = String(sg?.name || "").trim().toLowerCase();
    if (!nm) continue;
    if (seenNames.has(nm)) errors.push(`Duplicate stage name: "${sg.name}".`);
    seenNames.add(nm);
  }
  if (Array.isArray(deal.lots) && deal.lots.length > 5000) errors.push(`lots has ${deal.lots.length} rows (max 5,000).`);
  if (Array.isArray(deal.actuals) && deal.actuals.length > 5000) errors.push(`actuals has ${deal.actuals.length} rows (max 5,000).`);

  const validEsc = new Set(["Y", "N", "S", "R", ""]);
  const validSc = new Set(["Y", "N", "M", "Q", "A", "S", "DS", ""]);
  const cs = deal.costs || {};
  for (const arrKey of ["acq_rows", "prof_rows", "civil_rows", "stat_rows", "mkt_rows", "hold_rows", "bond_rows"]) {
    const rows = Array.isArray(cs[arrKey]) ? cs[arrKey] : [];
    for (const r of rows) {
      if (!r || typeof r !== "object") continue;
      if (r.esc !== undefined && r.esc !== null && typeof r.esc === "string" && !r.esc.startsWith("=")) {
        const ec = r.esc.trim().toUpperCase();
        if (!validEsc.has(ec)) warnings.push(`${arrKey}[${r.idx}] unknown esc "${r.esc}"`);
      }
      if (r.scurve !== undefined && r.scurve !== null && typeof r.scurve === "string" && !r.scurve.startsWith("=")) {
        const sc = r.scurve.trim().toUpperCase();
        if (!validSc.has(sc)) warnings.push(`${arrKey}[${r.idx}] unknown scurve "${r.scurve}"`);
      }
    }
  }
  const rv = deal.revenue || {};
  for (const sg of rv.stages || []) {
    if (sg?.esc && typeof sg.esc === "string" && !sg.esc.startsWith("=")) {
      if (!validEsc.has(sg.esc.trim().toUpperCase())) warnings.push(`revenue.stages[${sg.idx}] unknown esc "${sg.esc}"`);
    }
  }
  if (deal.jv && deal.jv.mode !== undefined) {
    if (!["Equity Waterfall", "Landowner PDA"].includes(String(deal.jv.mode))) {
      errors.push(`Invalid jv.mode "${deal.jv.mode}" (expected Equity Waterfall or Landowner PDA).`);
    }
  }
  return { errors, warnings };
}

function fmtMult(v) {
  const n = Number(v);
  return Number.isFinite(n) && n !== 0 ? `${n.toFixed(2)}x` : "—";
}

async function refreshJvPanel() {
  if (!inExcel || !isV39) {
    $("jv-mode-meta").textContent = inExcel ? "v39+ Only" : "Preview";
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItemOrNullObject("JV Waterfall");
      await ctx.sync();
      if (ws.isNullObject) {
        $("jv-mode-meta").textContent = "Tab missing";
        return;
      }
      const rCfg = ws.getRange("D5:G6").load("values");
      const rSum = ws.getRange("E30:G34").load("values");
      await ctx.sync();
      const mode = String(rCfg.values[0][0] || "Equity Waterfall");
      const pA = String(rCfg.values[1][0] || "Party A");
      const pB = String(rCfg.values[1][3] || "Party B");
      $("jv-mode-meta").textContent = mode;
      $("btn-jv-eq").classList.toggle("active", mode === "Equity Waterfall");
      $("btn-jv-pda").classList.toggle("active", mode === "Landowner PDA");
      $("jv-party-a-lbl").textContent = pA.length > 12 ? pA.slice(0, 11) + "…" : pA;
      $("jv-party-b-lbl").textContent = pB.length > 12 ? pB.slice(0, 11) + "…" : pB;
      const sv = rSum.values;
      $("jv-sum-tot-np").textContent = fmtCurrency(sv[0][0]);
      $("jv-sum-a-np").textContent = fmtCurrency(sv[0][1]);
      $("jv-sum-b-np").textContent = fmtCurrency(sv[0][2]);
      $("jv-sum-tot-em").textContent = fmtMult(sv[2][0]);
      $("jv-sum-a-em").textContent = fmtMult(sv[2][1]);
      $("jv-sum-b-em").textContent = fmtMult(sv[2][2]);
      $("jv-sum-tot-irr").textContent = typeof sv[3][0] === "number" ? fmtPct(sv[3][0]) : String(sv[3][0] || "n/a");
      $("jv-sum-a-irr").textContent = typeof sv[3][1] === "number" ? fmtPct(sv[3][1]) : String(sv[3][1] || "n/a");
      $("jv-sum-b-irr").textContent = typeof sv[3][2] === "number" ? fmtPct(sv[3][2]) : String(sv[3][2] || "n/a");
      const chk = String(sv[4][0] || "");
      const badge = $("jv-recon-badge");
      badge.textContent = chk === "RECONCILED" ? "RECONCILED" : (chk || "—");
      badge.className = "badge " + (chk === "RECONCILED" ? "badge-ok" : "badge-warn");
    });
  } catch (err) {
    setStatus(`JV refresh failed: ${friendlyErr(err)}`, "err");
  }
}

async function applyJvMode(mode) {
  if (!inExcel || !isV39 || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItemOrNullObject("JV Waterfall");
      await ctx.sync();
      if (ws.isNullObject) throw new Error("JV Waterfall tab not found (requires v39+).");
      try { ws.protection.unprotect(); } catch (_) {}
      ws.getRange("D5").values = [[mode]];
      await ctx.sync();
    });
    await refreshJvPanel();
    setStatus(`JV Waterfall mode set to ${mode}.`, "ok");
  } catch (err) {
    setStatus(`JV mode update failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

async function applyJvPreset(preset) {
  if (!inExcel || !isV39 || busy) return;
  busy = true;
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItemOrNullObject("JV Waterfall");
      await ctx.sync();
      if (ws.isNullObject) throw new Error("JV Waterfall tab not found (requires v39+).");
      try { ws.protection.unprotect(); } catch (_) {}
      if (preset === "8020") {
        ws.getRange("D5").values = [["Equity Waterfall"]];
        ws.getRange("D6").values = [["Capital Partner (LP)"]];
        ws.getRange("G6").values = [["Developer (GP)"]];
        ws.getRange("D7").values = [[0.8]];
        ws.getRange("D11").values = [[0.12]];
        ws.getRange("D12").values = [[0.2]];
        ws.getRange("F12").values = [[0.7]];
        ws.getRange("F13").values = [[0.5]];
      } else if (preset === "5050") {
        ws.getRange("D5").values = [["Equity Waterfall"]];
        ws.getRange("D6").values = [["Partner A"]];
        ws.getRange("G6").values = [["Partner B"]];
        ws.getRange("D7").values = [[0.5]];
        ws.getRange("D11").values = [[0.08]];
        ws.getRange("D12").values = [[0.18]];
        ws.getRange("F12").values = [[0.5]];
        ws.getRange("F13").values = [[0.5]];
      } else if (preset === "pda") {
        ws.getRange("D5").values = [["Landowner PDA"]];
        ws.getRange("D6").values = [["Landowner"]];
        ws.getRange("G6").values = [["Developer"]];
        ws.getRange("D15").formulas = [["=Funding!E4"]];
        ws.getRange("D16").formulas = [["=D15"]];
        ws.getRange("D17").values = [[0.5]];
      }
      await ctx.sync();
    });
    await refreshJvPanel();
    const lbl = preset === "8020" ? "80/20 Institutional" : preset === "5050" ? "50/50 Equal JV" : "Landowner PDA";
    setStatus(`Applied JV preset: ${lbl}.`, "ok");
  } catch (err) {
    setStatus(`JV preset failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
  }
}

function parseCsvRfc4180(text) {
  const rows = [];
  let row = [], cur = "", inQ = false;
  const s = String(text || "").replace(/^\uFEFF/, "");
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (inQ) {
      if (ch === '"' && s[i + 1] === '"') { cur += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cur += ch;
    } else if (ch === '"') {
      inQ = true;
    } else if (ch === ",") {
      row.push(cur); cur = "";
    } else if (ch === "\r" && s[i + 1] === "\n") {
      row.push(cur); rows.push(row); row = []; cur = ""; i++;
    } else if (ch === "\n" || ch === "\r") {
      row.push(cur); rows.push(row); row = []; cur = "";
    } else {
      cur += ch;
    }
  }
  if (cur.length > 0 || row.length > 0) { row.push(cur); rows.push(row); }
  return rows.filter((r) => r.some((c) => String(c || "").trim() !== ""));
}

const CSV_FIELDS = [
  { key: "gl", label: "GL Code", rx: /^(gl|account\s*code|cost\s*code|acct|code)$/i },
  { key: "date", label: "Date", rx: /(date|trans.*date|posting|invoice\s*date)/i },
  { key: "stage", label: "Stage", rx: /(stage|tracking|job|phase|precinct)/i },
  { key: "desc", label: "Description", rx: /(desc|memo|narrative|detail|line\s*item)/i },
  { key: "supplier", label: "Supplier", rx: /(supplier|vendor|contact|payee|name|contractor)/i },
  { key: "amount", label: "Amount", rx: /(amount|total|net|debit|ex.*gst|value|cost)/i },
  { key: "ref", label: "Reference", rx: /(ref|invoice\s*n|inv|doc|voucher|po\s*n)/i },
];

function detectCsvMapping(headers) {
  const map = {};
  const used = new Set();
  for (const f of CSV_FIELDS) {
    let hit = -1;
    for (let i = 0; i < headers.length; i++) {
      if (used.has(i)) continue;
      if (f.rx.test(String(headers[i] || "").trim())) { hit = i; break; }
    }
    if (hit < 0 && f.key === "gl") {
      for (let i = 0; i < headers.length; i++) {
        if (!used.has(i) && /account/i.test(String(headers[i] || ""))) { hit = i; break; }
      }
    }
    map[f.key] = hit;
    if (hit >= 0) used.add(hit);
  }
  const hStr = headers.join(" ").toLowerCase();
  const fmt = (hStr.includes("contact") && hStr.includes("invoice number")) ? "Xero"
    : (hStr.includes("card id") || hStr.includes("memo/payee")) ? "MYOB"
    : (hStr.includes("cost code") && hStr.includes("job")) ? "Jobpac"
    : "Generic CSV";
  return { map, fmt };
}

function parseCsvAmount(raw) {
  let s = String(raw || "").trim();
  if (!s) return 0;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) { neg = true; s = s.slice(1, -1); }
  s = s.replace(/[$,\s]/g, "");
  const n = parseFloat(s);
  if (!Number.isFinite(n)) return 0;
  return neg ? -n : n;
}

function parseCsvDateToSerial(raw) {
  const s = String(raw || "").trim();
  if (!s) return "";
  let iso = "";
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    iso = s.slice(0, 10);
  } else {
    const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (m) {
      let d = parseInt(m[1], 10), mo = parseInt(m[2], 10), y = parseInt(m[3], 10);
      if (y < 100) y += 2000;
      if (mo > 12 && d <= 12) { const t = d; d = mo; mo = t; }
      iso = `${y}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    }
  }
  if (!iso) return s;
  return isoToExcelSerial(iso);
}

async function stageActualsCsvFile(file) {
  const reader = new FileReader();
  reader.onload = async () => {
    try {
      const rows = parseCsvRfc4180(String(reader.result || ""));
      if (rows.length < 2) {
        setStatus("CSV file must include a header row and at least 1 data row.", "err");
        return;
      }
      const headers = rows[0].map((h) => String(h || "").trim());
      const dataRows = rows.slice(1);
      const { map, fmt } = detectCsvMapping(headers);
      let glSet = new Set();
      if (inExcel) {
        try {
          await Excel.run(async (ctx) => {
            const wsGL = ctx.workbook.worksheets.getItem("GL Codes");
            const rGL = wsGL.getRange("B10:B120").load("values");
            await ctx.sync();
            for (const r of rGL.values) {
              const v = String(r[0] || "").trim();
              if (v) glSet.add(v.split(/\s*[–—-]\s*/)[0].trim());
            }
          });
        } catch (_) {}
      }
      pendingCsvData = { fileName: file.name, headers, dataRows, map, fmt, glSet };
      renderCsvPreview();
      $("act-csv-preview").classList.remove("hidden");
      setStatus(`Detected ${fmt} CSV (${dataRows.length} rows). Review column mapping.`);
    } catch (err) {
      setStatus(`CSV parse failed: ${friendlyErr(err)}`, "err");
    }
  };
  reader.readAsText(file, "utf-8");
}

function renderCsvPreview() {
  if (!pendingCsvData) return;
  const { headers, dataRows, map, fmt, glSet } = pendingCsvData;
  $("act-csv-meta").textContent = `${fmt} · ${dataRows.length} row${dataRows.length === 1 ? "" : "s"}`;
  const grid = $("act-csv-map-grid");
  grid.innerHTML = "";
  for (const f of CSV_FIELDS) {
    const lbl = document.createElement("span");
    lbl.className = "csv-map-lbl";
    lbl.textContent = f.label;
    const sel = document.createElement("select");
    sel.className = "csv-map-sel";
    const noneOpt = document.createElement("option");
    noneOpt.value = "-1";
    noneOpt.textContent = "(skip)";
    sel.appendChild(noneOpt);
    headers.forEach((h, idx) => {
      const opt = document.createElement("option");
      opt.value = String(idx);
      opt.textContent = h || `Col ${idx + 1}`;
      if (map[f.key] === idx) opt.selected = true;
      sel.appendChild(opt);
    });
    sel.addEventListener("change", () => {
      pendingCsvData.map[f.key] = parseInt(sel.value, 10);
      updateCsvGlStats();
    });
    grid.appendChild(lbl);
    grid.appendChild(sel);
  }
  updateCsvGlStats();
}

function updateCsvGlStats() {
  if (!pendingCsvData) return;
  const { dataRows, map, glSet } = pendingCsvData;
  const badge = $("act-csv-gl-stats");
  if (map.gl < 0 || glSet.size === 0) {
    badge.textContent = map.gl < 0 ? "No GL col" : "GL check n/a";
    badge.className = "badge badge-muted";
    return;
  }
  let matched = 0;
  for (const r of dataRows) {
    const code = String(r[map.gl] || "").trim().split(/\s*[–—-]\s*/)[0].trim();
    if (code && glSet.has(code)) matched++;
  }
  badge.textContent = `${matched}/${dataRows.length} GL match`;
  badge.className = "badge " + (matched === dataRows.length ? "badge-ok" : matched > 0 ? "badge-warn" : "badge-muted");
}

async function commitActualsCsvImport() {
  if (!inExcel || busy || !pendingCsvData) return;
  const { dataRows, map, fileName } = pendingCsvData;
  busy = true;
  $("btn-csv-import").disabled = true;
  try {
    const mapped = dataRows.map((r) => [
      map.gl >= 0 ? String(r[map.gl] || "").trim() : "",
      map.date >= 0 ? parseCsvDateToSerial(r[map.date]) : "",
      map.stage >= 0 ? String(r[map.stage] || "").trim() : "",
      map.desc >= 0 ? String(r[map.desc] || "").trim() : "",
      map.supplier >= 0 ? String(r[map.supplier] || "").trim() : "",
      map.amount >= 0 ? parseCsvAmount(r[map.amount]) : 0,
      map.ref >= 0 ? String(r[map.ref] || "").trim() : "",
    ]);
    let wrote = 0;
    await Excel.run(async (ctx) => {
      const wsA = ctx.workbook.worksheets.getItem("Actuals");
      try { wsA.protection.unprotect(); } catch (_) {}
      let startIdx = 0;
      if (csvImportMode === "append") {
        const cur = wsA.getRange("C8:I5007").load("values");
        await ctx.sync();
        for (let i = cur.values.length - 1; i >= 0; i--) {
          if (cur.values[i].some((v) => v !== null && v !== undefined && String(v).trim() !== "")) {
            startIdx = i + 1;
            break;
          }
        }
      } else {
        wsA.getRange("C8:I5007").clear(Excel.ClearApplyTo.contents);
      }
      const space = Math.max(0, 5000 - startIdx);
      const slice = mapped.slice(0, space);
      if (slice.length > 0) {
        wsA.getRange(`C${8 + startIdx}:I${7 + startIdx + slice.length}`).values = slice;
        wrote = slice.length;
      }
      try { wsA.protection.protect(protectOptsFor("Actuals")); } catch (_) {}
      await ctx.sync();
    });
    pendingCsvData = null;
    $("act-csv-preview").classList.add("hidden");
    setStatus(`Imported ${wrote} actuals row${wrote === 1 ? "" : "s"} from ${fileName} (${csvImportMode}).`, "ok");
    refreshDashboard(true);
  } catch (err) {
    setStatus(`CSV import failed: ${friendlyErr(err)}`, "err");
  } finally {
    busy = false;
    $("btn-csv-import").disabled = false;
  }
}
