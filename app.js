/* ============================================================================
 * Land Feaso — Office.js Task Pane Sidebar (v0.1 Prototype)
 * Compatible with AU_Land_Feaso_Template_v18 (.xlsm or macro-free .xlsx)
 * Exact Deal JSON Schema v1.0 parity with DealJSON.bas
 * ============================================================================ */

let inExcel = false;
let pendingDeal = null;
let pendingFileName = "";
let selectedHorizon = 120;
let calcTimer = null;
let busy = false;

const $ = (id) => document.getElementById(id);

// ---------- Excel / Boot Initialization ----------

Office.onReady((info) => {
  inExcel = info.host === Office.HostType.Excel;
  wireUI();

  if (inExcel) {
    refreshDashboard();
    attachCalcListener();
  } else {
    $("preview-banner").classList.remove("hidden");
    $("project-subtitle").textContent = "Standalone preview (not inside Excel)";
    renderPreviewSample();
  }
});

function wireUI() {
  $("btn-refresh").addEventListener("click", () => refreshDashboard());

  $("health-toggle").addEventListener("click", () => {
    const list = $("health-list");
    const open = list.classList.toggle("hidden") === false;
    $("health-toggle").setAttribute("aria-expanded", String(open));
    $("health-chevron").classList.toggle("open", open);
  });

  $("btn-export").addEventListener("click", () => exportDealJSON());

  const dz = $("dropzone");
  const fi = $("file-input");
  dz.addEventListener("click", () => fi.click());
  dz.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fi.click(); }
  });
  dz.addEventListener("dragover", (e) => {
    e.preventDefault();
    dz.classList.add("dragover");
  });
  dz.addEventListener("dragleave", () => dz.classList.remove("dragover"));
  dz.addEventListener("drop", (e) => {
    e.preventDefault();
    dz.classList.remove("dragover");
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      stageImportFile(e.dataTransfer.files[0]);
    }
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
  });

  $("btn-h120").addEventListener("click", () => setHorizonToggle(120));
  $("btn-h240").addEventListener("click", () => setHorizonToggle(240));
  $("btn-apply-struct").addEventListener("click", () => applyStructure());
  $("btn-sync-layout").addEventListener("click", () => syncLayoutOnly());

  $("nav-grid").addEventListener("click", (e) => {
    const btn = e.target.closest(".nav-btn");
    if (btn && btn.dataset.sheet) jumpToSheet(btn.dataset.sheet);
  });
}

async function attachCalcListener() {
  try {
    await Excel.run(async (ctx) => {
      ctx.workbook.onCalculated.add(() => {
        if (busy) return;
        clearTimeout(calcTimer);
        calcTimer = setTimeout(() => refreshDashboard(true), 600);
      });
      await ctx.sync();
    });
  } catch (_) {
    // Older Excel builds without onCalculated fall back cleanly to manual Refresh
  }
}

// ---------- Formatting & Date Utilities ----------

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

function fmtPercent(v) {
  if (v === null || v === undefined || v === "" || typeof v === "string") return v || "—";
  const n = Number(v);
  if (!Number.isFinite(n)) return "—";
  return `${(n * 100).toFixed(1)}%`;
}

function excelSerialToIso(ser) {
  if (ser === null || ser === undefined || ser === "" || typeof ser !== "number") return null;
  const ms = Math.round(ser) * 86400000;
  const d = new Date(Date.UTC(1899, 11, 30) + ms);
  return d.toISOString().slice(0, 10);
}

function isoToExcelSerial(iso) {
  if (!iso || typeof iso !== "string" || iso.length < 10) return "";
  const [y, m, d] = iso.slice(0, 10).split("-").map(Number);
  if (!y || !m || !d) return "";
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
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

// ---------- 1. LIVE DASHBOARD (KPIs + 10 MODEL CHECKS) ----------

async function refreshDashboard(silent = false) {
  if (!inExcel) return;
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsSum = ctx.workbook.worksheets.getItem("Summary");
      const wsLn = ctx.workbook.worksheets.getItem("Loans");

      const rName = wsSet.getRange("C5").load("values");
      const rStages = wsSet.getRange("H20").load("values");
      const rHoriz = wsSet.getRange("C17").load("values");
      const rChecksLbl = wsSet.getRange("F5:F14").load("values");
      const rChecksVal = wsSet.getRange("L5:L15").load("values");

      const rLoans = wsLn.getRange("D4").load("values");

      const rLots = wsSum.getRange("E19").load("values");
      const rKpiMain = wsSum.getRange("H41:H44").load("values");
      const rPeakEq = wsSum.getRange("I48").load("values");
      const rPeakDebt = wsSum.getRange("I52").load("values");

      await ctx.sync();

      const projName = String(rName.values[0][0] || "").trim();
      const nStages = Number(rStages.values[0][0]) || 10;
      const horizon = Number(rHoriz.values[0][0]) || 120;
      const nLoans = Number(rLoans.values[0][0]) || 0;
      const lots = Number(rLots.values[0][0]) || 0;

      $("project-subtitle").textContent = projName || "Blank Template";
      $("meta-pills").textContent = `${lots.toLocaleString("en-AU")} lots · ${nStages} stg · ${horizon}m`;

      $("in-stages").value = nStages;
      $("in-loans").value = nLoans;
      setHorizonToggle(horizon);

      // KPIs
      $("kpi-profit").textContent = fmtCurrency(rKpiMain.values[0][0]);
      $("kpi-margin").textContent = fmtPercent(rKpiMain.values[1][0]);
      $("kpi-rlv").textContent = fmtCurrency(rKpiMain.values[2][0]);
      $("kpi-irr").textContent = fmtPercent(rKpiMain.values[3][0]);
      $("kpi-equity").textContent = fmtCurrency(rPeakEq.values[0][0]);
      $("kpi-debt").textContent = fmtCurrency(rPeakDebt.values[0][0]);

      // Model Checks (10 checks in Setup!F5:F14 & L5:L14, overall in L15)
      let passed = 0;
      const items = [];
      for (let i = 0; i < 10; i++) {
        const label = String(rChecksLbl.values[i][0] || `Check ${i + 1}`);
        const ok = rChecksVal.values[i][0] === true || rChecksVal.values[i][0] === 1;
        if (ok) passed++;
        items.push({ label, ok });
      }
      const overall = String(rChecksVal.values[10][0] || (passed === 10 ? "OK" : "REVIEW")).toUpperCase();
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
    });
  } catch (err) {
    if (!silent) setStatus(`Workbook not recognized: ${err.message}`, "err");
  }
}

function renderPreviewSample() {
  $("health-dot").className = "dot dot-ok";
  $("health-badge").className = "badge badge-ok";
  $("health-badge").textContent = "10/10 OK";
  $("meta-pills").textContent = "Preview · 10 stg · 120m";
  $("kpi-profit").textContent = "$0";
  $("kpi-margin").textContent = "0.0%";
  $("kpi-irr").textContent = "n/a";
  $("kpi-rlv").textContent = "$0";
  $("kpi-equity").textContent = "$0";
  $("kpi-debt").textContent = "$0";
  $("in-stages").value = 10;
  $("in-loans").value = 11;
  setHorizonToggle(120);
}

// ---------- 2. EXPORT DEAL JSON (Schema v1.0) ----------

async function exportDealJSON() {
  if (!inExcel) {
    setStatus("Open this sidebar inside Excel to export the active workbook.", "err");
    return;
  }
  busy = true;
  $("btn-export").disabled = true;
  setStatus("Reading deal inputs from workbook…");

  try {
    const deal = await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsC = ctx.workbook.worksheets.getItem("Costs");
      const wsR = ctx.workbook.worksheets.getItem("Revenue");
      const wsCP = ctx.workbook.worksheets.getItem("Critical Path");
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const wsLo = ctx.workbook.worksheets.getItem("Lots");
      const wsA = ctx.workbook.worksheets.getItem("Actuals");
      const wsCR = ctx.workbook.worksheets.getItem("Cost Report");

      // Load everything in one clean batched sync
      const wbProps = ctx.workbook.load("name");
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

      const rRevStg = wsR.getRange("E7:R56").load("formulas");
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

      // Setup stages
      const stagesSetup = [];
      for (let i = 0; i < nStages; i++) {
        const item = { idx: i + 1, name: clean(sSetupStg.formulas[i][0]) };
        const lv = clean(sSetupStg.formulas[i][4]); // Col L (H=0..L=4)
        if (lv !== null) item.lots = lv;
        const mFormula = sSetupStg.formulas[i][5]; // Col M
        if (!isBlank(mFormula) && !(typeof mFormula === "string" && mFormula.startsWith("="))) {
          item.nda = mFormula;
        }
        stagesSetup.push(item);
      }

      // Cost rows reader
      const readCostRows = (mat, rStart, count, hasFund, notesIdx) => {
        const out = [];
        for (let i = 0; i < Math.min(count, mat.length); i++) {
          const rn = rStart + i;
          const row = mat[i];
          const item = { idx: i + 1 };
          const pairs = [
            ["gl", 0], ["desc", 2], ["qty_basis", 3], ["qty", 4],
            ["amt", 5], ["start_m", 7], ["span", 8], ["scurve", 9], ["esc", 10]
          ];
          if (hasFund) pairs.push(["fund_stg", 15]); // Q (B=0 -> Q=15)
          if (notesIdx !== null) pairs.push(["notes", notesIdx]);
          let any = false;
          for (const [k, ci] of pairs) {
            const v = normRowFormula(row[ci], rn);
            if (!isBlank(v)) {
              item[k] = v;
              any = true;
            }
          }
          if (any) out.push(item);
        }
        return out;
      };

      // Land tranches (rows 10..29 -> mat index 0..19) + balance row 30 (index 20)
      const landTranches = [];
      for (let i = 0; i < sel.land; i++) {
        const row = cLand.formulas[i];
        const t = { idx: i + 1 };
        const pairs = [["gl", 0], ["desc", 2], ["type", 3], ["pct", 4], ["amt", 5], ["month", 6]];
        for (const [k, ci] of pairs) {
          if (!isBlank(row[ci])) t[k] = row[ci];
        }
        landTranches.push(t);
      }
      const lbRow = cLand.formulas[20];

      // Revenue stages & superlots
      const revStages = [];
      for (let i = 0; i < nStages; i++) {
        const rn = 7 + i;
        const row = rRevStg.formulas[i]; // E=0, F=1, G=2, J=5, L=7, M=8, O=10, P=11, R=13
        const st = { idx: i + 1 };
        const pairs = [
          ["lots", 0], ["avg_size", 1], ["avg_price", 2], ["presale_m", 5],
          ["settle_m", 7], ["settle_span", 8], ["m1_settle_pct", 10], ["esc", 11], ["gl", 13]
        ];
        for (const [k, ci] of pairs) {
          const v = normRowFormula(row[ci], rn);
          if (!isBlank(v)) st[k] = v;
        }
        revStages.push(st);
      }

      const revSuperlots = [];
      for (let i = 0; i < nSuper; i++) {
        const rn = 62 + i;
        const row = rRevSup.formulas[i]; // C=0, E=2, G=4, J=7, L=9, M=10, O=12, P=13, R=15
        const sl = { idx: i + 1 };
        const pairs = [
          ["name", 0], ["area_ha", 2], ["price_ex_gst", 4], ["presale_m", 7],
          ["settle_m", 9], ["settle_span", 10], ["m1_settle_pct", 12], ["esc", 13], ["gl", 15]
        ];
        for (const [k, ci] of pairs) {
          const v = normRowFormula(row[ci], rn);
          if (!isBlank(v)) sl[k] = v;
        }
        revSuperlots.push(sl);
      }

      // Critical Path
      const cpMap = [
        ["presale_m", 0], ["sales_rate", 1], ["presale_pct", 2], ["const_m", 3],
        ["da_m", 4], ["cs_m", 5], ["prof_pct", 7], ["stat_m_prior", 8], ["buf_m", 9]
      ];
      const cpAssump = {};
      for (const [k, ri] of cpMap) {
        if (!isBlank(rCPAssump.formulas[ri][0])) cpAssump[k] = rCPAssump.formulas[ri][0];
      }
      const cpOvrs = [];
      for (let i = 0; i < nStages; i++) {
        const da = rCPOvr.formulas[i][0];
        const co = rCPOvr.formulas[i][1];
        if (!isBlank(da) || !isBlank(co)) {
          const o = { idx: i + 1 };
          if (!isBlank(da)) o.da_ovr = da;
          if (!isBlank(co)) o.const_ovr = co;
          cpOvrs.push(o);
        }
      }

      // Loans
      const baseRateOvrs = {};
      for (let m = 0; m < 240; m++) {
        const v = rLnBase.formulas[0][m];
        if (!isBlank(v) && String(v).toUpperCase() !== "=$D$6") {
          baseRateOvrs[String(m + 1)] = v;
        }
      }

      const facilities = [];
      for (let i = 0; i < nLoans; i++) {
        const t = rLnTop.formulas[i]; // C=0..S=16
        const b = rLnBot.formulas[i]; // D=0..R=14
        const fac = { idx: i + 1 };
        const topPairs = [
          ["name", 0], ["type", 1], ["security", 2], ["limit_test", 3],
          ["land_val_method", 4], ["manual_land_val", 5], ["esc_land", 6],
          ["lcr", 11], ["lvr", 14], ["fixed_limit", 16]
        ];
        const botPairs = [
          ["rate_basis", 0], ["margin", 1], ["line_fee", 3], ["estab_fee_pct", 4],
          ["estab_fee_fixed", 5], ["cap_int_fees", 6], ["eq_in_pct", 7],
          ["surplus_to_eq", 8], ["refi_head", 9], ["commence_m", 11],
          ["mature_m", 12], ["qps_cover", 13], ["qps_manual_m", 14]
        ];
        for (const [k, ci] of topPairs) if (!isBlank(t[ci])) fac[k] = t[ci];
        for (const [k, ci] of botPairs) if (!isBlank(b[ci])) fac[k] = b[ci];
        facilities.push(fac);
      }

      const finOvrs = [];
      for (let m = 0; m < 240; m++) {
        const iv = rLnFinOvr.formulas[m][0];
        const fv = rLnFinOvr.formulas[m][1];
        if (!isBlank(iv) || !isBlank(fv)) {
          finOvrs.push({ month: m + 1, interest: isBlank(iv) ? 0 : iv, fees: isBlank(fv) ? 0 : fv });
        }
      }

      // Lots
      const lots = [];
      for (let i = 0; i < rLots.values.length; i++) {
        const r = rLots.values[i];
        const arr = [r[0], r[1], r[2], r[3], r[4], r[6], r[8], r[9]].map(clean);
        if (arr.some((x) => x !== null)) lots.push(arr);
      }

      // Actuals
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
          project_name: getCD(5),
          project_ref: getCD(6),
          state: getCD(7),
          address: getCD(8),
          project_type: getCD(9),
          option: getCD(10),
          status: getCD(11),
          prepared_by: getCD(12),
          start_date: excelSerialToIso(getCD(13)),
          site_area_ha: getCD(14),
          nda_ha: getCD(15),
          target_margin: getCD(16),
          horizon_months: getCD(17),
          project_mode: getCD(20),
          num_stages: nStages,
          actuals_to_month: clean(sActM.formulas[0][0]),
          cost_esc_rate: getCD(25),
          cost_esc_start_m: getCD(26),
          rev_esc_rate: getCD(27),
          rev_esc_start_m: getCD(28),
          gst_treatment: getCD(31),
          ms_val_override: getCD(33),
          gst_lag_months: getCD(34),
          cont_method: getCD(38),
          cont_rate: getCD(39),
          resi_comm_at: getCD(42, 0),
          resi_comm_rate: getCD(42, 1),
          super_comm_at: getCD(43, 0),
          super_comm_rate: getCD(43, 1),
          lt_val_override: getCD(47),
          wa_mrit: getCD(50),
          cr_val_override: getCD(56),
          cr_rate: getCD(58),
          stages: stagesSetup,
        },
        costs: {
          land_price_inc_gst: clean(cPrice.formulas[0][0]),
          selectors: sel,
          land_tranches: landTranches,
          land_balance: {
            gl: clean(lbRow[0]),
            desc: clean(lbRow[2]),
            month: clean(lbRow[6]),
          },
          acq_duty: {
            calc_start_m: clean(cAcq.formulas[0][7]),
            override_amt: clean(cAcq.formulas[1][5]),
            override_start_m: clean(cAcq.formulas[1][7]),
            override_notes: clean(cAcq.formulas[1][15]),
          },
          acq_rows: readCostRows(cAcq.formulas.slice(2), 39, Math.max(0, sel.acq - 2), false, 15),
          contingency: {
            start_m: clean(cCont.formulas[0][0]),
            span: clean(cCont.formulas[0][1]),
            scurve: clean(cCont.formulas[0][2]),
            esc: clean(cCont.formulas[0][3]),
            notes: clean(cCont.formulas[0][8]),
          },
          prof_rows: readCostRows(cProf.formulas, 71, sel.prof_g + nStages * sel.prof_r, true, 20),
          civil_rows: readCostRows(cCiv.formulas, 378, sel.civil_g + nStages * sel.civil_r, true, 20),
          stat_rows: readCostRows(cStat.formulas, 685, sel.stat_g + nStages * sel.stat_r, true, 20),
          mkt_rows: readCostRows(cMkt.formulas, 993, Math.max(0, sel.mkt - 2), true, 20),
          hold_overrides: {
            lt_override: clean(cHoldOvr.formulas[0][0]),
            cr_override: clean(cHoldOvr.formulas[2][0]),
          },
          hold_rows: readCostRows(cHold.formulas, 1031, Math.max(0, sel.hold - 4), true, 20),
          bond_rows: readCostRows(cBond.formulas, 1065, sel.bond_g + nStages * sel.bond_r, true, 20),
        },
        revenue: {
          stages: revStages,
          num_superlots: nSuper,
          superlots: revSuperlots,
        },
        critical_path: {
          assumptions: cpAssump,
          overrides: cpOvrs,
        },
        loans: {
          num_loans: nLoans,
          debt_preferred: clean(rLnHead.formulas[1][0]),
          default_base_rate: clean(rLnHead.formulas[2][0]),
          use_override: clean(rLnUseOvr.formulas[0][0]),
          base_rate_overrides: baseRateOvrs,
          facilities,
          finance_overrides: finOvrs,
        },
        lots,
        actuals,
      };
    });

    const jsonText = JSON.stringify(deal, null, 2);
    const fname = `${sanitizeFileName(deal.setup.project_name)}_Deal.json`;
    triggerDownload(fname, jsonText);
    setStatus(`Exported ${fname} (${(jsonText.length / 1024).toFixed(1)} KB · ${deal.setup.num_stages} stages · ${deal.lots.length} lots)`, "ok");
  } catch (err) {
    setStatus(`Export failed: ${err.message}`, "err");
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

// ---------- 3. IMPORT DEAL JSON (Drag-and-Drop / File Picker) ----------

function stageImportFile(file) {
  const reader = new FileReader();
  reader.onload = () => {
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
        `${stg} stages · ${lns} loans · ${lts.toLocaleString("en-AU")} lots · ${parsed.setup.horizon_months || 120}m<br>` +
        `<span style="color:#666">This will overwrite current inputs in this workbook.</span>`;
      $("import-confirm").classList.remove("hidden");
      setStatus(`Ready to load ${file.name}`);
    } catch (err) {
      setStatus(`Could not parse JSON: ${err.message}`, "err");
    }
  };
  reader.readAsText(file, "utf-8");
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
}

async function importDealJSON(deal) {
  if (!inExcel) {
    setStatus("Open this sidebar inside Excel to import into a workbook.", "err");
    return;
  }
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

      try {
        app.calculationMode = Excel.CalculationMode.manual;
      } catch (_) {}

      // Unprotect all worksheets cleanly (no password on template)
      const protState = [];
      for (const sh of allSheets.items) {
        sh.protection.load("protected");
      }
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

      const setOne = (ws, addr, val, rn = 0) => {
        ws.getRange(addr).formulas = [[expandRowFormula(val, rn)]];
      };

      // --- 1. SETUP ---
      setStatus("1/6 Importing Setup & Stages…");
      const st = deal.setup || {};
      const nStages = Number(st.num_stages) || 10;
      const horizon = Number(st.horizon_months) || 120;

      const setupPairs = [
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
      ];
      for (const [addr, val] of setupPairs) setOne(wsSet, addr, val);
      if (st.actuals_to_month !== undefined) setOne(wsCR, "D5", st.actuals_to_month);

      // Reset stage names H22:H71 (merged H:K) individually & clear L22:L71 in bulk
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
      wsSet.getRange("L22:L71").formulas = lotsCol;
      await ctx.sync();

      // --- 2. CRITICAL PATH & REVENUE ---
      setStatus("2/6 Importing Critical Path & Revenue…");
      const cp = deal.critical_path || {};
      const cpa = cp.assumptions || {};
      const cpCells = [
        ["G5", cpa.presale_m], ["G6", cpa.sales_rate], ["G7", cpa.presale_pct],
        ["G8", cpa.const_m], ["G9", cpa.da_m], ["G10", cpa.cs_m],
        ["G12", cpa.prof_pct], ["G13", cpa.stat_m_prior], ["G14", cpa.buf_m],
      ];
      for (const [addr, val] of cpCells) if (val !== undefined) setOne(wsCP, addr, val);

      const cpMat = Array.from({ length: 50 }, () => ["", ""]);
      for (const o of cp.overrides || []) {
        const idx = Number(o.idx);
        if (idx >= 1 && idx <= 50) {
          if (o.da_ovr !== undefined) cpMat[idx - 1][0] = o.da_ovr;
          if (o.const_ovr !== undefined) cpMat[idx - 1][1] = o.const_ovr;
        }
      }
      wsCP.getRange("F19:G68").formulas = cpMat;

      const rv = deal.revenue || {};
      const rvEFG = Array.from({ length: 50 }, () => ["", "", ""]);
      for (const s of rv.stages || []) {
        const idx = Number(s.idx);
        if (idx >= 1 && idx <= 50) {
          const rn = 6 + idx;
          if (s.lots !== undefined) rvEFG[idx - 1][0] = expandRowFormula(s.lots, rn);
          if (s.avg_size !== undefined) rvEFG[idx - 1][1] = expandRowFormula(s.avg_size, rn);
          if (s.avg_price !== undefined) rvEFG[idx - 1][2] = expandRowFormula(s.avg_price, rn);
          if (s.presale_m !== undefined) setOne(wsR, `J${rn}`, s.presale_m, rn);
          if (s.settle_m !== undefined) setOne(wsR, `L${rn}`, s.settle_m, rn);
          if (s.settle_span !== undefined) setOne(wsR, `M${rn}`, s.settle_span, rn);
          if (s.m1_settle_pct !== undefined) setOne(wsR, `O${rn}`, s.m1_settle_pct, rn);
          if (s.esc !== undefined) setOne(wsR, `P${rn}`, s.esc, rn);
          if (s.gl !== undefined) setOne(wsR, `R${rn}`, s.gl, rn);
        }
      }
      wsR.getRange("E7:G56").formulas = rvEFG;

      const nSup = Number(rv.num_superlots) || 0;
      setOne(wsR, "F60", nSup);
      wsR.getRange("E62:E111").values = Array.from({ length: 50 }, () => [""]);
      wsR.getRange("G62:G111").values = Array.from({ length: 50 }, () => [""]);
      wsR.getRange("J62:J111").values = Array.from({ length: 50 }, () => [""]);
      wsR.getRange("L62:L111").values = Array.from({ length: 50 }, () => [""]);
      wsR.getRange("O62:O111").values = Array.from({ length: 50 }, () => [""]);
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

      // --- 3. COSTS ---
      setStatus("3/6 Importing Costs…");
      const cs = deal.costs || {};
      const sel = cs.selectors || {};
      setOne(wsC, "C4", cs.land_price_inc_gst);
      const selPairs = [
        ["C8", sel.land ?? 2], ["C35", sel.acq ?? 5],
        ["C68", sel.prof_g ?? 10], ["C69", sel.prof_r ?? 6],
        ["C375", sel.civil_g ?? 6], ["C376", sel.civil_r ?? 5],
        ["C682", sel.stat_g ?? 0], ["C683", sel.stat_r ?? 6],
        ["C989", sel.mkt ?? 6], ["C1025", sel.hold ?? 6],
        ["C1062", sel.bond_g ?? 2], ["C1063", sel.bond_r ?? 2],
      ];
      for (const [addr, val] of selPairs) setOne(wsC, addr, val);

      // Land tranches (B10:B29, D10:H29)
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

      const writeCostBlock = (rStart, maxRows, rowsArr, notesCol, fundCol) => {
        const rEnd = rStart + maxRows - 1;
        const mB = Array.from({ length: maxRows }, () => [""]);
        const mDG = Array.from({ length: maxRows }, () => ["", "", "", ""]);
        const mIL = Array.from({ length: maxRows }, () => ["", "", "", ""]);
        const mF = fundCol ? Array.from({ length: maxRows }, () => [""]) : null;
        const mN = notesCol ? Array.from({ length: maxRows }, () => [""]) : null;

        for (const item of rowsArr || []) {
          const idx = Number(item.idx);
          if (idx < 1 || idx > maxRows) continue;
          const rn = rStart + idx - 1;
          const i = idx - 1;
          if (item.gl !== undefined) mB[i][0] = expandRowFormula(item.gl, rn);
          if (item.desc !== undefined) mDG[i][0] = expandRowFormula(item.desc, rn);
          if (item.qty_basis !== undefined) mDG[i][1] = expandRowFormula(item.qty_basis, rn);
          if (item.qty !== undefined) mDG[i][2] = expandRowFormula(item.qty, rn);
          if (item.amt !== undefined) mDG[i][3] = expandRowFormula(item.amt, rn);
          if (item.start_m !== undefined) mIL[i][0] = expandRowFormula(item.start_m, rn);
          if (item.span !== undefined) mIL[i][1] = expandRowFormula(item.span, rn);
          if (item.scurve !== undefined) mIL[i][2] = expandRowFormula(item.scurve, rn);
          if (item.esc !== undefined) mIL[i][3] = expandRowFormula(item.esc, rn);
          if (mF && item.fund_stg !== undefined) mF[i][0] = expandRowFormula(item.fund_stg, rn);
          if (mN && item.notes !== undefined) mN[i][0] = expandRowFormula(item.notes, rn);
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

      writeCostBlock(71, 300, cs.prof_rows, "V", "Q");
      writeCostBlock(378, 300, cs.civil_rows, "V", "Q");
      writeCostBlock(685, 300, cs.stat_rows, "V", "Q");
      writeCostBlock(993, 28, cs.mkt_rows, "V", "Q");
      const ho = cs.hold_overrides || {};
      setOne(wsC, "G1028", ho.lt_override);
      setOne(wsC, "G1030", ho.cr_override);
      writeCostBlock(1031, 26, cs.hold_rows, "V", "Q");
      writeCostBlock(1065, 300, cs.bond_rows, "V", "Q");
      await ctx.sync();

      // --- 4. LOANS ---
      setStatus("4/6 Importing Loans…");
      const ln = deal.loans || {};
      const nLoans = Number(ln.num_loans) || 0;
      setOne(wsL, "D4", nLoans);
      setOne(wsL, "D5", ln.debt_preferred || "Y");
      setOne(wsL, "D6", ln.default_base_rate ?? 0.0485);
      setOne(wsL, "D174", ln.use_override || "N");

      const baseRow = [Array.from({ length: 240 }, (_, i) => {
        const ov = (ln.base_rate_overrides || {})[String(i + 1)];
        return ov !== undefined && ov !== null ? ov : "=$D$6";
      })];
      wsL.getRange("K9:IP9").formulas = baseRow;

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

      // --- 5. LOTS & ACTUALS (bulk 2D array writes) ---
      setStatus("5/6 Importing Lots & Actuals…");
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

      // --- 6. RECALC & SYNC VISIBILITY ---
      setStatus("6/6 Recalculating & syncing row/month visibility…");
      try {
        app.calculationMode = prevCalcMode || Excel.CalculationMode.automatic;
      } catch (_) {}
      app.calculate(Excel.CalculationType.full);
      await ctx.sync();

      await syncVisibilityInContext(ctx, nStages, nLoans, horizon);

      // Re-apply passwordless protection to sheets that were protected
      for (const sh of protState) {
        try {
          sh.protection.protect({ allowFormatColumns: true, allowFormatRows: true });
        } catch (_) {}
      }
      await ctx.sync();
    });

    pendingDeal = null;
    $("import-confirm").classList.add("hidden");
    await refreshDashboard(true);
    const sec = ((performance.now() - t0) / 1000).toFixed(1);
    setStatus(`Imported ${pendingFileName || "deal"} cleanly in ${sec}s`, "ok");
  } catch (err) {
    setStatus(`Import failed: ${err.message}`, "err");
  } finally {
    busy = false;
    $("btn-confirm-import").disabled = false;
  }
}

// ---------- 4. MACRO-FREE ROW & HORIZON VISIBILITY SYNC ----------

async function syncVisibilityInContext(ctx, nStages, nLoans, horizon) {
  // 1. Read Hide_* flag columns and apply grouped contiguous row-hiding ranges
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

  for (const item of loaded) {
    const vals = item.rg.values;
    let runStart = null;
    let runHide = null;
    const flush = (endIdx) => {
      if (runStart === null || runHide === null) return;
      const r1 = item.startRow + runStart;
      const r2 = item.startRow + endIdx;
      item.ws.getRange(`${r1}:${r2}`).rowHidden = runHide;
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

  // 2. Loans active rows (Equity rows 65 & 90 always visible)
  const wsL = ctx.workbook.worksheets.getItem("Loans");
  const blocks = [14, 39, 66, 91];
  for (const base of blocks) {
    if (nLoans > 0) wsL.getRange(`${base}:${base + Math.min(20, nLoans) - 1}`).rowHidden = false;
    if (nLoans < 20) wsL.getRange(`${base + nLoans}:${base + 19}`).rowHidden = true;
  }

  // 3. Stage Summary (12 stage slots in R6:R17)
  const wsSS = ctx.workbook.worksheets.getItem("Stage Summary");
  const showSS = Math.max(1, Math.min(12, nStages));
  wsSS.getRange(`6:${5 + showSS}`).rowHidden = false;
  if (showSS < 12) wsSS.getRange(`${6 + showSS}:17`).rowHidden = true;

  // 4. Month columns beyond horizon (120 vs 240)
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
    const cStart = idxToCol(ms.firstCol);
    const cVisEnd = idxToCol(ms.firstCol + h - 1);
    ws.getRange(`${cStart}:${cVisEnd}`).columnHidden = false;
    if (h < 240) {
      const cHidStart = idxToCol(ms.firstCol + h);
      const cHidEnd = idxToCol(ms.firstCol + 239);
      ws.getRange(`${cHidStart}:${cHidEnd}`).columnHidden = true;
    }
  }
  await ctx.sync();
}

async function applyStructure() {
  if (!inExcel) return;
  const nStages = Math.max(1, Math.min(50, Number($("in-stages").value) || 10));
  const nLoans = Math.max(0, Math.min(20, Number($("in-loans").value) || 0));
  const horizon = selectedHorizon;

  busy = true;
  setStatus("Updating structure & syncing layout…");
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      wsSet.getRange("H20").values = [[nStages]];
      wsSet.getRange("C17").values = [[horizon]];
      wsL.getRange("D4").values = [[nLoans]];
      ctx.workbook.application.calculate(Excel.CalculationType.full);
      await ctx.sync();

      // Unprotect affected sheets temporarily if needed
      const targets = ["Costs", "Revenue", "Critical Path", "Cost Report", "Gantt", "Loans", "Stage Summary", "Calc", "Funding", "Cashflow"];
      const sheets = targets.map((nm) => {
        const s = ctx.workbook.worksheets.getItem(nm);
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

      await syncVisibilityInContext(ctx, nStages, nLoans, horizon);

      for (const s of reprot) {
        try { s.protection.protect({ allowFormatColumns: true, allowFormatRows: true }); } catch (_) {}
      }
      await ctx.sync();
    });
    await refreshDashboard(true);
    setStatus(`Synced layout (${nStages} stages · ${nLoans} loans · ${horizon}m)`, "ok");
  } catch (err) {
    setStatus(`Structure update failed: ${err.message}`, "err");
  } finally {
    busy = false;
  }
}

async function syncLayoutOnly() {
  if (!inExcel) return;
  busy = true;
  setStatus("Syncing hidden rows & month columns…");
  try {
    await Excel.run(async (ctx) => {
      const wsSet = ctx.workbook.worksheets.getItem("Setup");
      const wsL = ctx.workbook.worksheets.getItem("Loans");
      const rS = wsSet.getRange("H20").load("values");
      const rH = wsSet.getRange("C17").load("values");
      const rN = wsL.getRange("D4").load("values");
      await ctx.sync();

      const targets = ["Costs", "Revenue", "Critical Path", "Cost Report", "Gantt", "Loans", "Stage Summary", "Calc", "Funding", "Cashflow"];
      const sheets = targets.map((nm) => {
        const s = ctx.workbook.worksheets.getItem(nm);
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

      await syncVisibilityInContext(
        ctx,
        Number(rS.values[0][0]) || 10,
        Number(rN.values[0][0]) || 0,
        Number(rH.values[0][0]) || 120
      );

      for (const s of reprot) {
        try { s.protection.protect({ allowFormatColumns: true, allowFormatRows: true }); } catch (_) {}
      }
      await ctx.sync();
    });
    await refreshDashboard(true);
    setStatus("Row & horizon visibility synced.", "ok");
  } catch (err) {
    setStatus(`Sync failed: ${err.message}`, "err");
  } finally {
    busy = false;
  }
}

// ---------- 5. QUICK TAB NAVIGATION ----------

async function jumpToSheet(sheetName) {
  if (!inExcel) {
    setStatus(`Preview: would jump to "${sheetName}" tab inside Excel.`);
    return;
  }
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(sheetName);
      ws.activate();
      await ctx.sync();
    });
  } catch (err) {
    setStatus(`Tab "${sheetName}" not found.`, "err");
  }
}
