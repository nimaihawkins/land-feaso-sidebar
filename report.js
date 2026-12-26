"use strict";

const LOAN_HEX = [
  "#1E3A8A","#15803D","#B45309","#7C3AED","#0F766E",
  "#BE123C","#0369A1","#C2410C","#6D28D9","#4D7C0F",
  "#9D174D","#1D4ED8","#A16207","#0E7490","#991B1B",
  "#334155","#047857","#86198F","#9A3412","#3730A3"
];

const DEFAULT_BRANDING = {
  companyName: "xFEASO",
  preparedByDefault: "",
  accentHex: "#15803D",
  disclaimer: "",
  logoDataUrl: "",
  pages: { pgExec: true, pgStage: true, pgVar: true, pgLoans: true, pgSens: true, pgScen: true }
};

function loadBranding() {
  try {
    const raw = localStorage.getItem("xfeaso_report_branding");
    if (!raw) return DEFAULT_BRANDING;
    const p = JSON.parse(raw);
    return {
      ...DEFAULT_BRANDING,
      ...p,
      pages: { ...DEFAULT_BRANDING.pages, ...(p.pages || {}) }
    };
  } catch (_) {
    return DEFAULT_BRANDING;
  }
}

function defaultLogoSvg() {
  return `<svg class="pg-logo-svg" viewBox="0 0 32 32" width="30" height="30" xmlns="http://www.w3.org/2000/svg"><rect width="32" height="32" rx="4.5" fill="#111111"/><text x="16" y="22.1" text-anchor="middle" font-family="Bahnschrift, 'Segoe UI', Arial, sans-serif" font-weight="700" font-size="19" letter-spacing="-0.4"><tspan fill="#4ade80" font-size="17.8">x</tspan><tspan fill="#ffffff">F</tspan></text></svg>`;
}

function $(id) { return document.getElementById(id); }

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fmtMoney(v, dashZero = true) {
  if (v === null || v === undefined || v === "") return dashZero ? "—" : "";
  const n = Number(v);
  if (!Number.isFinite(n)) return esc(String(v));
  if (dashZero && Math.abs(n) < 0.5) return "—";
  const abs = Math.round(Math.abs(n)).toLocaleString("en-AU");
  return n < 0 ? `($${abs})` : `$${abs}`;
}

function fmtM(v) {
  const n = Number(v);
  if (!Number.isFinite(n) || Math.abs(n) < 1) return "$0.00M";
  const abs = (Math.abs(n) / 1e6).toFixed(2);
  return n < 0 ? `-$${abs}M` : `$${abs}M`;
}

function fmtPct(v, dp = 1) {
  if (v === null || v === undefined || v === "") return "—";
  const n = Number(v);
  if (!Number.isFinite(n)) return esc(String(v));
  return `${(n * 100).toFixed(dp)}%`;
}

function fmtNum(v, dp = 0) {
  const n = Number(v);
  if (!Number.isFinite(n)) return "—";
  return n.toLocaleString("en-AU", { minimumFractionDigits: dp, maximumFractionDigits: dp });
}

function buildPeakBarSvg(items) {
  const valid = (items || []).filter((x) => Number.isFinite(Number(x.value)) && Number(x.value) > 0);
  if (!valid.length) return `<div class="empty-note">No peak exposure data yet.</div>`;
  const maxV = Math.max(...valid.map((x) => Number(x.value)), 1);
  const rowH = 26;
  const labelW = 148;
  const barArea = 190;
  const valW = 62;
  const W = labelW + barArea + valW;
  const H = valid.length * rowH + 8;
  let svg = `<svg viewBox="0 0 ${W} ${H}" width="100%" style="display:block;font-family:'Segoe UI',sans-serif;">`;
  valid.forEach((it, i) => {
    const y = i * rowH + 4;
    const v = Number(it.value);
    const bw = Math.max(2, Math.round((v / maxV) * barArea));
    svg += `<text x="${labelW - 8}" y="${y + 13}" text-anchor="end" font-size="9.5" fill="#374151">${esc(it.label)}</text>`;
    svg += `<rect x="${labelW}" y="${y + 3}" width="${barArea}" height="14" rx="2" fill="#f3f4f6" />`;
    svg += `<rect x="${labelW}" y="${y + 3}" width="${bw}" height="14" rx="2" fill="${esc(it.color || "#1f2937")}" />`;
    svg += `<text x="${labelW + barArea + 6}" y="${y + 13}" font-size="9.5" font-weight="600" fill="#111827">${esc(fmtM(v))}</text>`;
  });
  svg += `</svg>`;
  return svg;
}

function applyBrandingUI(brand) {
  const accent = /^#[0-9a-f]{6}$/i.test(brand.accentHex || "") ? brand.accentHex : "#15803D";
  document.documentElement.style.setProperty("--accent", accent);
  const styleId = "xfeaso-brand-override";
  let stEl = document.getElementById(styleId);
  if (!stEl) { stEl = document.createElement("style"); stEl.id = styleId; document.head.appendChild(stEl); }
  stEl.textContent = `.kpi-box.accent { border-top-color: ${accent} !important; } .sec-bar { border-left: 3px solid ${accent}; }`;

  const logoHtml = brand.logoDataUrl
    ? `<img src="${brand.logoDataUrl}" alt="Logo" style="max-height:30px;max-width:96px;object-fit:contain;display:block;" />`
    : defaultLogoSvg();
  document.querySelectorAll(".js-brand-logo").forEach((el) => { el.innerHTML = logoHtml; });
  document.querySelectorAll(".js-disclaimer").forEach((el) => { el.textContent = brand.disclaimer || ""; });

  const pgs = brand.pages || DEFAULT_BRANDING.pages;
  $("chk-pg-exec").checked = pgs.pgExec !== false;
  $("chk-pg-stage").checked = pgs.pgStage !== false;
  $("chk-pg-var").checked = pgs.pgVar !== false;
  $("chk-pg-loans").checked = pgs.pgLoans !== false;
  $("chk-pg-sens").checked = pgs.pgSens !== false;
  $("chk-pg-scen").checked = pgs.pgScen !== false;
  syncPageVisibility();
}

function syncPageVisibility() {
  const showExec = Boolean($("chk-pg-exec")?.checked);
  const showStage = Boolean($("chk-pg-stage")?.checked);
  const showVar = Boolean($("chk-pg-var")?.checked);
  const showLoans = Boolean($("chk-pg-loans")?.checked);
  const showSens = Boolean($("chk-pg-sens")?.checked);
  const showScen = Boolean($("chk-pg-scen")?.checked);

  $("pg-exec")?.classList.toggle("hidden", !showExec);
  $("sec-stage-wrap")?.classList.toggle("hidden", !showStage);
  $("sec-var-wrap")?.classList.toggle("hidden", !showVar);
  $("pg-var")?.classList.toggle("hidden", !showStage && !showVar);
  $("sec-loans-wrap")?.classList.toggle("hidden", !showLoans);
  $("sec-sens-wrap")?.classList.toggle("hidden", !showSens);
  $("sec-scen-wrap")?.classList.toggle("hidden", !showScen);
  $("pg-loans")?.classList.toggle("hidden", !showLoans && !showSens && !showScen);
}

function renderReport(snap) {
  const brand = snap.branding ? { ...DEFAULT_BRANDING, ...snap.branding, pages: { ...DEFAULT_BRANDING.pages, ...(snap.branding.pages || {}) } } : loadBranding();
  $("loading-msg").classList.add("hidden");

  const m = snap.meta || {};
  const k = snap.kpis || {};
  const ver = m.template || "v47";
  const firm = brand.companyName || "xFEASO";
  const proj = m.projectName || "Untitled Project";
  const subtitle = m.location || "Residential Land Subdivision";
  const prep = m.preparedBy || brand.preparedByDefault || "";
  const printed = new Date().toLocaleDateString("en-AU", { day: "2-digit", month: "short", year: "numeric" });

  $("tb-proj").textContent = `— ${proj}`;
  $("exec-title").textContent = proj;
  $("exec-sub").textContent = subtitle;
  $("exec-meta-right").textContent = `${prep ? prep + "  |  " : ""}Printed ${printed}`;
  $("var-title").textContent = proj;
  $("ln-title").textContent = proj;
  $("ftr-left-1").textContent = `${firm}  |  xFEASO ${ver}  |  ${proj}`;
  $("ftr-left-2").textContent = `${firm}  |  Variance & Stage Summary`;
  $("ftr-left-3").textContent = `${firm}  |  Loans, Sensitivity & Scenarios`;

  // Meta strip
  const metaItems = [
    ["Time Span", m.timespan || "—"],
    ["Site / NDA", m.siteText || (m.siteHa ? `${fmtNum(m.siteHa, 2)} Ha` : "—")],
    ["Project Size", `${m.lots ? fmtNum(m.lots, 0) + " lots" : "—"}  ·  ${m.stages ? m.stages + " stages" : "—"}`],
    ["GST Treatment", m.gstTreatment || "—"]
  ];
  $("exec-meta-strip").innerHTML = metaItems.map(([l, v]) =>
    `<div class="meta-item"><span class="lbl">${esc(l)}</span><span class="val">${esc(v)}</span></div>`
  ).join("");

  // KPI band
  const perLotTxt = (val) => (k.lots > 0 && Number.isFinite(Number(val))) ? `${fmtMoney(val / k.lots)}/lot` : "—";
  const kpiCards = [
    ["Gross Revenue", fmtM(k.grossRev), perLotTxt(k.grossRev), false],
    ["Total Costs", fmtM(k.totalCosts), perLotTxt(k.totalCosts), false],
    ["Net Profit", fmtM(k.netProfit), perLotTxt(k.netProfit), true],
    ["Dev Margin", fmtPct(k.devMargin, 1), "Profit / Costs", true],
    ["Project IRR", fmtPct(k.projIrr, 1), "Unlevered p.a.", false],
    ["Equity IRR", fmtPct(k.eqIrr, 1), "Nominal p.a.", true]
  ];
  $("exec-kpi-band").innerHTML = kpiCards.map(([l, v, sub, acc]) =>
    `<div class="kpi-box${acc ? " accent" : ""}"><div class="k-lbl">${esc(l)}</div><div class="k-val">${esc(v)}</div><div class="k-sub">${esc(sub)}</div></div>`
  ).join("");

  // Executive P&L Table
  const costRows = (snap.costLines || []).filter((r) => r.alwaysShow || Math.abs(Number(r.total) || 0) >= 0.5);
  const plHtml = [
    `<thead><tr><th>Line Item</th><th class="num">Total ($)</th><th class="num">$/Lot</th><th class="num">% Costs</th></tr></thead><tbody>`,
    `<tr><td>Gross Sales Revenue (inc GST)</td><td class="num">${fmtMoney(k.grossRev)}</td><td class="num">${k.lots ? fmtMoney(k.grossRev / k.lots) : "—"}</td><td class="num">${k.totalCosts ? fmtPct(k.grossRev / k.totalCosts, 1) : "—"}</td></tr>`,
    `<tr><td>Less Selling Costs</td><td class="num">${fmtMoney(k.sellingCosts)}</td><td class="num">${k.lots ? fmtMoney(k.sellingCosts / k.lots) : "—"}</td><td class="num">${k.totalCosts ? fmtPct(k.sellingCosts / k.totalCosts, 1) : "—"}</td></tr>`,
    `<tr><td>Less GST Paid on Revenue</td><td class="num">${fmtMoney(k.gstPaid)}</td><td class="num">${k.lots ? fmtMoney(k.gstPaid / k.lots) : "—"}</td><td class="num">${k.totalCosts ? fmtPct(k.gstPaid / k.totalCosts, 1) : "—"}</td></tr>`,
    `<tr class="sub-row"><td>Total Revenue (after GST paid)</td><td class="num">${fmtMoney(k.totalRevAfterGst)}</td><td class="num">${k.lots ? fmtMoney(k.totalRevAfterGst / k.lots) : "—"}</td><td class="num">${k.totalCosts ? fmtPct(k.totalRevAfterGst / k.totalCosts, 1) : "—"}</td></tr>`,
    ...costRows.map((r) => `<tr><td>${r.custom ? "<em>" + esc(r.label) + "</em>" : esc(r.label)}</td><td class="num">${fmtMoney(r.total)}</td><td class="num">${k.lots ? fmtMoney(r.total / k.lots) : "—"}</td><td class="num">${k.totalCosts ? fmtPct(r.total / k.totalCosts, 1) : "—"}</td></tr>`),
    `<tr class="sub-row"><td>Total Costs (exc. selling costs)</td><td class="num">${fmtMoney(k.totalCosts)}</td><td class="num">${k.lots ? fmtMoney(k.totalCosts / k.lots) : "—"}</td><td class="num">100.0%</td></tr>`,
    `<tr class="hi-row"><td>Net Development Profit</td><td class="num">${fmtMoney(k.netProfit)}</td><td class="num">${k.lots ? fmtMoney(k.netProfit / k.lots) : "—"}</td><td class="num">${fmtPct(k.devMargin, 1)} margin</td></tr>`,
    `</tbody>`
  ].join("");
  $("tbl-exec-pl").innerHTML = plHtml;

  // Peak Funding SVG Chart
  $("svg-peak-chart").innerHTML = buildPeakBarSvg(snap.peakBars || []);

  // Institutional Metrics Table
  const inst = snap.inst || [];
  $("tbl-exec-inst").innerHTML = `<thead><tr><th>Metric</th><th class="num">Value</th></tr></thead><tbody>` +
    inst.map((it) => `<tr><td>${esc(it.label)}</td><td class="num"><strong>${esc(it.value)}</strong></td></tr>`).join("") +
    `</tbody>`;

  // Page 2: Stage Summary
  const reconTxt = String(snap.stageRecon || "");
  const isOk = reconTxt.toUpperCase().includes("RECONCILED");
  $("var-recon-wrap").innerHTML = reconTxt
    ? `<span class="badge ${isOk ? "badge-ok" : "badge-warn"}">${esc(reconTxt)}</span>`
    : "";
  const stgRows = snap.stageRows || [];
  if (stgRows.length) {
    $("stage-table-wrap").innerHTML = `<table><thead><tr><th>Stage</th><th class="num">Lots</th><th class="num">Avg Price</th><th>Window</th><th class="num">Net Rev</th><th class="num">Direct Costs</th><th class="num">Finance</th><th class="num">Contribution</th><th class="num">Margin</th></tr></thead><tbody>` +
      stgRows.map((r) => `<tr class="${r.isTotal ? "sub-row" : ""}"><td>${esc(r.name)}</td><td class="num">${fmtNum(r.lots, 0)}</td><td class="num">${r.avgPrice ? fmtMoney(r.avgPrice) : "—"}</td><td>${esc(r.window || "—")}</td><td class="num">${fmtMoney(r.netRev)}</td><td class="num">${fmtMoney(r.costs)}</td><td class="num">${fmtMoney(r.finance)}</td><td class="num">${fmtMoney(r.profit)}</td><td class="num">${r.costs > 0 ? fmtPct(r.profit / r.costs, 1) : "—"}</td></tr>`).join("") +
      `</tbody></table>`;
  } else {
    $("stage-table-wrap").innerHTML = `<div class="empty-note">No active stage rows found.</div>`;
  }

  // Page 2: Cost Report / Variance
  const varRows = snap.varRows || [];
  if (varRows.length) {
    $("var-table-wrap").innerHTML = `<table><thead><tr><th>Category / Line</th><th class="num">Original Budget</th><th class="num">Prev Forecast</th><th class="num">Current Forecast</th><th class="num">Var to Orig</th><th class="num">Var to Prev</th><th class="num">Actuals TD</th></tr></thead><tbody>` +
      varRows.map((r) => {
        const vo = Number(r.varOrig) || 0;
        const vp = Number(r.varPrev) || 0;
        return `<tr class="${r.isTotal ? "sub-row" : ""}"><td>${esc(r.label)}</td><td class="num">${fmtMoney(r.orig)}</td><td class="num">${fmtMoney(r.prev)}</td><td class="num">${fmtMoney(r.curr)}</td><td class="num ${vo > 0.5 ? "neg" : vo < -0.5 ? "pos" : ""}">${fmtMoney(r.varOrig)}</td><td class="num ${vp > 0.5 ? "neg" : vp < -0.5 ? "pos" : ""}">${fmtMoney(r.varPrev)}</td><td class="num">${fmtMoney(r.actuals)}</td></tr>`;
      }).join("") +
      `</tbody></table>`;
  } else {
    $("var-table-wrap").innerHTML = `<div class="empty-note">Enable Delivery Tracking &amp; lock an Original Budget on the Cost Report tab to populate live variances.</div>`;
  }

  // Page 3: Loans (exact 20-colour palette match)
  const lnRows = snap.loans || [];
  $("ln-meta-right").textContent = `${lnRows.length} active facilit${lnRows.length === 1 ? "y" : "ies"}`;
  if (lnRows.length) {
    $("loans-table-wrap").innerHTML = `<table><thead><tr><th>Facility</th><th>Type</th><th>Rate Type</th><th class="num">All-in Rate</th><th class="num">Facility Limit</th><th class="num">Peak Drawn</th><th class="num">Interest &amp; Fees</th><th class="num">Term</th></tr></thead><tbody>` +
      lnRows.map((ln) => {
        const hex = LOAN_HEX[(Number(ln.slot) - 1) % LOAN_HEX.length] || "#1E3A8A";
        return `<tr><td><span class="swatch" style="background:${hex}"></span><strong>${esc(ln.name)}</strong></td><td>${esc(ln.type || "—")}</td><td>${esc(ln.rateType || "—")}</td><td class="num">${fmtPct(ln.rate, 2)}</td><td class="num">${fmtMoney(ln.limit)}</td><td class="num">${fmtMoney(ln.peak)}</td><td class="num">${fmtMoney(ln.interestFees)}</td><td class="num">${esc(ln.term || "—")}</td></tr>`;
      }).join("") +
      `</tbody></table>`;
  } else {
    $("loans-table-wrap").innerHTML = `<div class="empty-note">No active debt facilities configured on the Loans tab.</div>`;
  }

  // Page 3: Sensitivity 2-Way Matrix
  const sens = snap.sensitivity || null;
  if (sens && sens.rows && sens.rows.length) {
    const hdr = `<th>Cost \\ Rev Shift</th>` + sens.cols.map((c) => `<th class="num">${esc(c)}</th>`).join("");
    const body = sens.rows.map((r) => `<tr><td><strong>${esc(r.lbl)}</strong></td>` + r.vals.map((v) => {
      const n = Number(v);
      const cls = !Number.isFinite(n) ? "" : n >= 0.2 ? "pos" : n < 0.1 ? "neg" : "";
      return `<td class="num ${cls}">${Number.isFinite(n) ? fmtPct(n, 1) : esc(v)}</td>`;
    }).join("") + `</tr>`).join("");
    $("sens-table-wrap").innerHTML = `<table><thead><tr>${hdr}</tr></thead><tbody>${body}</tbody></table>`;
  } else {
    $("sens-table-wrap").innerHTML = `<div class="empty-note">Sensitivity matrix unavailable.</div>`;
  }

  // Page 3: Scenario Comparison
  const scens = Array.isArray(snap.scenarios) ? snap.scenarios : [];
  if (scens.length) {
    const baseId = snap.baselineSnapId || "";
    const liveRow = `<tr class="hi-row"><td><strong>Current Live Model</strong></td><td>Live workbook</td><td class="num">${fmtMoney(k.netProfit)}</td><td class="num">${fmtPct(k.devMargin, 1)}</td><td class="num">${fmtPct(k.projIrr, 1)}</td><td class="num">${fmtPct(k.eqIrr, 1)}</td></tr>`;
    const sRows = scens.map((s) => `<tr><td><strong>${esc(s.name || s.label || "Snapshot")}</strong>${s.id === baseId ? ' <span class="badge badge-ok">BASE</span>' : ""}</td><td>${esc(s.notes || s.ts || "—")}</td><td class="num">${fmtMoney(s.profit)}</td><td class="num">${fmtPct(s.margin, 1)}</td><td class="num">${fmtPct(s.projIrr, 1)}</td><td class="num">${fmtPct(s.irr, 1)}</td></tr>`).join("");
    $("scen-table-wrap").innerHTML = `<table><thead><tr><th>Scenario</th><th>Notes / Timestamp</th><th class="num">Net Profit</th><th class="num">Dev Margin</th><th class="num">Proj IRR</th><th class="num">Eq IRR</th></tr></thead><tbody>${liveRow}${sRows}</tbody></table>`;
  } else {
    $("scen-table-wrap").innerHTML = `<div class="empty-note">No saved scenario snapshots yet. Save scenarios in Settings &rarr; Scenarios &amp; Goal Seek.</div>`;
  }

  applyBrandingUI(brand);
}

function wireControls() {
  for (const id of ["chk-pg-exec", "chk-pg-stage", "chk-pg-var", "chk-pg-loans", "chk-pg-sens", "chk-pg-scen"]) {
    $(id)?.addEventListener("change", syncPageVisibility);
  }
  $("btn-print").addEventListener("click", () => window.print());
  $("btn-close").addEventListener("click", () => {
    try { Office.context.ui.messageParent(JSON.stringify({ type: "report:close" })); } catch (_) { window.close(); }
  });
}

function loadSnapshotFromStorageOrParent() {
  try {
    const raw = localStorage.getItem("xfeaso_board_report_snapshot");
    if (raw) {
      renderReport(JSON.parse(raw));
      return;
    }
  } catch (_) {}
  $("loading-msg").textContent = "No snapshot found. Re-open the Board Report Pack from the xFEASO sidebar.";
}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => {
    wireControls();
    loadSnapshotFromStorageOrParent();
  });
} else {
  document.addEventListener("DOMContentLoaded", () => {
    wireControls();
    loadSnapshotFromStorageOrParent();
  });
}
