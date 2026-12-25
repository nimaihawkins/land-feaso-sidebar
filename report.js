"use strict";

const LOAN_HEX = [
  "#1E3A8A","#15803D","#B45309","#7C3AED","#0F766E",
  "#BE123C","#0369A1","#C2410C","#6D28D9","#4D7C0F",
  "#9D174D","#1D4ED8","#A16207","#0E7490","#991B1B",
  "#334155","#047857","#86198F","#9A3412","#3730A3"
];

function $(id) { return document.getElementById(id); }

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fmtMoney(v, dashZero = true) {
  if (v === null || v === undefined || v === "") return dashZero ? "&mdash;" : "";
  const n = Number(v);
  if (!Number.isFinite(n)) return esc(String(v));
  if (dashZero && Math.abs(n) < 0.5) return "&mdash;";
  const abs = Math.round(Math.abs(n)).toLocaleString("en-AU");
  return n < 0 ? `($${abs})` : `$${abs}`;
}

function fmtM(v) {
  const n = Number(v);
  if (!Number.isFinite(n) || Math.abs(n) < 1) return "$0.0M";
  const abs = (Math.abs(n) / 1e6).toFixed(2);
  return n < 0 ? `-$${abs}M` : `$${abs}M`;
}

function fmtPct(v, dp = 1) {
  if (v === null || v === undefined || v === "") return "&mdash;";
  const n = Number(v);
  if (!Number.isFinite(n)) return esc(String(v));
  return `${(n * 100).toFixed(dp)}%`;
}

function fmtNum(v, dp = 0) {
  const n = Number(v);
  if (!Number.isFinite(n)) return "&mdash;";
  return n.toLocaleString("en-AU", { minimumFractionDigits: dp, maximumFractionDigits: dp });
}

function buildPeakBarSvg(items) {
  const valid = (items || []).filter((x) => Number.isFinite(Number(x.value)) && Number(x.value) > 0);
  if (!valid.length) return `<div class="empty-note">No peak exposure data yet.</div>`;
  const maxV = Math.max(...valid.map((x) => Number(x.value)), 1);
  const rowH = 26;
  const labelW = 148;
  const barArea = 190;
  const valW = 58;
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

function renderReport(snap) {
  $("loading-msg").classList.add("hidden");
  $("pg-exec").classList.remove("hidden");
  $("pg-var").classList.remove("hidden");
  $("pg-loans").classList.remove("hidden");

  const m = snap.meta || {};
  const k = snap.kpis || {};
  const ver = m.template || "v45";
  const proj = m.projectName || "Untitled Project";
  const subtitle = [m.projectNo, m.ref, m.location].filter(Boolean).join("  |  ") || "Residential Land Subdivision";
  const printed = new Date().toLocaleDateString("en-AU", { day: "2-digit", month: "short", year: "numeric" });

  $("tb-proj").textContent = `— ${proj}`;
  $("exec-title").textContent = proj;
  $("exec-sub").textContent = subtitle;
  $("exec-meta-right").textContent = `${m.preparedBy ? m.preparedBy + "  |  " : ""}Printed ${printed}`;
  $("var-title").textContent = proj;
  $("ln-title").textContent = proj;
  $("ftr-left-1").textContent = `xFEASO ${ver}  |  ${proj}  |  Board Report Pack`;
  $("ftr-left-2").textContent = `xFEASO ${ver}  |  ${proj}  |  Variance & Stage Summary`;
  $("ftr-left-3").textContent = `xFEASO ${ver}  |  ${proj}  |  Loans & Sensitivity`;

  // Meta strip
  const metaItems = [
    ["Time Span", m.timespan || "—"],
    ["Site / NDA", `${m.siteHa ? fmtNum(m.siteHa, 2) + " ha" : "—"}${m.ndaHa ? " (" + fmtNum(m.ndaHa, 2) + " ha NDA)" : ""}`],
    ["Project Size", `${m.lots ? fmtNum(m.lots, 0) + " lots" : "—"}  ·  ${m.stages ? m.stages + " stages" : "—"}`],
    ["GST Treatment", m.gstTreatment || "—"]
  ];
  $("exec-meta-strip").innerHTML = metaItems.map(([l, v]) =>
    `<div class="meta-item"><span class="lbl">${esc(l)}</span><span class="val">${esc(v)}</span></div>`
  ).join("");

  // KPI band
  const kpiCards = [
    ["Gross Revenue", fmtM(k.grossRev), k.lots ? `${fmtMoney(k.grossRev / k.lots)}/lot` : "", false],
    ["Total Costs", fmtM(k.totalCosts), k.lots ? `${fmtMoney(k.totalCosts / k.lots)}/lot` : "", false],
    ["Net Profit", fmtM(k.netProfit), k.lots ? `${fmtMoney(k.netProfit / k.lots)}/lot` : "", true],
    ["Dev Margin", fmtPct(k.devMargin, 1), "Profit / Costs", true],
    ["Equity IRR", fmtPct(k.eqIrr, 1), "Nominal p.a.", true],
    ["Project IRR", fmtPct(k.projIrr, 1), "Unlevered p.a.", false]
  ];
  $("exec-kpi-band").innerHTML = kpiCards.map(([l, v, sub, acc]) =>
    `<div class="kpi-box${acc ? " accent" : ""}"><div class="k-lbl">${esc(l)}</div><div class="k-val">${v}</div><div class="k-sub">${esc(sub)}</div></div>`
  ).join("");

  // Executive P&L Table
  const costRows = (snap.costLines || []).filter((r) => r.alwaysShow || Math.abs(Number(r.total) || 0) >= 0.5);
  const plHtml = [
    `<thead><tr><th>Line Item</th><th class="num">Total ($)</th><th class="num">$/Lot</th><th class="num">% Costs</th></tr></thead><tbody>`,
    `<tr><td>Gross Sales Revenue (inc GST)</td><td class="num">${fmtMoney(k.grossRev)}</td><td class="num">${k.lots ? fmtMoney(k.grossRev / k.lots) : "&mdash;"}</td><td class="num">${k.totalCosts ? fmtPct(k.grossRev / k.totalCosts, 1) : "&mdash;"}</td></tr>`,
    `<tr><td>Less Selling Costs</td><td class="num">${fmtMoney(k.sellingCosts)}</td><td class="num">${k.lots ? fmtMoney(k.sellingCosts / k.lots) : "&mdash;"}</td><td class="num">${k.totalCosts ? fmtPct(k.sellingCosts / k.totalCosts, 1) : "&mdash;"}</td></tr>`,
    `<tr><td>Less GST Paid on Revenue</td><td class="num">${fmtMoney(k.gstPaid)}</td><td class="num">${k.lots ? fmtMoney(k.gstPaid / k.lots) : "&mdash;"}</td><td class="num">${k.totalCosts ? fmtPct(k.gstPaid / k.totalCosts, 1) : "&mdash;"}</td></tr>`,
    `<tr class="sub-row"><td>Total Revenue (after GST paid)</td><td class="num">${fmtMoney(k.totalRevAfterGst)}</td><td class="num">${k.lots ? fmtMoney(k.totalRevAfterGst / k.lots) : "&mdash;"}</td><td class="num">${k.totalCosts ? fmtPct(k.totalRevAfterGst / k.totalCosts, 1) : "&mdash;"}</td></tr>`,
    ...costRows.map((r) => `<tr><td>${r.custom ? "<em>" + esc(r.label) + "</em>" : esc(r.label)}</td><td class="num">${fmtMoney(r.total)}</td><td class="num">${k.lots ? fmtMoney(r.total / k.lots) : "&mdash;"}</td><td class="num">${k.totalCosts ? fmtPct(r.total / k.totalCosts, 1) : "&mdash;"}</td></tr>`),
    `<tr class="sub-row"><td>Total Costs (exc. selling costs)</td><td class="num">${fmtMoney(k.totalCosts)}</td><td class="num">${k.lots ? fmtMoney(k.totalCosts / k.lots) : "&mdash;"}</td><td class="num">100.0%</td></tr>`,
    `<tr class="hi-row"><td>Net Development Profit</td><td class="num">${fmtMoney(k.netProfit)}</td><td class="num">${k.lots ? fmtMoney(k.netProfit / k.lots) : "&mdash;"}</td><td class="num">${fmtPct(k.devMargin, 1)} margin</td></tr>`,
    `</tbody>`
  ].join("");
  $("tbl-exec-pl").innerHTML = plHtml;

  // Peak Funding SVG Chart
  $("svg-peak-chart").innerHTML = buildPeakBarSvg(snap.peakBars || []);

  // Institutional Metrics Table
  const inst = snap.inst || [];
  $("tbl-exec-inst").innerHTML = `<thead><tr><th>Metric</th><th class="num">Value</th><th>Notes</th></tr></thead><tbody>` +
    inst.map((it) => `<tr><td>${esc(it.label)}</td><td class="num"><strong>${esc(it.value)}</strong></td><td style="color:#6b7280;font-size:8.5px;">${esc(it.note || "")}</td></tr>`).join("") +
    `</tbody>`;

  // Page 2: Stage Summary
  const reconTxt = String(snap.stageRecon || "");
  const isOk = reconTxt.toUpperCase().includes("RECONCILED");
  $("var-recon-wrap").innerHTML = reconTxt
    ? `<span class="badge ${isOk ? "badge-ok" : "badge-warn"}">${esc(reconTxt)}</span>`
    : "";
  const stgRows = snap.stageRows || [];
  if (stgRows.length) {
    $("stage-table-wrap").innerHTML = `<table><thead><tr><th>Stage</th><th class="num">Lots</th><th class="num">Gross Rev</th><th class="num">Net Rev</th><th class="num">Direct Costs</th><th class="num">Finance</th><th class="num">Contribution</th><th class="num">Margin</th></tr></thead><tbody>` +
      stgRows.map((r) => `<tr class="${r.isTotal ? "sub-row" : ""}"><td>${esc(r.name)}</td><td class="num">${fmtNum(r.lots, 0)}</td><td class="num">${fmtMoney(r.grossRev)}</td><td class="num">${fmtMoney(r.netRev)}</td><td class="num">${fmtMoney(r.costs)}</td><td class="num">${fmtMoney(r.finance)}</td><td class="num">${fmtMoney(r.profit)}</td><td class="num">${fmtPct(r.margin, 1)}</td></tr>`).join("") +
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

  // Page 3: Loans (exact 20-colour palette match!)
  const lnRows = snap.loans || [];
  $("ln-meta-right").textContent = `${lnRows.length} active facilit${lnRows.length === 1 ? "y" : "ies"}`;
  if (lnRows.length) {
    $("loans-table-wrap").innerHTML = `<table><thead><tr><th>Facility</th><th>Type</th><th class="num">Rate</th><th class="num">Facility Limit</th><th class="num">Peak Drawn</th><th class="num">Interest &amp; Fees</th><th class="num">Start–End</th></tr></thead><tbody>` +
      lnRows.map((ln) => {
        const hex = LOAN_HEX[(Number(ln.slot) - 1) % LOAN_HEX.length] || "#1E3A8A";
        return `<tr><td><span class="swatch" style="background:${hex}"></span><strong>${esc(ln.name)}</strong></td><td>${esc(ln.type || "—")}</td><td class="num">${fmtPct(ln.rate, 2)}</td><td class="num">${fmtMoney(ln.limit)}</td><td class="num">${fmtMoney(ln.peak)}</td><td class="num">${fmtMoney(ln.interestFees)}</td><td class="num">${esc(ln.term || "—")}</td></tr>`;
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
}

function wireControls() {
  const map = [
    ["chk-pg-exec", "pg-exec"],
    ["chk-pg-var", "pg-var"],
    ["chk-pg-loans", "pg-loans"]
  ];
  map.forEach(([chkId, pgId]) => {
    const chk = $(chkId);
    const pg = $(pgId);
    if (!chk || !pg) return;
    chk.addEventListener("change", () => {
      pg.classList.toggle("hidden", !chk.checked);
    });
  });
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
