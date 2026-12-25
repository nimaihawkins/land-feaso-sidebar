/* ============================================================================
 * xFEASO — Pop-Up Preferences Dialog Controller (v0.32)
 * Communicates with parent taskpane (app.js) via Office.context.ui.messageParent.
 * ============================================================================ */

const $ = (id) => document.getElementById(id);

let curSnap = null;
let curTab = "model";
let sfScope = "both";
const TABS = ["model", "loans", "gst", "scenarios", "links", "io"];

function sendParent(payload) {
  try { Office.context.ui.messageParent(JSON.stringify(payload)); } catch (_) {}
}

function setDlgStatus(msg, kind = "") {
  const el = $("dlg-status");
  if (!el) return;
  el.textContent = msg || "Ready";
  el.className = "dlg-status" + (kind ? ` ${kind}` : "");
}

function switchTab(tab) {
  const mapOld = { land: "gst", sync: "io", logos: "model" };
  const target = mapOld[tab] || tab;
  curTab = TABS.includes(target) ? target : "model";
  for (const t of TABS) {
    $(`tab-${t}`)?.classList.toggle("hidden", t !== curTab);
    $(`tab-btn-${t}`)?.classList.toggle("active", t === curTab);
  }
}

function setActiveSeg(idA, idB, isA) {
  $(idA)?.classList.toggle("active", Boolean(isA));
  $(idB)?.classList.toggle("active", !isA);
}

function setSfScopeUI(scope) {
  sfScope = scope || "both";
  $("dlg-sf-g")?.classList.toggle("active", sfScope === "global");
  $("dlg-sf-s")?.classList.toggle("active", sfScope === "stages");
  $("dlg-sf-both")?.classList.toggle("active", sfScope === "both");
}

function escapeHtml(s) {
  return String(s ?? "").replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
}

function fmtCurr(v) {
  const n = Number(v);
  if (!Number.isFinite(n) || Math.abs(n) < 0.5) return "$0";
  const abs = Math.round(Math.abs(n)).toLocaleString("en-AU");
  return n < 0 ? `-$${abs}` : `$${abs}`;
}

function fmtPct(v) {
  const n = Number(v);
  return Number.isFinite(n) ? `${(n * 100).toFixed(1)}%` : "—";
}

function renderScenarios(snaps, baseId) {
  const list = $("dlg-snap-list");
  const cnt = $("dlg-snap-count");
  if (!list) return;
  const arr = Array.isArray(snaps) ? snaps : [];
  if (cnt) cnt.textContent = `${arr.length} saved`;
  if (!arr.length) {
    list.innerHTML = `<span class="hint-text">No snapshots saved yet. Save a named snapshot above to compare KPIs and drive live deltas on the sidebar.</span>`;
    return;
  }
  list.innerHTML = arr.map((s) => {
    const isBase = baseId ? s.id === baseId : false;
    return `
      <div class="snap-card${isBase ? " base" : ""}">
        <div class="snap-card-top">
          <span class="snap-card-name">${escapeHtml(s.name || s.label || "Snapshot")}${isBase ? ' <span class="badge badge-ok" style="margin-left:4px;">BASELINE</span>' : ""}</span>
          <span class="meta-text">${escapeHtml(s.ts || "")}</span>
        </div>
        ${s.notes ? `<div class="snap-card-notes">${escapeHtml(s.notes)}</div>` : ""}
        <div class="snap-card-kpis mono">
          <span>Profit: <strong>${fmtCurr(s.profit)}</strong></span>
          <span>Margin: <strong>${fmtPct(s.margin)}</strong></span>
          <span>NPV: <strong>${fmtCurr(s.npv)}</strong></span>
          <span>Proj IRR: <strong>${fmtPct(s.projIrr)}</strong></span>
          <span>Eq IRR: <strong>${fmtPct(s.irr)}</strong></span>
        </div>
        <div class="snap-card-acts">
          <button class="btn btn-ghost btn-sm btn-fit" type="button" data-snap-base="${escapeHtml(s.id)}">${isBase ? "Active Baseline" : "Set Baseline"}</button>
          <button class="btn btn-ghost btn-sm btn-fit btn-danger-ghost" type="button" data-snap-del="${escapeHtml(s.id)}">Delete</button>
        </div>
      </div>`;
  }).join("");
}

function applySnapshot(s) {
  if (!s) return;
  curSnap = s;
  if (s.initialTab) switchTab(s.initialTab);
  $("dlg-tpl-ver").textContent = s.templateLabel || "v46";
  $("dlg-diag-tpl").textContent = s.templateLabel || "v46";
  $("dlg-proj-sub").textContent = s.projectTitle || "xFEASO v0.32";
  $("dlg-diag-net").textContent = `${navigator.onLine ? "Online" : "Offline"} · ${s.swCached ? "SW Cached" : "Live"}`;

  // Tab 1: Model & Modules
  const hYrs = Math.max(1, Math.min(20, Math.round((Number(s.horizon) || 120) / 12)));
  $("dlg-hy-cnt").value = String(hYrs);
  $("dlg-auto-horiz").checked = s.autoExpandHorizon !== false;
  setActiveSeg("dlg-mode-feas", "dlg-mode-live", String(s.projectMode || "").toUpperCase() !== "LIVE");
  setActiveSeg("dlg-jv-hide", "dlg-jv-show", !s.jvVisible);
  const isEscComplex = String(s.escMode || "Simple").toLowerCase() === "complex";
  setActiveSeg("dlg-esc-simple", "dlg-esc-complex", !isEscComplex);
  $("dlg-copy-esc-mat").classList.toggle("hidden", !isEscComplex);
  if (Number.isFinite(Number(s.targetMargin))) $("dlg-target-margin").value = (Number(s.targetMargin) * 100).toFixed(1);
  if (Number.isFinite(Number(s.discRate))) $("dlg-disc-rate").value = (Number(s.discRate) * 100).toFixed(1);
  if (Number.isFinite(Number(s.targetIrr))) $("dlg-target-irr").value = (Number(s.targetIrr) * 100).toFixed(1);
  setActiveSeg("dlg-irr-proj", "dlg-irr-eq", String(s.rlvIrrBasis || "Project IRR") !== "Equity IRR");

  // Tab 2: Loans & Funding
  $("dlg-ln-cnt").value = String(Number(s.nLoans) || 0);
  setActiveSeg("dlg-refi-y", "dlg-refi-n", String(s.debtPreferred || "Y").toUpperCase() !== "N");
  if (Number.isFinite(Number(s.baseRate))) $("dlg-base-rate").value = (Number(s.baseRate) * 100).toFixed(2);
  const hasV46Scope = Boolean(s.isV46);
  $("dlg-loan-scope-legacy").classList.toggle("hidden", hasV46Scope);
  $("dlg-loan-scope-body").classList.toggle("hidden", !hasV46Scope);
  const ls = s.loanCostScope || {};
  for (const k of ["prof", "civ", "cont", "stat", "mkt", "hold", "bond", "cust"]) {
    const el = $(`dlg-ls-${k}`);
    if (el) el.checked = ls[k] !== false;
  }
  setActiveSeg("dlg-finovr-off", "dlg-finovr-on", String(s.finOverride || "N").toUpperCase() !== "Y");

  // Tab 3: Land & GST
  const isLandComplex = String(s.landMode || "Simple").toLowerCase() === "complex";
  setActiveSeg("dlg-land-simple", "dlg-land-complex", !isLandComplex);
  $("dlg-land-complex-opts").classList.toggle("hidden", !isLandComplex);
  $("dlg-lp-cnt").value = String(s.nParcels || 2);
  setActiveSeg("dlg-duty-indiv", "dlg-duty-agg", String(s.dutyAgg || "N").toUpperCase() !== "Y");
  const pWrap = $("dlg-parcel-wrap");
  if (isLandComplex && Array.isArray(s.parcels) && s.parcels.length > 0) {
    const rows = s.parcels.map((p) =>
      `<tr><td class="mono">${p.idx}</td><td>${escapeHtml(p.name)}</td><td>${escapeHtml(p.treatment)}</td><td class="mono">${escapeHtml(p.basis)}</td><td class="num mono">${fmtCurr(p.price)}</td></tr>`
    ).join("");
    pWrap.innerHTML = `<table class="parcel-tbl"><thead><tr><th>#</th><th>Name</th><th>GST Treatment</th><th>Basis</th><th class="num">Price</th></tr></thead><tbody>${rows}</tbody></table>`;
  } else {
    pWrap.innerHTML = "";
  }
  const gList = $("dlg-gst-list");
  gList.innerHTML = "";
  if (s.isV24CostGST === false) {
    gList.innerHTML = `<span class="hint-text">Cost Entry GST basis toggles require template v24+.</span>`;
  } else {
    for (const item of s.gstCategories || []) {
      const row = document.createElement("div");
      row.className = "gst-pref-row";
      if (item.key === "land" && isLandComplex) {
        row.innerHTML = `<span class="gst-pref-lbl">${escapeHtml(item.label)}</span><span class="meta-text">Per-parcel on Costs</span>`;
        gList.appendChild(row);
        continue;
      }
      const isInc = String(item.basis || "Ex GST").toLowerCase() === "inc gst";
      row.innerHTML = `
        <span class="gst-pref-lbl">${escapeHtml(item.label)}</span>
        <div class="seg seg-compact">
          <button class="seg-btn ${!isInc ? "active" : ""}" type="button" data-gst-cat="${escapeHtml(item.key)}" data-gst-val="Ex GST">Ex GST</button>
          <button class="seg-btn ${isInc ? "active" : ""}" type="button" data-gst-cat="${escapeHtml(item.key)}" data-gst-val="Inc GST">Inc GST</button>
        </div>`;
      gList.appendChild(row);
    }
  }
  $("dlg-gst-treat").textContent = s.gstTreat || "—";
  $("dlg-gst-rate").textContent = s.gstRateText || "10.0%";

  if (s.contMethod && [...$("dlg-cont-meth").options].some((o) => o.value === s.contMethod)) $("dlg-cont-meth").value = s.contMethod;
  $("dlg-cont-cats-wrap").classList.toggle("hidden", String(s.contMethod || "") !== "Custom category mix");
  const cc = s.contCustomCats || { prof: true, civ: true, stat: true, mkt: false, hold: false };
  $("dlg-cc-prof").checked = cc.prof !== false;
  $("dlg-cc-civ").checked = cc.civ !== false;
  $("dlg-cc-stat").checked = cc.stat !== false;
  $("dlg-cc-mkt").checked = Boolean(cc.mkt);
  $("dlg-cc-hold").checked = Boolean(cc.hold);
  if (Number.isFinite(Number(s.contCivRate))) $("dlg-civ-cont").value = (Number(s.contCivRate) * 100).toFixed(1);
  const ca = String(s.resiCommAt || "Settlement");
  $("dlg-comm-set").classList.toggle("active", ca === "Settlement");
  $("dlg-comm-pre").classList.toggle("active", ca === "Pre-sale");
  $("dlg-comm-split").classList.toggle("active", ca === "Split");
  $("dlg-comm-split-wrap").classList.toggle("hidden", ca !== "Split");
  if (Number.isFinite(Number(s.resiCommPrePct))) $("dlg-comm-pre-pct").value = (Number(s.resiCommPrePct) * 100).toFixed(0);

  // Tab 4: Scenarios & Snapshots
  renderScenarios(s.scenarios, s.baselineSnapId);

  // Tab 5: Links
  setActiveSeg("dlg-tie-off", "dlg-tie-on", !s.tieToLots);

  if (s.status) setDlgStatus(s.status, s.statusKind || "");
}

function wireDialogUI() {
  for (const t of TABS) $(`tab-btn-${t}`)?.addEventListener("click", () => switchTab(t));
  $("btn-dlg-close").addEventListener("click", () => sendParent({ type: "close" }));
  document.addEventListener("keydown", (e) => { if (e.key === "Escape") sendParent({ type: "close" }); });

  // Tab 1: Model & Modules
  $("dlg-hy-minus").addEventListener("click", () => { $("dlg-hy-cnt").value = String(Math.max(1, Math.min(20, (parseInt($("dlg-hy-cnt").value, 10) || 10) - 1))); });
  $("dlg-hy-plus").addEventListener("click", () => { $("dlg-hy-cnt").value = String(Math.max(1, Math.min(20, (parseInt($("dlg-hy-cnt").value, 10) || 10) + 1))); });
  $("dlg-apply-hy").addEventListener("click", () => {
    const v = Math.max(1, Math.min(20, parseInt($("dlg-hy-cnt").value, 10) || 10));
    $("dlg-hy-cnt").value = String(v);
    sendParent({ type: "action", cmd: "horizon", val: v * 12 });
  });
  $("dlg-hy-cnt").addEventListener("keydown", (e) => { if (e.key === "Enter") $("dlg-apply-hy").click(); });
  $("dlg-auto-horiz").addEventListener("change", () => sendParent({ type: "action", cmd: "autoExpandHorizon", val: Boolean($("dlg-auto-horiz").checked) }));
  $("dlg-mode-feas").addEventListener("click", () => sendParent({ type: "action", cmd: "projectMode", val: "FEASIBILITY" }));
  $("dlg-mode-live").addEventListener("click", () => sendParent({ type: "action", cmd: "projectMode", val: "LIVE" }));
  $("dlg-jv-hide").addEventListener("click", () => sendParent({ type: "action", cmd: "setJvVisible", val: false }));
  $("dlg-jv-show").addEventListener("click", () => sendParent({ type: "action", cmd: "setJvVisible", val: true }));
  $("dlg-esc-simple").addEventListener("click", () => sendParent({ type: "action", cmd: "escMode", val: "Simple" }));
  $("dlg-esc-complex").addEventListener("click", () => sendParent({ type: "action", cmd: "escMode", val: "Complex" }));
  $("dlg-copy-esc-mat").addEventListener("click", () => sendParent({ type: "action", cmd: "copyEscMatrix" }));
  $("dlg-apply-margin").addEventListener("click", () => { const p = parseFloat($("dlg-target-margin").value); if (Number.isFinite(p) && p >= 0 && p <= 100) sendParent({ type: "action", cmd: "targetMargin", val: p / 100 }); });
  $("dlg-apply-disc").addEventListener("click", () => { const p = parseFloat($("dlg-disc-rate").value); if (Number.isFinite(p) && p >= 0 && p <= 100) sendParent({ type: "action", cmd: "discRate", val: p / 100 }); });
  $("dlg-apply-tirr").addEventListener("click", () => { const p = parseFloat($("dlg-target-irr").value); if (Number.isFinite(p) && p >= 0 && p <= 100) sendParent({ type: "action", cmd: "targetIrr", val: p / 100 }); });
  $("dlg-irr-proj").addEventListener("click", () => sendParent({ type: "action", cmd: "rlvIrrBasis", val: "Project IRR" }));
  $("dlg-irr-eq").addEventListener("click", () => sendParent({ type: "action", cmd: "rlvIrrBasis", val: "Equity IRR" }));

  // Tab 2: Loans & Funding
  $("dlg-ln-minus").addEventListener("click", () => { $("dlg-ln-cnt").value = String(Math.max(0, Math.min(20, (parseInt($("dlg-ln-cnt").value, 10) || 0) - 1))); });
  $("dlg-ln-plus").addEventListener("click", () => { $("dlg-ln-cnt").value = String(Math.max(0, Math.min(20, (parseInt($("dlg-ln-cnt").value, 10) || 0) + 1))); });
  $("dlg-apply-ln").addEventListener("click", () => {
    const v = Math.max(0, Math.min(20, parseInt($("dlg-ln-cnt").value, 10) || 0));
    $("dlg-ln-cnt").value = String(v);
    sendParent({ type: "action", cmd: "loanCount", val: v });
  });
  $("dlg-refi-y").addEventListener("click", () => sendParent({ type: "action", cmd: "loanSettings", patch: { debtPreferred: "Y" } }));
  $("dlg-refi-n").addEventListener("click", () => sendParent({ type: "action", cmd: "loanSettings", patch: { debtPreferred: "N" } }));
  $("dlg-apply-base-rate").addEventListener("click", () => {
    const p = parseFloat($("dlg-base-rate").value);
    if (Number.isFinite(p) && p >= 0 && p <= 30) sendParent({ type: "action", cmd: "loanSettings", patch: { baseRate: p / 100 } });
  });
  $("dlg-apply-loan-scope").addEventListener("click", () => {
    const costScope = {};
    for (const k of ["prof", "civ", "cont", "stat", "mkt", "hold", "bond", "cust"]) costScope[k] = Boolean($(`dlg-ls-${k}`).checked);
    sendParent({ type: "action", cmd: "loanSettings", patch: { costScope } });
  });
  $("dlg-finovr-off").addEventListener("click", () => sendParent({ type: "action", cmd: "loanSettings", patch: { finOverride: "N" } }));
  $("dlg-finovr-on").addEventListener("click", () => sendParent({ type: "action", cmd: "loanSettings", patch: { finOverride: "Y" } }));

  // Tab 3: Land & GST
  $("dlg-land-simple").addEventListener("click", () => sendParent({ type: "action", cmd: "landMode", val: "Simple" }));
  $("dlg-land-complex").addEventListener("click", () => sendParent({ type: "action", cmd: "landMode", val: "Complex" }));
  $("dlg-lp-minus").addEventListener("click", () => { $("dlg-lp-cnt").value = String(Math.max(1, Math.min(8, (parseInt($("dlg-lp-cnt").value, 10) || 2) - 1))); });
  $("dlg-lp-plus").addEventListener("click", () => { $("dlg-lp-cnt").value = String(Math.max(1, Math.min(8, (parseInt($("dlg-lp-cnt").value, 10) || 2) + 1))); });
  $("dlg-apply-lp").addEventListener("click", () => {
    const v = Math.max(1, Math.min(8, parseInt($("dlg-lp-cnt").value, 10) || 2));
    $("dlg-lp-cnt").value = String(v);
    sendParent({ type: "action", cmd: "landParcels", val: v });
  });
  $("dlg-duty-indiv").addEventListener("click", () => sendParent({ type: "action", cmd: "dutyAgg", val: "N" }));
  $("dlg-duty-agg").addEventListener("click", () => sendParent({ type: "action", cmd: "dutyAgg", val: "Y" }));
  $("dlg-gst-list").addEventListener("click", (e) => {
    const btn = e.target.closest(".seg-btn[data-gst-cat]");
    if (btn) sendParent({ type: "action", cmd: "gstCat", cat: btn.dataset.gstCat, val: btn.dataset.gstVal });
  });
  $("dlg-gst-all-ex").addEventListener("click", () => sendParent({ type: "action", cmd: "gstAll", val: "Ex GST" }));
  $("dlg-gst-all-inc").addEventListener("click", () => sendParent({ type: "action", cmd: "gstAll", val: "Inc GST" }));
  const sendCustomCont = () => sendParent({
    type: "action", cmd: "contCustomCats",
    val: { prof: $("dlg-cc-prof").checked, civ: $("dlg-cc-civ").checked, stat: $("dlg-cc-stat").checked, mkt: $("dlg-cc-mkt").checked, hold: $("dlg-cc-hold").checked },
  });
  $("dlg-cont-meth").addEventListener("change", () => {
    const m = $("dlg-cont-meth").value;
    $("dlg-cont-cats-wrap").classList.toggle("hidden", m !== "Custom category mix");
    sendParent({ type: "action", cmd: "contMeth", val: m });
  });
  for (const id of ["dlg-cc-prof", "dlg-cc-civ", "dlg-cc-stat", "dlg-cc-mkt", "dlg-cc-hold"]) $(id).addEventListener("change", sendCustomCont);
  $("dlg-apply-civ-cont").addEventListener("click", () => { const p = parseFloat($("dlg-civ-cont").value); if (Number.isFinite(p) && p >= 0 && p <= 50) sendParent({ type: "action", cmd: "contCivRate", val: p / 100 }); });
  $("dlg-comm-set").addEventListener("click", () => sendParent({ type: "action", cmd: "resiCommAt", val: "Settlement" }));
  $("dlg-comm-pre").addEventListener("click", () => sendParent({ type: "action", cmd: "resiCommAt", val: "Pre-sale" }));
  $("dlg-comm-split").addEventListener("click", () => { $("dlg-comm-split-wrap").classList.remove("hidden"); sendParent({ type: "action", cmd: "resiCommAt", val: "Split" }); });
  $("dlg-apply-comm-split").addEventListener("click", () => { const p = parseFloat($("dlg-comm-pre-pct").value); if (Number.isFinite(p) && p >= 0 && p <= 100) sendParent({ type: "action", cmd: "resiCommPrePct", val: p / 100 }); });

  // Tab 4: Scenarios & Snapshots
  $("dlg-snap-save").addEventListener("click", () => {
    const name = String($("dlg-snap-name").value || "").trim();
    const notes = String($("dlg-snap-notes").value || "").trim();
    sendParent({ type: "action", cmd: "saveNamedSnapshot", name, notes });
    $("dlg-snap-name").value = "";
    $("dlg-snap-notes").value = "";
  });
  $("dlg-snap-clear").addEventListener("click", () => sendParent({ type: "action", cmd: "clearSnapshots" }));
  $("dlg-snap-list").addEventListener("click", (e) => {
    const bBtn = e.target.closest("button[data-snap-base]");
    if (bBtn) { sendParent({ type: "action", cmd: "setSnapshotBaseline", id: bBtn.dataset.snapBase }); return; }
    const dBtn = e.target.closest("button[data-snap-del]");
    if (dBtn) { sendParent({ type: "action", cmd: "deleteSnapshot", id: dBtn.dataset.snapDel }); }
  });

  // Tab 5: Links
  $("dlg-sf-g").addEventListener("click", () => setSfScopeUI("global"));
  $("dlg-sf-s").addEventListener("click", () => setSfScopeUI("stages"));
  $("dlg-sf-both").addEventListener("click", () => setSfScopeUI("both"));
  $("dlg-sf-link").addEventListener("click", () => {
    const cats = ["prof", "civil", "stat", "mkt", "hold", "bond"].filter((k) => $(`dlg-sf-${k}`).checked);
    sendParent({ type: "action", cmd: "linkStdFees", scope: sfScope, categories: cats, syncRowCounts: $("dlg-sf-rows").checked });
  });
  let cpLinkArmed = false; let cpLinkTimer = null;
  $("dlg-cp-link").addEventListener("click", () => {
    const btn = $("dlg-cp-link");
    if (!cpLinkArmed) {
      cpLinkArmed = true; btn.textContent = "Confirm: Overwrite Timing Formulas?";
      clearTimeout(cpLinkTimer);
      cpLinkTimer = setTimeout(() => { cpLinkArmed = false; btn.textContent = "Link Timing from Critical Path"; }, 4500);
      return;
    }
    cpLinkArmed = false; clearTimeout(cpLinkTimer);
    btn.textContent = "Link Timing from Critical Path";
    sendParent({ type: "action", cmd: "linkCP" });
  });
  $("dlg-tie-off").addEventListener("click", () => sendParent({ type: "action", cmd: "tieLots", val: false }));
  $("dlg-tie-on").addEventListener("click", () => sendParent({ type: "action", cmd: "tieLots", val: true }));

  // Tab 6: Import / Export & Tools
  $("dlg-io-export").addEventListener("click", () => sendParent({ type: "action", cmd: "exportDeal" }));
  $("dlg-io-import").addEventListener("click", () => sendParent({ type: "action", cmd: "openImport" }));
  $("dlg-io-ai-prompt").addEventListener("click", () => sendParent({ type: "action", cmd: "copyAiPrompt" }));
  $("dlg-reload-sidebar").addEventListener("click", () => sendParent({ type: "action", cmd: "reloadSidebar" }));
  $("dlg-sync-layout").addEventListener("click", () => sendParent({ type: "action", cmd: "syncLayout" }));
  $("dlg-relink-parcels").addEventListener("click", () => sendParent({ type: "action", cmd: "relinkParcels" }));
}

Office.onReady(() => {
  wireDialogUI();
  try {
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => {
      try {
        const msg = JSON.parse(arg.message || "{}");
        if (msg.type === "snapshot") applySnapshot(msg.data);
        else if (msg.type === "status") setDlgStatus(msg.msg, msg.kind || "");
      } catch (_) {}
    });
  } catch (_) {}
  sendParent({ type: "ready" });
});
