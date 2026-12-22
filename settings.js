/* ============================================================================
 * xFEASO — Pop-Up Preferences Dialog Controller (v0.19)
 * Communicates with parent taskpane (app.js) via Office.context.ui.messageParent.
 * ============================================================================ */

const $ = (id) => document.getElementById(id);

let curSnap = null;
let curTab = "model";
let sfScope = "both";

function sendParent(payload) {
  try {
    Office.context.ui.messageParent(JSON.stringify(payload));
  } catch (_) {}
}

function setDlgStatus(msg, kind = "") {
  const el = $("dlg-status");
  if (!el) return;
  el.textContent = msg || "Ready";
  el.className = "dlg-status" + (kind ? ` ${kind}` : "");
}

function switchTab(tab) {
  curTab = (tab && tab !== "logos") ? tab : "model";
  for (const t of ["model", "land", "gst", "links", "sync"]) {
    const panel = $(`tab-${t}`);
    const btn = $(`tab-btn-${t}`);
    if (panel) panel.classList.toggle("hidden", t !== curTab);
    if (btn) btn.classList.toggle("active", t === curTab);
  }
}

function setActiveSeg(idA, idB, isA) {
  const a = $(idA), b = $(idB);
  if (a) a.classList.toggle("active", Boolean(isA));
  if (b) b.classList.toggle("active", !isA);
}

function setSfScopeUI(scope) {
  sfScope = scope || "both";
  $("dlg-sf-g").classList.toggle("active", sfScope === "global");
  $("dlg-sf-s").classList.toggle("active", sfScope === "stages");
  $("dlg-sf-both").classList.toggle("active", sfScope === "both");
}

function escapeHtml(s) {
  return String(s ?? "").replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
}

function fmtCurr(v) {
  const n = Number(v);
  if (!Number.isFinite(n) || Math.abs(n) < 0.5) return "$0";
  return "$" + Math.round(n).toLocaleString("en-AU");
}

function applySnapshot(s) {
  if (!s) return;
  curSnap = s;
  if (s.initialTab) switchTab(s.initialTab);
  $("dlg-tpl-ver").textContent = s.templateLabel || "v34";
  $("dlg-diag-tpl").textContent = s.templateLabel || "v34";
  $("dlg-proj-sub").textContent = s.projectTitle || "xFEASO v0.19";
  $("dlg-diag-net").textContent = `${navigator.onLine ? "Online" : "Offline"} · ${s.swCached ? "SW Cached" : "Live"}`;

  const hYrs = Math.max(1, Math.min(20, Math.round((Number(s.horizon) || 120) / 12)));
  $("dlg-hy-cnt").value = String(hYrs);
  $("dlg-auto-horiz").checked = s.autoExpandHorizon !== false;
  setActiveSeg("dlg-mode-feas", "dlg-mode-live", String(s.projectMode || "").toUpperCase() !== "LIVE");

  const isEscComplex = String(s.escMode || "Simple").toLowerCase() === "complex";
  setActiveSeg("dlg-esc-simple", "dlg-esc-complex", !isEscComplex);
  $("dlg-copy-esc-mat").classList.toggle("hidden", !isEscComplex);
  if (Number.isFinite(Number(s.targetMargin))) {
    $("dlg-target-margin").value = (Number(s.targetMargin) * 100).toFixed(1);
  }

  const isLandComplex = String(s.landMode || "Simple").toLowerCase() === "complex";
  setActiveSeg("dlg-land-simple", "dlg-land-complex", !isLandComplex);
  $("dlg-land-complex-opts").classList.toggle("hidden", !isLandComplex);
  $("dlg-lp-cnt").value = String(s.nParcels || 2);
  setActiveSeg("dlg-duty-indiv", "dlg-duty-agg", String(s.dutyAgg || "N").toUpperCase() !== "Y");

  setActiveSeg("dlg-tie-off", "dlg-tie-on", !s.tieToLots);

  // Parcel overview table
  const pWrap = $("dlg-parcel-wrap");
  if (!isLandComplex || !Array.isArray(s.parcels) || s.parcels.length === 0) {
    pWrap.innerHTML = `<span class="hint-text">Switch to <strong>Complex (Parcels)</strong> mode to view parcel summary.</span>`;
  } else {
    const rows = s.parcels.map((p) =>
      `<tr>
        <td class="mono">${p.idx}</td>
        <td>${escapeHtml(p.name)}</td>
        <td>${escapeHtml(p.treatment)}</td>
        <td class="mono">${escapeHtml(p.basis)}</td>
        <td class="num mono">${fmtCurr(p.price)}</td>
      </tr>`
    ).join("");
    pWrap.innerHTML = `<table class="parcel-tbl"><thead><tr><th>#</th><th>Name</th><th>GST Treatment</th><th>Basis</th><th class="num">Price</th></tr></thead><tbody>${rows}</tbody></table>`;
  }

  // GST basis rows
  const gList = $("dlg-gst-list");
  gList.innerHTML = "";
  for (const item of s.gstCategories || []) {
    const row = document.createElement("div");
    row.className = "gst-pref-row";
    const isInc = String(item.basis || "Ex GST").toLowerCase() === "inc gst";
    row.innerHTML = `
      <span class="gst-pref-lbl">${escapeHtml(item.label)}</span>
      <div class="seg seg-compact">
        <button class="seg-btn ${!isInc ? "active" : ""}" type="button" data-gst-cat="${escapeHtml(item.key)}" data-gst-val="Ex GST">Ex</button>
        <button class="seg-btn ${isInc ? "active" : ""}" type="button" data-gst-cat="${escapeHtml(item.key)}" data-gst-val="Inc GST">Inc</button>
      </div>
    `;
    gList.appendChild(row);
  }

  $("dlg-gst-treat").textContent = s.gstTreat || "—";
  $("dlg-gst-rate").textContent = s.gstRateText || "10.0%";
  if (s.status) setDlgStatus(s.status, s.statusKind || "");
}

function wireDialogUI() {
  for (const t of ["model", "land", "gst", "links", "sync"]) {
    $(`tab-btn-${t}`).addEventListener("click", () => switchTab(t));
  }
  $("btn-dlg-close").addEventListener("click", () => sendParent({ type: "close" }));

  $("dlg-hy-minus").addEventListener("click", () => {
    const v = Math.max(1, Math.min(20, (parseInt($("dlg-hy-cnt").value, 10) || 10) - 1));
    $("dlg-hy-cnt").value = String(v);
  });
  $("dlg-hy-plus").addEventListener("click", () => {
    const v = Math.max(1, Math.min(20, (parseInt($("dlg-hy-cnt").value, 10) || 10) + 1));
    $("dlg-hy-cnt").value = String(v);
  });
  $("dlg-hy-cnt").addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      const v = Math.max(1, Math.min(20, parseInt($("dlg-hy-cnt").value, 10) || 10));
      $("dlg-hy-cnt").value = String(v);
      sendParent({ type: "action", cmd: "horizon", val: v * 12 });
    }
  });
  $("dlg-apply-hy").addEventListener("click", () => {
    const v = Math.max(1, Math.min(20, parseInt($("dlg-hy-cnt").value, 10) || 10));
    $("dlg-hy-cnt").value = String(v);
    sendParent({ type: "action", cmd: "horizon", val: v * 12 });
  });
  $("dlg-auto-horiz").addEventListener("change", () => {
    sendParent({ type: "action", cmd: "autoExpandHorizon", val: Boolean($("dlg-auto-horiz").checked) });
  });
  $("dlg-mode-feas").addEventListener("click", () => sendParent({ type: "action", cmd: "projectMode", val: "FEASIBILITY" }));
  $("dlg-mode-live").addEventListener("click", () => sendParent({ type: "action", cmd: "projectMode", val: "LIVE" }));
  $("dlg-esc-simple").addEventListener("click", () => sendParent({ type: "action", cmd: "escMode", val: "Simple" }));
  $("dlg-esc-complex").addEventListener("click", () => sendParent({ type: "action", cmd: "escMode", val: "Complex" }));
  $("dlg-copy-esc-mat").addEventListener("click", () => sendParent({ type: "action", cmd: "copyEscMatrix" }));
  $("dlg-apply-margin").addEventListener("click", () => {
    const pct = parseFloat($("dlg-target-margin").value);
    if (Number.isFinite(pct) && pct >= 0 && pct <= 100) {
      sendParent({ type: "action", cmd: "targetMargin", val: pct / 100 });
    }
  });

  $("dlg-land-simple").addEventListener("click", () => sendParent({ type: "action", cmd: "landMode", val: "Simple" }));
  $("dlg-land-complex").addEventListener("click", () => sendParent({ type: "action", cmd: "landMode", val: "Complex" }));
  $("dlg-lp-minus").addEventListener("click", () => {
    const v = Math.max(1, Math.min(8, (parseInt($("dlg-lp-cnt").value, 10) || 2) - 1));
    $("dlg-lp-cnt").value = String(v);
  });
  $("dlg-lp-plus").addEventListener("click", () => {
    const v = Math.max(1, Math.min(8, (parseInt($("dlg-lp-cnt").value, 10) || 2) + 1));
    $("dlg-lp-cnt").value = String(v);
  });
  $("dlg-apply-lp").addEventListener("click", () => {
    const v = parseInt($("dlg-lp-cnt").value, 10);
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

  $("dlg-sf-g").addEventListener("click", () => setSfScopeUI("global"));
  $("dlg-sf-s").addEventListener("click", () => setSfScopeUI("stages"));
  $("dlg-sf-both").addEventListener("click", () => setSfScopeUI("both"));
  $("dlg-sf-link").addEventListener("click", () => {
    const cats = ["prof", "civil", "stat", "mkt", "hold", "bond"].filter((k) => $(`dlg-sf-${k}`).checked);
    sendParent({ type: "action", cmd: "linkStdFees", scope: sfScope, categories: cats, syncRowCounts: $("dlg-sf-rows").checked });
  });
  $("dlg-cp-link").addEventListener("click", () => sendParent({ type: "action", cmd: "linkCP" }));
  $("dlg-tie-off").addEventListener("click", () => sendParent({ type: "action", cmd: "tieLots", val: false }));
  $("dlg-tie-on").addEventListener("click", () => sendParent({ type: "action", cmd: "tieLots", val: true }));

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
