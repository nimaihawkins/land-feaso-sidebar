/* ============================================================================
 * xFEASO — Pop-Up Preferences Dialog Controller (v0.27)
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
  for (const t of ["model", "land", "gst", "links", "io", "sync"]) {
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
  $("dlg-tpl-ver").textContent = s.templateLabel || "v38";
  $("dlg-diag-tpl").textContent = s.templateLabel || "v38";
  $("dlg-proj-sub").textContent = s.projectTitle || "xFEASO v0.24";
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

  // GST basis rows (mirror Complex Land mode & pre-v24 note)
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
        </div>
      `;
      gList.appendChild(row);
    }
  }

  $("dlg-gst-treat").textContent = s.gstTreat || "—";
  $("dlg-gst-rate").textContent = s.gstRateText || "10.0%";
  if (s.status) setDlgStatus(s.status, s.statusKind || "");
}

function wireDialogUI() {
  for (const t of ["model", "land", "gst", "links", "io", "sync"]) {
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
  $("dlg-target-margin").addEventListener("keydown", (e) => {
    if (e.key === "Enter") $("dlg-apply-margin").click();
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
    const v = Math.max(1, Math.min(8, parseInt($("dlg-lp-cnt").value, 10) || 2));
    $("dlg-lp-cnt").value = String(v);
    sendParent({ type: "action", cmd: "landParcels", val: v });
  });
  $("dlg-lp-cnt").addEventListener("keydown", (e) => {
    if (e.key === "Enter") $("dlg-apply-lp").click();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") sendParent({ type: "close" });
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
  let cpLinkArmed = false;
  let cpLinkTimer = null;
  $("dlg-cp-link").addEventListener("click", () => {
    const btn = $("dlg-cp-link");
    if (!cpLinkArmed) {
      cpLinkArmed = true;
      btn.textContent = "Confirm: Overwrite Timing Formulas?";
      clearTimeout(cpLinkTimer);
      cpLinkTimer = setTimeout(() => {
        cpLinkArmed = false;
        btn.textContent = "Link Timing from Critical Path";
      }, 4500);
      return;
    }
    cpLinkArmed = false;
    clearTimeout(cpLinkTimer);
    btn.textContent = "Link Timing from Critical Path";
    sendParent({ type: "action", cmd: "linkCP" });
  });
  $("dlg-tie-off").addEventListener("click", () => sendParent({ type: "action", cmd: "tieLots", val: false }));
  $("dlg-tie-on").addEventListener("click", () => sendParent({ type: "action", cmd: "tieLots", val: true }));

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
