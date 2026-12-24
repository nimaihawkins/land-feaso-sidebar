(function () {
  "use strict";

  // 1. Hero Interactive 3D Sales-Rate Simulator (gentle auto-loop until user interacts)
  const slider = document.getElementById("sales-rate-slider");
  const rateOut = document.getElementById("sim-rate");
  const settleOut = document.getElementById("sim-settle");
  const debtOut = document.getElementById("sim-debt");
  const marginOut = document.getElementById("sim-margin");
  const irrOut = document.getElementById("sim-irr");
  const heroBars = [].slice.call(document.querySelectorAll("#hero-cf-bars .iso-bar"));
  const isoL4Irr = document.getElementById("iso-l4-irr");
  const isoL4End = document.getElementById("iso-l4-end");

  function computeSim(rate) {
    // Grounded illustrative scaling around Curly Creek (16 lots/mth base)
    const months = Math.round(118 + (16 - rate) * 11.2);
    const startYear = 2027, startMonth = 0; // Jan-27
    const endDate = new Date(startYear, startMonth + months, 1);
    const endTxt = endDate.toLocaleDateString("en-AU", { month: "short", year: "2-digit" });
    const peakDebt = Math.max(68, 104.2 + (16 - rate) * 3.1);
    const margin = Math.min(39.5, Math.max(24.0, 33.48 + (rate - 16) * 0.58));
    const irr = Math.min(28.5, Math.max(13.2, 20.6 + (rate - 16) * 0.92));

    if (rateOut) rateOut.textContent = `${rate} lots/mth`;
    if (settleOut) settleOut.textContent = `M${months} (${endTxt})`;
    if (debtOut) debtOut.textContent = `$${peakDebt.toFixed(1)}M`;
    if (marginOut) marginOut.textContent = `${margin.toFixed(1)}%`;
    if (irrOut) irrOut.textContent = `${irr.toFixed(1)}%`;
    if (isoL4Irr) isoL4Irr.textContent = `${irr.toFixed(1)}%`;
    if (isoL4End) isoL4End.textContent = `M${months}`;

    // Animate 3D cashflow bars dynamically with sales rate
    const speedFactor = (rate - 10) / 14; // 0..1
    heroBars.forEach((b, i) => {
      const base = [16, 26, 38, 22, 34, 48, 62, 54][i] || 30;
      const shift = i < 3 ? (1 - speedFactor) * 14 : speedFactor * 26;
      const h = Math.max(12, Math.min(96, base + shift));
      b.style.height = `${h}%`;
    });
  }

  let simPaused = false;
  let simDir = 1;
  let simVal = 16;
  if (slider) {
    computeSim(16);
    slider.addEventListener("input", () => {
      simPaused = true;
      simVal = Number(slider.value);
      computeSim(simVal);
    });
    setInterval(() => {
      if (simPaused) return;
      simVal += simDir;
      if (simVal >= 22) simDir = -1;
      if (simVal <= 12) simDir = 1;
      slider.value = String(simVal);
      computeSim(simVal);
    }, 950);
  }

  // 2. Interactive fx Formula Bar (Curly Creek summary)
  const fxName = document.getElementById("fx-name");
  const fxOut = document.getElementById("fx-out");
  const fxRows = [].slice.call(document.querySelectorAll(".rep tr[data-fx]"));
  fxRows.forEach((row) => {
    row.addEventListener("click", () => {
      fxRows.forEach((r) => r.classList.toggle("on", r === row));
      if (fxName) fxName.textContent = row.querySelector("button").textContent;
      if (fxOut) fxOut.textContent = row.dataset.fx;
    });
  });

  // 3. Animated Critical Path Cascade Loop (#timing)
  const cpFrames = [
    {
      label: "Base Case: 15 lots/mth · Global Mode",
      bars: [
        { left: 6, width: 22, cls: "sales", pill: "Sales-Led" },
        { left: 16, width: 26, cls: "qps", pill: "QPS-Gated" },
        { left: 28, width: 28, cls: "const", pill: "Const-Led" },
        { left: 42, width: 52, cls: "prec", pill: "Rolling Precinct" },
      ],
      end: "Final Settle: M118",
    },
    {
      label: "Slow Market: 11 lots/mth · By Year Mode",
      bars: [
        { left: 6, width: 28, cls: "sales", pill: "Sales-Led" },
        { left: 22, width: 32, cls: "qps", pill: "QPS-Gated" },
        { left: 38, width: 26, cls: "sales", pill: "Sales-Led" },
        { left: 50, width: 46, cls: "prec", pill: "Rolling Precinct" },
      ],
      end: "Final Settle: M142 (+24m)",
    },
    {
      label: "Strong Demand: 20 lots/mth · Parallel Civils",
      bars: [
        { left: 6, width: 17, cls: "sales", pill: "Sales-Led" },
        { left: 13, width: 22, cls: "qps", pill: "QPS-Gated" },
        { left: 21, width: 27, cls: "const", pill: "Const-Led" },
        { left: 31, width: 41, cls: "prec", pill: "Rolling Precinct" },
      ],
      end: "Final Settle: M96 (-22m)",
    },
  ];
  const cpLabel = document.getElementById("cp-loop-label");
  const cpEnd = document.getElementById("cp-loop-end");
  const cpBars = [].slice.call(document.querySelectorAll(".cp-bar"));
  const cpPills = [].slice.call(document.querySelectorAll(".cp-pill"));
  let cpIdx = 0;
  function renderCpFrame(i) {
    const f = cpFrames[i];
    if (!f) return;
    if (cpLabel) cpLabel.textContent = f.label;
    if (cpEnd) cpEnd.textContent = f.end;
    f.bars.forEach((b, k) => {
      if (cpBars[k]) {
        cpBars[k].style.left = `${b.left}%`;
        cpBars[k].style.width = `${b.width}%`;
        cpBars[k].className = `cp-bar ${b.cls}`;
      }
      if (cpPills[k]) {
        cpPills[k].textContent = b.pill;
        cpPills[k].className = `cp-pill ${b.cls}`;
      }
    });
  }
  if (cpBars.length > 0) {
    renderCpFrame(0);
    setInterval(() => {
      cpIdx = (cpIdx + 1) % cpFrames.length;
      renderCpFrame(cpIdx);
    }, 3200);
  }

  // 4. Animated AI-to-Excel Diff Loop (#ai)
  const aiTabs = [].slice.call(document.querySelectorAll(".ai-step-tab"));
  const aiPanels = [].slice.call(document.querySelectorAll(".ai-panel"));
  let aiIdx = 0;
  let aiPaused = false;
  function setAiStep(i) {
    aiIdx = i;
    aiTabs.forEach((t, k) => t.classList.toggle("active", k === i));
    aiPanels.forEach((p, k) => p.classList.toggle("active", k === i));
  }
  aiTabs.forEach((t, i) => {
    t.addEventListener("click", () => {
      aiPaused = true;
      setAiStep(i);
    });
  });
  if (aiTabs.length > 0) {
    setInterval(() => {
      if (aiPaused) return;
      setAiStep((aiIdx + 1) % aiTabs.length);
    }, 2800);
  }

  // 5. Screenshot Lightbox Zoom
  const zoom = document.getElementById("zoom");
  const big = zoom ? zoom.querySelector("img") : null;
  document.querySelectorAll(".shot-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      const img = btn.querySelector("img");
      if (!img || !zoom || !big) return;
      big.src = img.src;
      big.alt = img.alt;
      zoom.showModal();
    });
  });
  zoom?.querySelector("button")?.addEventListener("click", () => zoom.close());
  zoom?.addEventListener("click", (e) => { if (e.target === zoom) zoom.close(); });

  // 6. Scroll-Synced Excel Sheet-Tab Navigation Bar
  const bar = document.querySelector(".tabs");
  const tabs = bar ? [].slice.call(bar.querySelectorAll("a")) : [];
  const secs = tabs.map((t) => document.querySelector(t.getAttribute("href")));
  let current = 0;
  let queued = false;
  function updateTabs() {
    queued = false;
    if (!tabs.length) return;
    const line = window.innerHeight * 0.38;
    let n = 0;
    secs.forEach((s, i) => { if (s && s.getBoundingClientRect().top <= line) n = i; });
    if (window.scrollY + window.innerHeight >= document.documentElement.scrollHeight - 4) {
      n = tabs.length - 1;
    }
    if (n === current) return;
    tabs[current]?.removeAttribute("aria-current");
    tabs[n]?.setAttribute("aria-current", "true");
    current = n;
    bar.scrollLeft = tabs[n].offsetLeft - (bar.clientWidth - tabs[n].offsetWidth) / 2;
  }
  window.addEventListener("scroll", () => {
    if (!queued) { queued = true; requestAnimationFrame(updateTabs); }
  }, { passive: true });
  updateTabs();

  // 7. Early Access Form Submission (Formspree)
  const form = document.getElementById("enquiry");
  const status = document.getElementById("status");
  if (form && status) {
    const send = form.querySelector("button[type='submit']");
    form.addEventListener("submit", async (e) => {
      e.preventDefault();
      send.disabled = true;
      send.textContent = "Sending...";
      status.textContent = "";
      status.className = "";
      try {
        const res = await fetch(form.action, {
          method: "POST",
          headers: { Accept: "application/json" },
          body: new FormData(form),
        });
        if (!res.ok) throw new Error();
        form.reset();
        status.textContent = "Thanks — I've got your details and will be in touch shortly.";
        status.className = "ok";
      } catch (_) {
        status.textContent = "Could not send right now. Email support@xfeaso.com directly.";
        status.className = "err";
      }
      send.disabled = false;
      send.textContent = "Get Early Access";
    });
  }
})();
