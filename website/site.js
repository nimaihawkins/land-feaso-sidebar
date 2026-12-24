(function () {
  "use strict";

  // 1. Hero Interactive 3D Sales-Rate & Civil Construction Period Simulator
  const salesSlider = document.getElementById("sales-rate-slider");
  const civilSlider = document.getElementById("civil-period-slider");
  const rateOut = document.getElementById("sim-rate");
  const civilOut = document.getElementById("sim-civil");
  const settleOut = document.getElementById("sim-settle");
  const debtOut = document.getElementById("sim-debt");
  const marginOut = document.getElementById("sim-margin");
  const irrOut = document.getElementById("sim-irr");
  const heroBars = [].slice.call(document.querySelectorAll("#hero-cf-bars .iso-bar"));
  const isoL4Irr = document.getElementById("iso-l4-irr");
  const isoL4End = document.getElementById("iso-l4-end");

  function computeSim(rate, civilMths) {
    // Grounded illustrative scaling for a 1,200-lot, 12-stage project
    const months = Math.round(6 + (1200 / rate) * 0.92 + civilMths * 1.35);
    const startYear = 2027, startMonth = 0; // Jan-27
    const endDate = new Date(startYear, startMonth + months, 1);
    const endTxt = endDate.toLocaleDateString("en-AU", { month: "short", year: "2-digit" });
    const peakDebt = Math.max(24, 48.5 + (12 - rate) * 2.1 + (civilMths - 9) * 2.4);
    const margin = Math.min(34.5, Math.max(14.5, 25.4 + (rate - 12) * 0.55 - (civilMths - 9) * 0.42));
    const irr = Math.min(32.0, Math.max(9.5, 21.2 + (rate - 12) * 0.85 - (civilMths - 9) * 0.65));

    if (rateOut) rateOut.textContent = `${rate} lots/mth`;
    if (civilOut) civilOut.textContent = `${civilMths} months`;
    if (settleOut) settleOut.textContent = `M${months} (${endTxt})`;
    if (debtOut) debtOut.textContent = `$${peakDebt.toFixed(1)}M`;
    if (marginOut) marginOut.textContent = `${margin.toFixed(1)}%`;
    if (irrOut) irrOut.textContent = `${irr.toFixed(1)}%`;
    if (isoL4Irr) isoL4Irr.textContent = `${irr.toFixed(1)}%`;
    if (isoL4End) isoL4End.textContent = `M${months}`;

    // Animate 3D cashflow bars dynamically with both sales rate and civil period
    const speedFactor = (rate - 5) / 15; // 0..1
    const civilFactor = (civilMths - 6) / 8; // 0..1
    heroBars.forEach((b, i) => {
      const base = [18, 28, 36, 22, 34, 48, 62, 52][i] || 30;
      const shift = i < 3
        ? (1 - speedFactor) * 14 + civilFactor * 16
        : speedFactor * 24 - civilFactor * 10;
      const h = Math.max(12, Math.min(96, base + shift));
      b.style.height = `${h}%`;
    });
  }

  let simPaused = false;
  let simDir = 1;
  let simRate = 12;
  let simCivil = 9;
  if (salesSlider && civilSlider) {
    computeSim(simRate, simCivil);
    salesSlider.addEventListener("input", () => {
      simPaused = true;
      simRate = Number(salesSlider.value);
      computeSim(simRate, simCivil);
    });
    civilSlider.addEventListener("input", () => {
      simPaused = true;
      simCivil = Number(civilSlider.value);
      computeSim(simRate, simCivil);
    });
    setInterval(() => {
      if (simPaused) return;
      simRate += simDir;
      if (simRate >= 18) simDir = -1;
      if (simRate <= 8) simDir = 1;
      salesSlider.value = String(simRate);
      computeSim(simRate, simCivil);
    }, 1050);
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
      label: "Base Case: 12 lots/mth · Global Mode",
      bars: [
        { left: 6, width: 22, cls: "sales", pill: "Sales-Led" },
        { left: 16, width: 26, cls: "qps", pill: "QPS-Gated" },
        { left: 28, width: 28, cls: "const", pill: "Const-Led" },
        { left: 42, width: 52, cls: "prec", pill: "Rolling Precinct" },
      ],
      end: "Final Settle: M110",
    },
    {
      label: "Slow Market: 8 lots/mth · By Year Mode",
      bars: [
        { left: 6, width: 28, cls: "sales", pill: "Sales-Led" },
        { left: 22, width: 32, cls: "qps", pill: "QPS-Gated" },
        { left: 38, width: 26, cls: "sales", pill: "Sales-Led" },
        { left: 50, width: 46, cls: "prec", pill: "Rolling Precinct" },
      ],
      end: "Final Settle: M156 (+46m)",
    },
    {
      label: "Strong Demand: 18 lots/mth · Parallel Civils",
      bars: [
        { left: 6, width: 17, cls: "sales", pill: "Sales-Led" },
        { left: 13, width: 22, cls: "qps", pill: "QPS-Gated" },
        { left: 21, width: 27, cls: "const", pill: "Const-Led" },
        { left: 31, width: 41, cls: "prec", pill: "Rolling Precinct" },
      ],
      end: "Final Settle: M79 (-31m)",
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
        status.textContent = "Thanks, I've got your details and will be in touch shortly.";
        status.className = "ok";
      } catch (_) {
        status.textContent = "Could not send right now. Email support@xfeaso.com directly.";
        status.className = "err";
      }
      send.disabled = false;
      send.textContent = "Get early access";
    });
  }
})();
