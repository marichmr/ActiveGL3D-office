// ActiveGL2D / ActiveGL3D web demo data.
// Reuses the Office add-in graph.js unchanged: the same
// renderer that runs inside Excel / PowerPoint / Word
// runs here in a plain browser. Demo payloads use the
// NVHLab embed format (applyNvhlabPayload).
//
// Tab 1 is the live wave surface (showWaveDemo in
// graph.js): ripples animate continuously, Space
// pauses. It takes no sample file, so a leftover
// samples/waterfall.json from an older demo publish
// is ignored.
// Replacing a 2D sample graph: put an NVHLab payload
// JSON file in samples/ with the same name
// (autospectrum.json, order.json, cpb.json) and
// publish again - no code change needed. If a sample
// file is missing or invalid, the built-in simulated
// data below is shown instead. See README-DEMO.md
// for the payload format and for adding a new tab.
(function () {
  "use strict";

  function autospectrum2d() {
    const n = 801, a = [], b = [];
    for (let i = 0; i < n; i++) {
      const f = i * 2.5;                  // 0..2000 Hz
      let v = 38 + 10 * Math.exp(-f / 300);
      const peaks = [[50, 42], [100, 30], [150, 22],
                     [317, 34], [634, 20], [951, 14],
                     [1240, 18], [1680, 10]];
      for (const p of peaks)
        v += p[1] * Math.exp(-Math.pow(f - p[0], 2) / 90);
      a.push(Math.round(v * 10) / 10);
      b.push(Math.round((v - 7 - 4 * Math.sin(f / 210)) * 10) / 10);
    }
    return {
      graphType: "2d",
      name: "Autospectrum (Mic 1)",
      title: "Autospectrum (Mic 1 / Mic 2)",
      subtitle: "Working: Input: FFT Analyzer - live web demo",
      xFirst: 0, xDelta: 2.5, xUnit: "Hz",
      isDb: true, dbReference: 2e-5, amplitudeUnit: "Pa",
      series: [
        { name: "Autospectrum (Mic 1)", values: a },
        { name: "Autospectrum (Mic 2)", values: b }
      ]
    };
  }

  function order2d() {
    const n = 601, total = [], o1 = [], o2 = [], o4 = [];
    for (let i = 0; i < n; i++) {
      const t = i * 0.05;                 // 0..30 s run-up
      const r = t / 30;
      const v1 = 0.04 + 0.52 * Math.pow(r, 2.2)
        * (1 + 0.18 * Math.sin(t * 1.7));
      const v2 = 0.02 + 0.30 * Math.pow(r, 1.6)
        * Math.exp(-Math.pow(t - 21, 2) / 55);
      const v4 = 0.01 + 0.16 * Math.pow(r, 3)
        * (1 + 0.25 * Math.sin(t * 2.9 + 1));
      o1.push(+v1.toFixed(4)); o2.push(+v2.toFixed(4));
      o4.push(+v4.toFixed(4));
      total.push(+Math.sqrt(v1 * v1 + v2 * v2 + v4 * v4
        + 0.002).toFixed(4));
    }
    return {
      graphType: "2d",
      name: "Order Amplitude (Run-up)",
      title: "Vold-Kalman Order Amplitude (Run-up)",
      subtitle: "Working: Input: Order Tracking - live web demo",
      xFirst: 0, xDelta: 0.05, xUnit: "s",
      isDb: false, dbReference: 2e-5, amplitudeUnit: "Pa",
      series: [
        { name: "Total Amplitude", values: total, bipolar: false },
        { name: "Order 1 Amplitude", values: o1, bipolar: false },
        { name: "Order 2 Amplitude", values: o2, bipolar: false },
        { name: "Order 4 Amplitude", values: o4, bipolar: false }
      ]
    };
  }

  function cpb2d() {
    const centers = [], values = [];
    for (let k = 0; k < 31; k++) {
      const f = 10 * Math.pow(2, k / 3);  // 10 Hz .. 10 kHz
      centers.push(Math.round(f * 10) / 10);
      let v = 52 + 26 * Math.exp(-Math.pow(
        Math.log2(f / 250), 2) / 1.4)
        + 14 * Math.exp(-Math.pow(Math.log2(f / 2000), 2) / 0.8)
        - 9 * Math.max(0, Math.log2(f / 4000));
      values.push(Math.round(v * 10) / 10);
    }
    return {
      graphType: "2d", kind: "CPB",
      name: "CPB 1/3 Octave (Mic 1)",
      title: "CPB 1/3 Octave (Mic 1)",
      subtitle: "Working: Input: CPB Analyzer - live web demo",
      xFirst: centers[0], xDelta: 1, xValues: centers,
      xUnit: "Hz",
      isDb: true, dbReference: 2e-5, amplitudeUnit: "Pa",
      series: [{ name: "CPB 1/3 Octave (Mic 1)", values: values }]
    };
  }

  const DEMOS = {
    autospectrum: autospectrum2d,
    order: order2d,
    cpb: cpb2d
  };

  // Optional external samples: samples/<name>.json in
  // NVHLab payload format replaces the built-in data.
  const SAMPLE_FILES = {
    autospectrum: "samples/autospectrum.json",
    order: "samples/order.json",
    cpb: "samples/cpb.json"
  };
  const sampleCache = {};
  let currentDemo = "wave";

  async function loadSample(name) {
    if (name in sampleCache) return sampleCache[name];
    let payload = null;
    const file = SAMPLE_FILES[name];
    if (file && typeof fetch !== "undefined") {
      try {
        const res = await fetch(file + "?v=5");
        if (res.ok) {
          const data = await res.json();
          if (data && typeof data === "object")
            payload = data;
        }
      } catch (err) { payload = null; }
    }
    sampleCache[name] = payload;
    return payload;
  }

  async function show(name) {
    currentDemo = name;
    document.querySelectorAll("[data-demo]").forEach(btn => {
      btn.classList.toggle("on", btn.dataset.demo === name);
    });
    const api = window.ActiveGL3D;
    let ok = false;
    if (name === "wave") {
      // Live rippling surface, animated by graph.js.
      ok = !!(api && api.showWaveDemo && api.showWaveDemo());
    } else {
      const make = DEMOS[name] || autospectrum2d;
      const payload = (await loadSample(name)) || make();
      if (currentDemo !== name) return false;
      ok = !!(api && api._test
        && api._test.applyNvhlabPayload(payload));
    }
    const note = document.getElementById("demoNote");
    if (note) note.textContent = ok
      ? (name === "wave"
          ? "Live wave surface. Drag to rotate, wheel to zoom, "
            + "Space pauses the ripples, Ctrl+click places the "
            + "cursor. Right-click (or Properties) for the full "
            + "property pages."
          : "Right-click the graph (or Properties) for the full "
            + "property pages. Drag to rotate / pan, wheel to zoom, "
            + "arrow keys move the cursor.")
      : "Graph failed to load - please reload the page.";
    return !!ok;
  }

  // The Properties button floats over the graph title
  // row. Its top must follow the tab bar height: at
  // browser zoom / narrow widths the tabs wrap to two
  // rows and a fixed top put the button on the tabs.
  function placePropsBtn() {
    const bar = document.querySelector(".tabsBar");
    const btn = document.getElementById("ag3dPropsBtn");
    if (bar && btn)
      btn.style.top = (bar.offsetHeight + 6) + "px";
  }

  function start() {
    window.ActiveGL3D.init();
    // Keep the Properties button inside the demo card
    // instead of fixed at the page corner.
    const card = document.getElementById("demoCard");
    const btn = document.getElementById("ag3dPropsBtn");
    if (card && btn) card.appendChild(btn);
    placePropsBtn();
    window.addEventListener("resize", placePropsBtn);
    document.querySelectorAll("[data-demo]").forEach(el => {
      el.addEventListener("click", () => {
        placePropsBtn();
        show(el.dataset.demo);
      });
    });
    show("wave");
  }

  if (typeof module !== "undefined" && module.exports) {
    module.exports = { DEMOS, SAMPLE_FILES,
                       autospectrum2d, order2d, cpb2d };
  } else if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", start);
  } else {
    start();
  }
})();
