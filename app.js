/* Dashboard rendering. Data: assets/data.js. Calculations: assets/wfm.js. Charts: Chart.js. */
(function () {
  "use strict";
  const data = window.WFM_DATA;
  const meta = data.meta;
  const K = meta.skills.length;
  const D = meta.dates.length;
  const I = meta.intervals.length;
  const DEFAULTS = Object.assign({}, meta.settings);
  let settings = Object.assign({}, DEFAULTS);
  let model = WFM.buildModel(data, settings);
  const state = { day: Math.max(0, meta.dates.indexOf(meta.default_date)), skill: K, heat: "calls" };
  const charts = {};

  // ------------------------------------------------------------------ helpers
  const $ = (id) => document.getElementById(id);
  const css = (name) => getComputedStyle(document.documentElement).getPropertyValue(name).trim();
  const WEEKDAYS = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const asDate = (iso) => new Date(iso + "T00:00:00Z");
  const longDate = (iso) => { const d = asDate(iso); return `${WEEKDAYS[d.getUTCDay()]} ${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`; };
  const shortDate = (iso) => { const d = asDate(iso); return `${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]}`; };
  const minus = "−";
  const fmt = {
    int: (v) => (v == null ? "–" : Math.round(v).toLocaleString("en-GB")),
    one: (v) => (v == null ? "–" : v.toFixed(1)),
    pct0: (v) => (v == null ? "–" : `${(v * 100).toFixed(0)}%`),
    pct1: (v) => (v == null ? "–" : `${(v * 100).toFixed(1)}%`),
    spct0: (v) => (v == null ? "–" : `${v > 0.0005 ? "+" : v < -0.0005 ? minus : ""}${Math.abs(v * 100).toFixed(0)}%`),
    spct1: (v) => (v == null ? "–" : `${v > 0.00005 ? "+" : v < -0.00005 ? minus : ""}${Math.abs(v * 100).toFixed(1)}%`),
    sint: (v) => (v == null ? "–" : `${v > 0 ? "+" : v < 0 ? minus : ""}${Math.abs(v)}`),
    sec: (v) => (v == null ? "–" : `${Math.round(v)} s`),
  };
  const slaText = () => `${fmt.pct0(settings.sl_target)} of calls in ${settings.sl_seconds} seconds`;

  function el(tag, props, children) {
    const node = document.createElement(tag);
    if (props) for (const [k, v] of Object.entries(props)) {
      if (k === "text") node.textContent = v;
      else if (k === "className") node.className = v;
      else if (k.startsWith("on")) node.addEventListener(k.slice(2), v);
      else node.setAttribute(k, v);
    }
    for (const child of children || []) if (child != null) node.append(child);
    return node;
  }
  const chip = (status, icon, label) => el("span", { className: `chip ${status}` }, [el("span", { "aria-hidden": "true", text: icon }), label]);
  function flagChip(flag) {
    if (flag.startsWith("UNDER")) return chip("critical", "▲", flag);
    if (flag.startsWith("OVER")) return chip("warning", "▼", flag);
    if (flag === "ON PLAN") return chip("good", "●", flag);
    return chip("neutral", "–", flag);
  }
  const metChip = (met) => (met ? chip("good", "✓", "Met") : chip("critical", "✕", "Missed"));
  const beyond = (v) => v != null && Math.abs(v) > settings.variance_tolerance;

  // ------------------------------------------------------------------ chart setup
  const crosshair = {
    id: "crosshair",
    afterDatasetsDraw(chart) {
      const active = chart.tooltip && chart.tooltip.getActiveElements();
      if (!active || !active.length) return;
      const x = active[0].element.x;
      const { top, bottom } = chart.chartArea;
      const ctx = chart.ctx;
      ctx.save();
      ctx.strokeStyle = css("--axis");
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(x, top);
      ctx.lineTo(x, bottom);
      ctx.stroke();
      ctx.restore();
    },
  };
  const toleranceBand = {
    id: "toleranceBand",
    beforeDatasetsDraw(chart, args, opts) {
      if (!opts || !opts.value) return;
      const { left, right } = chart.chartArea;
      const y = chart.scales.y;
      const top = y.getPixelForValue(opts.value), bottom = y.getPixelForValue(-opts.value);
      const ctx = chart.ctx;
      ctx.save();
      ctx.fillStyle = css("--neutral-wash");
      ctx.fillRect(left, top, right - left, bottom - top);
      ctx.restore();
    },
  };

  function baseOptions({ yTick, yMax, yMin, legend = true, crosshairOn = true, tooltipLabel, counts = false }) {
    const text1 = css("--text-primary"), text2 = css("--text-secondary");
    return {
      responsive: true,
      maintainAspectRatio: false,
      animation: false,
      interaction: { mode: "index", intersect: false },
      plugins: {
        legend: {
          display: legend,
          position: "bottom",
          labels: { color: text1, usePointStyle: true, boxWidth: 18, boxHeight: 8, padding: 14, font: { size: 12 },
                    sort: (a, b) => a.datasetIndex - b.datasetIndex },
        },
        tooltip: {
          backgroundColor: css("--surface-1"), titleColor: text2, bodyColor: text1,
          borderColor: css("--axis"), borderWidth: 1, padding: 10, usePointStyle: true,
          boxWidth: 14, boxHeight: 2, bodyFont: { size: 13 },
          callbacks: { label: tooltipLabel },
        },
        crosshair: crosshairOn,
      },
      scales: {
        x: {
          grid: { display: false },
          border: { color: css("--axis") },
          ticks: { color: text2, maxRotation: 0, autoSkip: true, autoSkipPadding: 10, font: { size: 11 } },
        },
        y: {
          min: yMin, max: yMax, beginAtZero: yMin == null,
          grid: { color: css("--grid") },
          border: { display: false },
          ticks: Object.assign({ color: text2, font: { size: 11 }, callback: yTick, maxTicksLimit: 6 }, counts ? { precision: 0 } : {}),
        },
      },
    };
  }
  const valueFirst = (format) => (ctx) => ` ${format(ctx.raw)}   ${ctx.dataset.label}`;
  function draw(id, config) {
    if (charts[id]) charts[id].destroy();
    charts[id] = new Chart($(id), config);
  }
  const barStyle = (color) => ({ backgroundColor: color, hoverBackgroundColor: color, borderRadius: 4,
                                 borderSkipped: "start", maxBarThickness: 24, pointStyle: "rect" });
  const lineStyle = (color, extra) => Object.assign({ borderColor: color, backgroundColor: color, borderWidth: 2,
    pointRadius: 0, pointHoverRadius: 4, pointHitRadius: 12, pointStyle: "line", tension: 0, spanGaps: false,
    borderJoinStyle: "round", borderCapStyle: "round" }, extra || {});

  // ------------------------------------------------------------------ filters
  function fillFilters() {
    const dateSel = $("date");
    dateSel.replaceChildren(...meta.dates.map((iso, d) =>
      el("option", { value: String(d), text: `${longDate(iso)}${model.planDay[d] < 0 ? " (no plan)" : ""}` })));
    const skillSel = $("skill");
    skillSel.replaceChildren(el("option", { value: String(K), text: "All skills (pooled)" }),
      ...meta.skills.map((s, k) => el("option", { value: String(k), text: s })));
    dateSel.value = String(state.day);
    skillSel.value = String(state.skill);
    dateSel.addEventListener("change", () => { state.day = Number(dateSel.value); render(); });
    skillSel.addEventListener("change", () => { state.skill = Number(skillSel.value); render(); });
    $("prev-day").addEventListener("click", () => setDay(state.day - 1));
    $("next-day").addEventListener("click", () => setDay(state.day + 1));

    const inputs = { "in-sl": ["sl_target", 100], "in-slsec": ["sl_seconds", 1], "in-acw": ["acw_seconds", 1],
                     "in-shrink": ["shrinkage", 100], "in-occ": ["max_occupancy", 100], "in-tol": ["variance_tolerance", 100] };
    const showInputs = () => { for (const [id, [key, scale]] of Object.entries(inputs)) $(id).value = +(settings[key] * scale).toFixed(2); };
    showInputs();
    let timer = null;
    for (const [id, [key, scale]] of Object.entries(inputs)) {
      $(id).addEventListener("input", () => {
        clearTimeout(timer);
        timer = setTimeout(() => {
          const next = Object.assign({}, settings);
          for (const [id2, [key2, scale2]] of Object.entries(inputs)) {
            const v = Number($(id2).value);
            if (Number.isFinite(v)) next[key2] = v / scale2;
          }
          next.sl_target = Math.min(0.99, Math.max(0.01, next.sl_target));
          next.shrinkage = Math.min(0.8, Math.max(0, next.shrinkage));
          next.max_occupancy = Math.min(1, Math.max(0.1, next.max_occupancy));
          next.sl_seconds = Math.max(1, next.sl_seconds);
          next.acw_seconds = Math.max(0, next.acw_seconds);
          next.variance_tolerance = Math.max(0.01, next.variance_tolerance);
          settings = next;
          model = WFM.buildModel(data, settings);
          render();
        }, 250);
      });
    }
    $("reset").addEventListener("click", () => {
      settings = Object.assign({}, DEFAULTS);
      model = WFM.buildModel(data, settings);
      showInputs();
      render();
    });
  }
  function setDay(d) {
    state.day = Math.min(D - 1, Math.max(0, d));
    $("date").value = String(state.day);
    render();
  }

  // ------------------------------------------------------------------ sections
  function renderGlance() {
    const d = state.day, k = state.skill, iso = meta.dates[d];
    const s = WFM.daySummary(model, d, k);
    const p = model.planDay[d];
    $("glance-h").textContent = `Day at a glance: ${longDate(iso)}${k < K ? ` · ${meta.skills[k]}` : ""}`;
    $("plan-line").textContent = p >= 0
      ? `Plan: weekly forecast published ${longDate(data.plan.published[p])} from the previous ${settings.forecast_weeks} weeks.`
      : `No plan for this date: the plan starts ${longDate(meta.dates[data.plan.days[0]])}, once four full weeks of history exist. Actuals and Erlang C needs are still shown.`;
    const rows = Array.from({ length: I }, (_, i) => WFM.intervalRow(model, d, i, k));
    const counts = { UNDER: 0, OVER: 0, "ON PLAN": 0 };
    for (const r of rows) for (const key of Object.keys(counts)) if (r.flag.startsWith(key)) counts[key] += 1;

    const tile = (label, value, ...delta) => el("div", { className: "tile" }, [
      el("p", { className: "label", text: label }), el("p", { className: "value", text: value }),
      el("p", { className: "delta" }, delta)]);
    const vsPlan = (pct, planText) => (pct == null ? ["no plan for this date"] :
      [el("strong", { text: fmt.spct1(pct) }), ` vs plan ${planText}`]);
    $("tiles").replaceChildren(
      tile("Calls offered", fmt.int(s.offered), ...vsPlan(s.varCallsPct, fmt.one(s.planCalls))),
      tile(`Service level (${fmt.pct0(settings.sl_target)}/${settings.sl_seconds})`, fmt.pct1(s.sl),
        s.sl == null ? "" : metChip(s.sl >= settings.sl_target), ` target ${fmt.pct0(settings.sl_target)}`),
      tile("Abandon rate", fmt.pct1(s.abandonRate),
        s.abandonRate == null ? "" : metChip(s.abandonRate <= settings.abandon_target), ` target ${fmt.pct0(settings.abandon_target)}`),
      tile("Average speed of answer", fmt.sec(s.asa), "answered calls only"),
      tile("Average handle time", fmt.sec(s.aht), ...vsPlan(s.varAhtPct, fmt.sec(s.planAht))),
      tile("Peak agents needed (Erlang C)", fmt.int(s.peakReqActual),
        s.hasPlan ? `plan ${s.peakReqPlan}; schedule ${s.peakSchedActual} with ${fmt.pct0(settings.shrinkage)} shrinkage`
                  : `schedule ${s.peakSchedActual} with ${fmt.pct0(settings.shrinkage)} shrinkage`),
      el("div", { className: "tile" }, [
        el("p", { className: "label", text: "Intervals that needed more agents than planned" }),
        el("p", { className: "value", text: s.hasPlan ? `${counts.UNDER} of ${I}` : "–" }),
        el("p", { className: "delta" }, s.hasPlan
          ? [flagChip(`OVER ${counts.OVER}`), " ", chip("good", "●", `ON PLAN ${counts["ON PLAN"]}`)]
          : ["needs a plan"]),
      ]),
    );
    return rows;
  }

  function renderIntraday(rows) {
    const labels = meta.intervals;
    const k = state.skill;
    $("interval-caption").textContent = `${longDate(meta.dates[state.day])}, ${k < K ? meta.skills[k] : "all skills pooled"}`;
    document.querySelectorAll(".js-sla").forEach((n) => { n.textContent = slaText(); });
    const s1 = css("--series-1"), s2 = css("--series-2"), s3 = css("--series-3"), muted = css("--text-secondary");

    draw("chart-calls", {
      type: "bar",
      data: { labels, datasets: [
        Object.assign({ type: "bar", label: "Actual calls", data: rows.map((r) => r.offered), order: 2 }, barStyle(s1)),
        lineStyle(s2, { type: "line", label: "Plan calls", data: rows.map((r) => r.planCalls), order: 1 }),
      ] },
      options: baseOptions({ counts: true, tooltipLabel: valueFirst((v) => (v == null ? "no plan" : Number.isInteger(v) ? String(v) : v.toFixed(1))) }),
      plugins: [crosshair],
    });

    draw("chart-sl", {
      type: "line",
      data: { labels, datasets: [
        lineStyle(s1, { label: "Service level", data: rows.map((r) => r.sl), pointRadius: 3, pointBorderColor: css("--surface-1"), pointBorderWidth: 2, pointStyle: "circle" }),
        lineStyle(s2, { label: "Abandon rate", data: rows.map((r) => r.abandonRate), pointRadius: 3, pointBorderColor: css("--surface-1"), pointBorderWidth: 2, pointStyle: "circle" }),
        lineStyle(muted, { label: `SL target (${fmt.pct0(settings.sl_target)})`, data: rows.map(() => settings.sl_target), borderDash: [6, 4], borderWidth: 1.5, pointHoverRadius: 0 }),
      ] },
      options: baseOptions({ yMax: 1, yTick: (v) => `${Math.round(v * 100)}%`,
        tooltipLabel: valueFirst((v) => (v == null ? "no calls" : `${(v * 100).toFixed(0)}%`)) }),
      plugins: [crosshair],
    });

    draw("chart-agents", {
      type: "bar",
      data: { labels, datasets: [
        Object.assign({ type: "bar", label: "Agents taking calls", data: rows.map((r) => r.activeAgents), order: 3 }, barStyle(s1)),
        lineStyle(s2, { type: "line", label: "Needed (plan)", data: rows.map((r) => r.reqPlan), stepped: "middle", order: 2 }),
        lineStyle(s3, { type: "line", label: "Needed (actual calls)", data: rows.map((r) => r.reqActual), stepped: "middle", order: 1 }),
      ] },
      options: baseOptions({ counts: true, tooltipLabel: valueFirst((v) => (v == null ? "no plan" : String(v))) }),
      plugins: [crosshair],
    });

    // Interval table (the table view for all three charts)
    const head = ["Interval", "Plan", "Actual", "Var", "Plan AHT", "Actual AHT", "AHT var", `SL (${settings.sl_seconds} s)`,
                  "Abandon", "ASA", "Need (plan)", "Need (actual)", "Active", "Flag"];
    const body = rows.map((r) => {
      const slCls = r.offered ? (r.sl >= settings.sl_target ? "hit" : "miss") : "";
      const abCls = r.offered ? (r.abandonRate <= settings.abandon_target ? "hit" : "miss") : "";
      return el("tr", null, [
        el("td", { text: r.interval }), el("td", { text: fmt.one(r.planCalls) }), el("td", { text: fmt.int(r.offered) }),
        el("td", { className: beyond(r.varCallsPct) ? "off" : "", text: fmt.spct0(r.varCallsPct) }),
        el("td", { text: r.planAht == null ? "–" : fmt.int(r.planAht) }), el("td", { text: r.aht == null ? "–" : fmt.int(r.aht) }),
        el("td", { className: beyond(r.varAhtPct) ? "off" : "", text: fmt.spct0(r.varAhtPct) }),
        el("td", { className: slCls, text: fmt.pct0(r.sl) }), el("td", { className: abCls, text: fmt.pct0(r.abandonRate) }),
        el("td", { text: r.asa == null ? "–" : fmt.int(r.asa) }),
        el("td", { text: r.reqPlan == null ? "–" : String(r.reqPlan) }), el("td", { text: String(r.reqActual) }),
        el("td", { text: String(r.activeAgents) }), el("td", null, [flagChip(r.flag)]),
      ]);
    });
    const s = WFM.daySummary(model, state.day, k);
    body.push(el("tr", { className: "total" }, [
      el("td", { text: "Day" }), el("td", { text: fmt.one(s.planCalls) }), el("td", { text: fmt.int(s.offered) }),
      el("td", { className: beyond(s.varCallsPct) ? "off" : "", text: fmt.spct0(s.varCallsPct) }),
      el("td", { text: s.planAht == null ? "–" : fmt.int(s.planAht) }), el("td", { text: s.aht == null ? "–" : fmt.int(s.aht) }),
      el("td", { className: beyond(s.varAhtPct) ? "off" : "", text: fmt.spct0(s.varAhtPct) }),
      el("td", { className: s.sl >= settings.sl_target ? "hit" : "miss", text: fmt.pct0(s.sl) }),
      el("td", { className: s.abandonRate <= settings.abandon_target ? "hit" : "miss", text: fmt.pct0(s.abandonRate) }),
      el("td", { text: fmt.int(s.asa) }), el("td", { text: s.peakReqPlan == null ? "–" : `${s.peakReqPlan} peak` }),
      el("td", { text: `${s.peakReqActual} peak` }), el("td", { text: `${s.activeAgents} day` }), el("td", { text: "" }),
    ]));
    $("interval-table").replaceChildren(el("thead", null, [el("tr", null, head.map((h) => el("th", { scope: "col", text: h })))]),
      el("tbody", null, body));
  }

  function planDays() { return meta.dates.map((_, d) => d).filter((d) => model.planDay[d] >= 0); }

  function renderPlan() {
    const k = state.skill;
    const acc = WFM.accuracy(model);
    const skillName = k === K ? "All skills" : meta.skills[k];
    const day = acc.find((a) => a.level === "Day" && a.skill === skillName);
    const iv = acc.find((a) => a.level === "30-min interval" && a.skill === skillName);
    const tile = (label, value, delta) => el("div", { className: "tile" }, [
      el("p", { className: "label", text: label }), el("p", { className: "value", text: value }), el("p", { className: "delta", text: delta })]);
    $("accuracy-tiles").replaceChildren(
      tile("Daily volume error (WAPE)", fmt.pct1(day.wape), `randomness alone: ${fmt.pct1(day.pairedFloor)}`),
      tile("Interval volume error (WAPE)", fmt.pct1(iv.wape), `randomness alone: ${fmt.pct1(iv.pairedFloor)}`),
      tile("Volume bias", fmt.spct1(day.bias), "actual vs plan over the plan period"),
      tile(`Days within ±${fmt.pct0(settings.variance_tolerance)}`, fmt.pct0(day.withinTolerance), `of ${day.periods} plan days`),
    );

    const days = planDays();
    const sums = days.map((d) => WFM.daySummary(model, d, k));
    const tol = settings.variance_tolerance;
    const low = css("--div-low"), mid = css("--div-mid"), high = css("--div-high"), ink = css("--text-primary");
    const colour = (v) => (v == null ? mid : v > tol ? high : v < -tol ? low : mid);
    const legend = (id) => $(id).replaceChildren(
      ...[[low, `Below plan by more than ${fmt.pct0(tol)}`], [mid, `Within ±${fmt.pct0(tol)}`], [high, `Above plan by more than ${fmt.pct0(tol)}`]]
        .map(([c, t]) => el("li", null, [el("span", { className: "swatch", style: `background:${c}` }), t])));
    legend("legend-volume");
    legend("legend-aht");
    const selected = days.indexOf(state.day);
    const variance = (id, values, detail) => draw(id, {
      type: "bar",
      data: { labels: days.map((d) => shortDate(meta.dates[d])), datasets: [Object.assign(barStyle(mid), {
        label: "Deviation from plan", data: values, backgroundColor: values.map(colour), hoverBackgroundColor: values.map(colour),
        borderColor: values.map((_, i) => (i === selected ? ink : "transparent")), borderWidth: values.map((_, i) => (i === selected ? 2 : 0)),
        borderSkipped: "start", borderRadius: 3, maxBarThickness: 14 })] },
      options: Object.assign(baseOptions({ legend: false, crosshairOn: false, yTick: (v) => `${Math.round(v * 100)}%`,
        tooltipLabel: (ctx) => detail(ctx.dataIndex) }), {
        onClick: (evt, elements) => { if (elements.length) setDay(days[elements[0].index]); },
        plugins: Object.assign(baseOptions({ legend: false, crosshairOn: false, tooltipLabel: (ctx) => detail(ctx.dataIndex) }).plugins,
          { toleranceBand: { value: tol } }),
      }),
      plugins: [toleranceBand],
    });
    variance("chart-volume", sums.map((s) => s.varCallsPct),
      (i) => [` ${fmt.spct1(sums[i].varCallsPct)}   vs plan`, ` ${fmt.int(sums[i].offered)} calls, plan ${fmt.one(sums[i].planCalls)}`]);
    variance("chart-aht", sums.map((s) => s.varAhtPct),
      (i) => [` ${fmt.spct1(sums[i].varAhtPct)}   vs plan`, ` ${fmt.sec(sums[i].aht)}, plan ${fmt.sec(sums[i].planAht)}`]);

    // Weekly and daily tables
    const weeks = new Map();
    days.forEach((d, i) => {
      const date = asDate(meta.dates[d]);
      const monday = new Date(date.getTime() - ((date.getUTCDay() + 6) % 7) * 86400000).toISOString().slice(0, 10);
      const w = weeks.get(monday) || { days: 0, plan: 0, offered: 0, planWork: 0, talk: 0, answered: 0, hoursPlan: 0, hoursActual: 0 };
      const s = sums[i];
      w.days += 1; w.plan += s.planCalls; w.offered += s.offered; w.planWork += s.planWork;
      w.talk += s.talkSum; w.answered += s.answered; w.hoursPlan += s.agentHoursPlan; w.hoursActual += s.agentHoursActual;
      weeks.set(monday, w);
    });
    const acw = settings.acw_seconds;
    const table = (id, head, rows) => $(id).replaceChildren(
      el("thead", null, [el("tr", null, head.map((h) => el("th", { scope: "col", text: h })))]),
      el("tbody", null, rows.map((cells) => el("tr", null, cells.map(([text, cls]) => el("td", { text, className: cls || "" }))))));
    table("weekly-table", ["Week starting", "Days", "Plan calls", "Actual", "Var", "Plan AHT", "Actual AHT", "AHT var", "Agent-hours plan", "Agent-hours actual"],
      [...weeks.entries()].map(([monday, w]) => {
        const v = w.offered / w.plan - 1, pa = w.planWork / w.plan + acw, a = w.talk / w.answered + acw, va = a / pa - 1;
        return [[longDate(monday)], [String(w.days)], [fmt.one(w.plan)], [fmt.int(w.offered)], [fmt.spct1(v), beyond(v) ? "off" : ""],
                [fmt.sec(pa)], [fmt.sec(a)], [fmt.spct1(va), beyond(va) ? "off" : ""], [fmt.one(w.hoursPlan)], [fmt.one(w.hoursActual)]];
      }));
    table("daily-table", ["Date", "Plan calls", "Actual", "Var", "Plan AHT", "Actual AHT", "AHT var", "SL", "Abandon", "Agent-hours plan", "Agent-hours actual"],
      sums.map((s) => [[longDate(s.date)], [fmt.one(s.planCalls)], [fmt.int(s.offered)], [fmt.spct1(s.varCallsPct), beyond(s.varCallsPct) ? "off" : ""],
        [fmt.sec(s.planAht)], [fmt.sec(s.aht)], [fmt.spct1(s.varAhtPct), beyond(s.varAhtPct) ? "off" : ""], [fmt.pct1(s.sl)], [fmt.pct1(s.abandonRate)],
        [fmt.one(s.agentHoursPlan)], [fmt.one(s.agentHoursActual)]]));
    return { day, iv };
  }

  // Heatmap: skills x intervals over all days, sequential blue ramp
  const RAMP = ["--seq-100", "--seq-200", "--seq-300", "--seq-400", "--seq-500", "--seq-600", "--seq-700"];
  function renderHeatmap() {
    const metric = state.heat;
    const rowsK = metric === "calls" ? [...Array(K).keys()] : [...Array(K).keys(), K];
    const value = (k, i) => {
      let off = 0, ans = 0, sl = 0;
      for (let d = 0; d < D; d++) { const j = model.at(d, i, k); off += model.offered[j]; ans += model.answered[j]; sl += model.inSL[j]; }
      if (metric === "calls") return off / D;
      if (metric === "sl") return off ? sl / off : null;
      return off ? (off - ans) / off : null;
    };
    const grid = rowsK.map((k) => meta.intervals.map((_, i) => value(k, i)));
    const flat = grid.flat().filter((v) => v != null);
    const lo = Math.min(...flat), hi = Math.max(...flat);
    const label = (v) => (v == null ? "no calls" : metric === "calls" ? `${v.toFixed(2)} calls per day` : `${(v * 100).toFixed(1)}%`);
    const tip = $("tooltip");
    const show = (evt, text, sub) => {
      tip.replaceChildren(el("strong", { text }), sub);
      tip.hidden = false;
      const r = evt.target.getBoundingClientRect();
      tip.style.left = `${Math.min(window.innerWidth - 250, r.left)}px`;
      tip.style.top = `${r.bottom + 6}px`;
    };
    const hide = () => { tip.hidden = true; };
    const head = el("tr", null, [el("th", { scope: "col", text: "" }),
      ...meta.intervals.map((t) => el("th", { scope: "col", className: "rot" }, [el("span", { text: t })]))]);
    const body = rowsK.map((k, r) => el("tr", { className: k === state.skill ? "selected" : "" }, [
      el("th", { scope: "row", text: k === K ? "All skills" : meta.skills[k] }),
      ...grid[r].map((v, i) => {
        const t = v == null || hi === lo ? 0 : (v - lo) / (hi - lo);
        const step = Math.min(RAMP.length - 1, Math.floor(t * RAMP.length));
        const sub = `${k === K ? "All skills" : meta.skills[k]}, ${meta.intervals[i]}`;
        return el("td", {
          tabindex: "0", style: `background:var(${RAMP[step]})`, "aria-label": `${sub}: ${label(v)}`,
          onpointerenter: (e) => show(e, label(v), sub), onpointerleave: hide, onfocus: (e) => show(e, label(v), sub), onblur: hide,
        });
      }),
    ]));
    $("heatmap").replaceChildren(el("thead", null, [head]), el("tbody", null, body));
    const ends = metric === "calls" ? [lo.toFixed(2), hi.toFixed(2)] : [`${(lo * 100).toFixed(0)}%`, `${(hi * 100).toFixed(0)}%`];
    $("heat-scale").replaceChildren(el("span", { text: ends[0] }), el("span", { className: "bar" }), el("span", { text: ends[1] }),
      el("span", { text: metric === "calls" ? "average calls per interval per day" : "of calls offered, all 90 days" }));
  }

  function renderSkills() {
    const pool = WFM.pooling(model);
    const tile = (label, value, delta) => el("div", { className: "tile" }, [
      el("p", { className: "label", text: label }), el("p", { className: "value", text: value }), el("p", { className: "delta", text: delta })]);
    $("pool-tiles").replaceChildren(
      tile("Five separate skill queues", pool.avgSiloed.toFixed(1), "agents per interval"),
      tile("One cross-skilled queue", pool.avgPooled.toFixed(1), "agents per interval"),
      tile("Saving from pooling", fmt.pct0(pool.saving), "fewer agent-hours"),
    );
    $("pool-note").textContent = `Erlang C on the plan for ${slaText()}, averaged over ${pool.intervals.toLocaleString("en-GB")} intervals. ` +
      "A small queue needs a spare agent to answer quickly; one shared queue shares that spare capacity, so cross-training is the biggest staffing lever here.";

    const d = state.day;
    const rows = [...[...Array(K).keys()], K].map((k) => ({ k, s: WFM.daySummary(model, d, k) }));
    $("skill-table").replaceChildren(
      el("thead", null, [el("tr", null, ["Skill", "Plan", "Actual", "Var", "SL", "Abandon", "AHT", "Peak need"]
        .map((h) => el("th", { scope: "col", text: h })))]),
      el("tbody", null, rows.map(({ k, s }) => el("tr", { className: `${k === K ? "total" : ""} ${k === state.skill ? "selected" : ""}` }, [
        el("td", { text: k === K ? "All skills (pooled)" : meta.skills[k] }), el("td", { text: fmt.one(s.planCalls) }), el("td", { text: fmt.int(s.offered) }),
        el("td", { className: beyond(s.varCallsPct) ? "off" : "", text: fmt.spct0(s.varCallsPct) }),
        el("td", { className: s.offered ? (s.sl >= settings.sl_target ? "hit" : "miss") : "", text: fmt.pct0(s.sl) }),
        el("td", { className: s.offered ? (s.abandonRate <= settings.abandon_target ? "hit" : "miss") : "", text: fmt.pct0(s.abandonRate) }),
        el("td", { text: fmt.sec(s.aht) }),
        el("td", { text: `${s.peakReqPlan == null ? "–" : s.peakReqPlan} / ${s.peakReqActual}` }),
      ]))));
    return pool;
  }

  function renderFindings(accuracy, pool) {
    let offered = 0, inSL = 0, answered = 0, activeSum = 0, fullTeamDays = 0, minSpeed = Infinity, maxSpeed = -Infinity;
    for (let d = 0; d < D; d++) {
      const s = WFM.daySummary(model, d, K);
      offered += s.offered; inSL += s.inSL; answered += s.answered;
      if (s.activeAgents === meta.agents.length) fullTeamDays += 1;
      for (let i = 0; i < I; i++) activeSum += WFM.intervalRow(model, d, i, K).activeAgents;
    }
    for (const c of data.calls) if (c[5] >= 0) { minSpeed = Math.min(minSpeed, c[5]); maxSpeed = Math.max(maxSpeed, c[5]); }
    const items = [
      `Across the quarter, ${fmt.pct1(inSL / offered)} of calls were answered within ${settings.sl_seconds} seconds against a target of ${fmt.pct0(settings.sl_target)}, and ${fmt.pct1(1 - answered / offered)} were abandoned (target ${fmt.pct0(settings.abandon_target)}).`,
      `Erlang C says one pooled team needs ${pool.avgPooled.toFixed(1)} agents per interval on the plan to answer ${slaText()}. An average interval had ${(activeSum / (D * I)).toFixed(1)} agents taking calls, and all ${meta.agents.length} agents took calls on ${fullTeamDays} of ${D} days, so headcount does not explain the miss. In a live centre the real-time analyst would chase where that capacity went: agents not in Ready state (adherence), routing, or ACD ring time. In this synthetic dataset answer times are random (${minSpeed} to ${maxSpeed} seconds, evenly spread), so no staffing level would fix the service level.`,
      `The four-week weekday-average plan misses daily volume by ${fmt.pct1(accuracy.day.wape)} (WAPE), where randomness alone would cause ${fmt.pct1(accuracy.day.pairedFloor)} because calls arrive in pairs. At interval level the miss is ${fmt.pct1(accuracy.iv.wape)} against a ${fmt.pct1(accuracy.iv.pairedFloor)} floor. The plan is close to as good as this data allows, so interval variance should be judged by its staffing impact, not by percentages.`,
      `Five separate skill queues need ${pool.avgSiloed.toFixed(1)} agents per interval; one cross-skilled queue needs ${pool.avgPooled.toFixed(1)}, ${fmt.pct0(pool.saving)} fewer agent-hours for the same service level.`,
    ];
    $("findings").replaceChildren(...items.map((t) => el("li", { text: t })));
  }

  // ------------------------------------------------------------------ main render
  function render() {
    const rows = renderGlance();
    renderIntraday(rows);
    const acc = WFM.accuracy(model);  // findings always use the pooled centre view
    const pooledAcc = {
      day: acc.find((x) => x.level === "Day" && x.skill === "All skills"),
      iv: acc.find((x) => x.level === "30-min interval" && x.skill === "All skills"),
    };
    renderPlan();
    renderHeatmap();
    const pool = renderSkills();
    renderFindings(pooledAcc, pool);
    $("status-line").textContent = `SLA ${Math.round(settings.sl_target * 100)}/${settings.sl_seconds} · ACW ${settings.acw_seconds} s · shrinkage ${fmt.pct0(settings.shrinkage)} · occupancy cap ${fmt.pct0(settings.max_occupancy)}`;
    try { history.replaceState(null, "", `#${meta.dates[state.day]}`); } catch (e) { /* file:// or sandboxed */ }
  }

  function initTheme() {
    const root = document.documentElement;
    try { const saved = localStorage.getItem("wfm-theme"); if (saved) root.dataset.theme = saved; } catch (e) { /* storage blocked */ }
    $("theme-toggle").addEventListener("click", () => {
      const dark = getComputedStyle(root).colorScheme.includes("dark");
      root.dataset.theme = dark ? "light" : "dark";
      try { localStorage.setItem("wfm-theme", root.dataset.theme); } catch (e) { /* storage blocked */ }
      render();
    });
    if (window.matchMedia) window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", render);
  }

  document.querySelectorAll(".seg button").forEach((btn) => btn.addEventListener("click", () => {
    state.heat = btn.dataset.metric;
    document.querySelectorAll(".seg button").forEach((b) => b.setAttribute("aria-pressed", String(b === btn)));
    renderHeatmap();
  }));
  const fromHash = meta.dates.indexOf(decodeURIComponent(location.hash.slice(1)));
  if (fromHash >= 0) state.day = fromHash;
  window.addEventListener("hashchange", () => {
    const d = meta.dates.indexOf(decodeURIComponent(location.hash.slice(1)));
    if (d >= 0 && d !== state.day) setDay(d);
  });
  Chart.defaults.font.family = 'system-ui, -apple-system, "Segoe UI", Roboto, sans-serif';
  initTheme();
  fillFilters();
  render();
})();
