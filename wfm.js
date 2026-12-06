/*
 * wfm.js: the dashboard's calculation engine.
 *
 * A JavaScript port of the Python pipeline (wfm/*.py): interval KPIs per skill,
 * Erlang C staffing on the plan and on actuals, deviations from plan, forecast
 * accuracy and the pooling check. It works from the raw calls and the published
 * plan in data.js, so readers can change the SLA, ACW or shrinkage and see every
 * number update. tests/js/check_dashboard.js checks it against the Python outputs.
 *
 * Index convention: skill k = 0..K-1 are the topics (A-Z); k = K is all skills pooled.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.WFM = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // ---------------------------------------------------------------- Erlang C
  function erlangC(agents, traffic) {
    if (traffic <= 0) return 0;
    if (agents <= traffic) return 1;
    let b = 1;
    for (let k = 1; k <= agents; k++) b = (traffic * b) / (k + traffic * b);
    return (agents * b) / (agents - traffic * (1 - b));
  }

  function serviceLevel(agents, traffic, aht, target) {
    if (traffic <= 0) return 1;
    if (agents <= traffic) return 0;
    return 1 - erlangC(agents, traffic) * Math.exp((-(agents - traffic) * target) / aht);
  }

  function agentsRequired(calls, aht, s) {
    if (!(calls > 0) || !(aht > 0)) return 0;
    const traffic = (calls * aht) / s.interval_seconds;
    let n = Math.floor(traffic) + 1;
    while (serviceLevel(n, traffic, aht, s.sl_seconds) < s.sl_target || traffic / n > s.max_occupancy) {
      n += 1;
      if (n > 100000) throw new Error("Erlang C did not converge");
    }
    return n;
  }

  function scheduledAgents(required, shrinkage) {
    if (required <= 0) return 0;
    const heads = required / (1 - shrinkage);
    const whole = Math.floor(heads);
    return heads - whole > 1e-9 ? whole + 1 : whole;
  }

  function poissonMad(lam) {
    if (lam <= 0) return 0;
    const upper = Math.floor(lam + 12 * Math.sqrt(lam) + 30);
    let pmf = Math.exp(-lam), total = 0;
    for (let k = 0; k <= upper; k++) {
      if (k > 0) pmf *= lam / k;
      total += Math.abs(k - lam) * pmf;
    }
    return total;
  }

  const popcount = (x) => { let c = 0; while (x) { x &= x - 1; c++; } return c; };
  const ratio = (num, den) => (den > 0 ? num / den : null);

  // ---------------------------------------------------------------- model
  function buildModel(data, overrides) {
    const meta = data.meta;
    const s = Object.assign({}, meta.settings, overrides || {});
    const D = meta.dates.length, I = meta.intervals.length, K = meta.skills.length, KK = K + 1;
    const N = D * I * KK;
    const at = (d, i, k) => (d * I + i) * KK + k;
    if (meta.agents.length > 31) throw new Error("agent bitmasks support up to 31 agents");

    const offered = new Float64Array(N), answered = new Float64Array(N), inSL = new Float64Array(N);
    const speedSum = new Float64Array(N), talkSum = new Float64Array(N);
    const agentMask = new Uint32Array(N), dayAgentMask = new Uint32Array(D * KK);
    for (const [d, i, k, a, ans, speed, talk] of data.calls) {
      for (const kk of [k, K]) {
        const j = at(d, i, kk);
        offered[j] += 1;
        if (ans) {
          answered[j] += 1;
          if (speed >= 0) {
            speedSum[j] += speed;
            if (speed <= s.sl_seconds) inSL[j] += 1;
          }
          if (talk >= 0) talkSum[j] += talk;
        }
        agentMask[j] |= 1 << a;
        dayAgentMask[d * KK + kk] |= 1 << a;
      }
    }

    const planDay = new Int32Array(D).fill(-1);
    const hasPlan = new Uint8Array(N), planCalls = new Float64Array(N), planTalk = new Float64Array(N);
    data.plan.days.forEach((d, p) => {
      planDay[d] = p;
      const grid = data.plan.calls[p], aht = data.plan.aht[p];
      for (let i = 0; i < I; i++) {
        let calls = 0, work = 0, ahtSum = 0;
        for (let k = 0; k < K; k++) {
          const c = grid[i * K + k], j = at(d, i, k);
          hasPlan[j] = 1;
          planCalls[j] = c;
          planTalk[j] = aht[k];
          calls += c;
          work += c * aht[k];
          ahtSum += aht[k];
        }
        const j = at(d, i, K);
        hasPlan[j] = 1;
        planCalls[j] = calls;
        planTalk[j] = calls > 0 ? work / calls : ahtSum / K;
      }
    });

    // Day-level talk time per skill, for the AHT fallback when an interval had no answered calls
    const dayTalk = new Float64Array(D * KK), dayAns = new Float64Array(D * KK);
    for (let d = 0; d < D; d++)
      for (let i = 0; i < I; i++)
        for (let k = 0; k < KK; k++) {
          dayTalk[d * KK + k] += talkSum[at(d, i, k)];
          dayAns[d * KK + k] += answered[at(d, i, k)];
        }

    const reqPlan = new Int32Array(N).fill(-1), reqActual = new Int32Array(N);
    for (let d = 0; d < D; d++)
      for (let i = 0; i < I; i++)
        for (let k = 0; k < KK; k++) {
          const j = at(d, i, k);
          if (hasPlan[j]) reqPlan[j] = agentsRequired(planCalls[j], planTalk[j] + s.acw_seconds, s);
          let talk = null;
          if (answered[j] > 0) talk = talkSum[j] / answered[j];
          else if (dayAns[d * KK + k] > 0) talk = dayTalk[d * KK + k] / dayAns[d * KK + k];
          else if (dayAns[d * KK + K] > 0) talk = dayTalk[d * KK + K] / dayAns[d * KK + K];
          reqActual[j] = talk === null ? 0 : agentsRequired(offered[j], talk + s.acw_seconds, s);
        }

    return { meta, s, D, I, K, KK, at, offered, answered, inSL, speedSum, talkSum, agentMask, dayAgentMask,
             planDay, hasPlan, planCalls, planTalk, reqPlan, reqActual };
  }

  // One interval row (k = K for pooled), the same fields as interval_staffing_vs_plan.csv
  function intervalRow(m, d, i, k) {
    const j = m.at(d, i, k), s = m.s, has = !!m.hasPlan[j];
    const offered = m.offered[j], answered = m.answered[j];
    const aht = answered > 0 ? m.talkSum[j] / answered + s.acw_seconds : null;
    const planCalls = has ? m.planCalls[j] : null;
    const planAht = has ? m.planTalk[j] + s.acw_seconds : null;
    const reqPlan = has ? m.reqPlan[j] : null;
    const impact = has ? m.reqActual[j] - m.reqPlan[j] : null;
    return {
      interval: m.meta.intervals[i], hasPlan: has, planCalls, offered,
      varCalls: has ? offered - planCalls : null,
      varCallsPct: has ? ratio(offered - planCalls, planCalls) : null,
      planAht, aht,
      varAhtPct: has && aht !== null ? ratio(aht - planAht, planAht) : null,
      answered, abandoned: offered - answered,
      sl: ratio(m.inSL[j], offered), abandonRate: ratio(offered - answered, offered),
      asa: ratio(m.speedSum[j], answered),
      reqPlan, reqActual: m.reqActual[j], impact,
      schedPlan: has ? scheduledAgents(reqPlan, s.shrinkage) : null,
      activeAgents: popcount(m.agentMask[j]),
      flag: !has ? "NO PLAN" : impact > 0 ? `UNDER by ${impact}` : impact < 0 ? `OVER by ${-impact}` : "ON PLAN",
    };
  }

  // Day roll-up for one skill (k = K for pooled), the same fields as daily_vs_plan.csv
  function daySummary(m, d, k) {
    const s = m.s, ivh = s.interval_seconds / 3600;
    let offered = 0, answered = 0, inSL = 0, speed = 0, talk = 0;
    let planCalls = 0, planWork = 0, planned = 0, reqPlan = 0, reqActual = 0, peakPlan = 0, peakActual = 0;
    for (let i = 0; i < m.I; i++) {
      const j = m.at(d, i, k);
      offered += m.offered[j]; answered += m.answered[j]; inSL += m.inSL[j];
      speed += m.speedSum[j]; talk += m.talkSum[j];
      if (m.hasPlan[j]) {
        planned += 1;
        planCalls += m.planCalls[j];
        planWork += m.planCalls[j] * m.planTalk[j];
        reqPlan += m.reqPlan[j];
        peakPlan = Math.max(peakPlan, m.reqPlan[j]);
      }
      reqActual += m.reqActual[j];
      peakActual = Math.max(peakActual, m.reqActual[j]);
    }
    const has = planned > 0;
    const aht = answered > 0 ? talk / answered + s.acw_seconds : null;
    const planAht = has && planCalls > 0 ? planWork / planCalls + s.acw_seconds : null;
    return {
      date: m.meta.dates[d], hasPlan: has, fullPlan: planned === m.I,
      planCalls: has ? planCalls : null, offered,
      varCalls: has ? offered - planCalls : null,
      varCallsPct: has ? ratio(offered - planCalls, planCalls) : null,
      planAht, aht, varAhtPct: planAht !== null && aht !== null ? ratio(aht - planAht, planAht) : null,
      answered, abandoned: offered - answered,
      sl: ratio(inSL, offered), abandonRate: ratio(offered - answered, offered), asa: ratio(speed, answered),
      agentHoursPlan: has ? reqPlan * ivh : null, agentHoursActual: reqActual * ivh,
      peakReqPlan: has ? peakPlan : null, peakReqActual: peakActual,
      peakSchedPlan: has ? scheduledAgents(peakPlan, s.shrinkage) : null,
      peakSchedActual: scheduledAgents(peakActual, s.shrinkage),
      activeAgents: popcount(m.dayAgentMask[d * m.KK + k]),
      inSL, speedSum: speed, talkSum: talk, planWork,
    };
  }

  // Forecast accuracy, as in forecast_accuracy.csv (paired-arrival floor uses batches of 2)
  function accuracy(m) {
    const out = [];
    const batched = (lam, b) => b * poissonMad(lam / b);
    for (const level of ["30-min interval", "Day"]) {
      for (let k = m.K; k >= 0; k--) {
        let absErr = 0, act = 0, plan = 0, floor1 = 0, floor2 = 0, n = 0, within = 0;
        const add = (a, f) => {
          absErr += Math.abs(a - f); act += a; plan += f; n += 1;
          floor1 += poissonMad(f); floor2 += batched(f, 2);
          if (f > 0 && Math.abs(a - f) / f <= m.s.variance_tolerance) within += 1;
        };
        for (let d = 0; d < m.D; d++) {
          if (m.planDay[d] < 0) continue;
          if (level === "Day") {
            const r = daySummary(m, d, k);
            if (r.fullPlan) add(r.offered, r.planCalls);
          } else {
            for (let i = 0; i < m.I; i++) {
              const j = m.at(d, i, k);
              if (m.hasPlan[j]) add(m.offered[j], m.planCalls[j]);
            }
          }
        }
        out.push({
          level, skill: k === m.K ? "All skills" : m.meta.skills[k], periods: n,
          wape: absErr / act, bias: (act - plan) / plan,
          withinTolerance: n ? within / n : null,
          poissonFloor: floor1 / plan, pairedFloor: floor2 / plan,
        });
      }
    }
    return out;
  }

  // Siloed (one queue per skill) vs pooled (one cross-skilled queue), Erlang C on the plan
  function pooling(m) {
    let n = 0, siloed = 0, pooled = 0;
    for (let d = 0; d < m.D; d++) {
      if (m.planDay[d] < 0) continue;
      for (let i = 0; i < m.I; i++) {
        let sil = 0;
        for (let k = 0; k < m.K; k++) sil += m.reqPlan[m.at(d, i, k)];
        siloed += sil;
        pooled += m.reqPlan[m.at(d, i, m.K)];
        n += 1;
      }
    }
    const ivh = m.s.interval_seconds / 3600;
    return { intervals: n, avgSiloed: siloed / n, avgPooled: pooled / n,
             hoursSiloed: siloed * ivh, hoursPooled: pooled * ivh, saving: 1 - pooled / siloed };
  }

  return { erlangC, serviceLevel, agentsRequired, scheduledAgents, poissonMad,
           buildModel, intervalRow, daySummary, accuracy, pooling, ratio };
});
