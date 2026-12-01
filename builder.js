// Template builder: a baseline template from how each slot was actually used (fill, and the mix of visits that filled it by
// service line and visit role), growth / conversion planning ("add 6 hours a week of interventional access: which slots convert,
// and what does that do to everything else"), and the contract check (template and planned weeks against contracted clinical and
// admin hours). Pure functions over TE.analyze() and TC (cadence) output, so tests run them under Node.
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'));
  else root.TB = factory(root.TE);
})(typeof self !== 'undefined' ? self : this, function (TE) {
  'use strict';
  const lc = s => String(s == null ? '' : s).trim().toLowerCase();
  const bucketOf = sl => String(sl || '').split(',')[0].trim() || 'Unassigned';
  const USED = /^kept|^ns$/;
  const ADMIN = /admin/i;
  const INTERVENTIONAL = /\b(tms|esk|esketamine|ivk|ketamine|spravato)\b/i;

  // the template version in force on a day (latest Effective From on or before it)
  function versionOn(R, prov, d){ const list = R.tByProv.get(prov) || []; let pick = null; for (const t of list) if ((t.effFrom == null || t.effFrom <= d) && (t.effTo == null || t.effTo >= d)) pick = t; return pick; }
  // a visit that stands for each service line (its most common kept visit), to ask slot types whether they take it
  function samples(vs){
    const m = new Map();
    for (const v of vs || []){ if (v.status !== 'Kept') continue; const b = m.get(v.bucket) || new Map(); const k = v.cls + '|' + v.event + '|' + v.role; b.set(k, (b.get(k) || 0) + 1); m.set(v.bucket, b); }
    const out = new Map(); for (const [b, c] of m){ const [k] = [...c.entries()].sort((x, y) => y[1] - x[1])[0]; const [cls, event, role] = k.split('|'); out.set(b, { cls, event, sl: b, role }); }
    return out;
  }

  // Baseline for one provider. o: { prov, weeks (12 lookback), lowUse (0.35), vs: TC.visits().list, rc: TC.recall() }
  function baseline(R, o){
    const prov = o.prov, weeks = o.weeks || 12, low = o.lowUse == null ? 0.35 : o.lowUse;
    const tpl = versionOn(R, prov, R.asOf) || (R.tByProv.get(prov) || []).slice(-1)[0];
    if (!tpl) return { error: `${prov} has no template in this workbook.` };
    const from = R.asOf - weeks * 7;
    const past = R.slots.filter(s => s.prov === prov && s.date > from && s.date <= R.asOf && s.out !== 'pto' && s.out !== 'unresolved');
    const S = samples(o.vs); const buckets = [...S.keys()];
    const typeBuckets = type => { const st = TE.slotTypeOf(R.stMap, type); return st.kind !== 'clinical' ? [] : buckets.filter(b => TE.accepts(st, S.get(b))); };
    const cells = tpl.slots.map(c => {
      const st = TE.slotTypeOf(R.stMap, c.type);
      const hist = past.filter(s => TE.dow(s.date) === c.dow && s.min === c.min);
      const n = hist.filter(s => s.st.kind === 'clinical').length, used = hist.filter(s => USED.test(s.out || '')).length;
      const mix = {}, roles = {};
      for (const s of hist) for (const a of s.occ || []) if (a.status === 'Kept'){ const b = bucketOf(a.sl); mix[b] = (mix[b] || 0) + 1; roles[a.role] = (roles[a.role] || 0) + 1; }
      const dom = Object.entries(mix).sort((x, y) => y[1] - x[1])[0];
      // the slot type that best fits what actually fills this slot: keep the current one when it takes the main visit, else the most
      // specific type (not Open Schedule) that does
      let rec = c.type;
      if (st.kind === 'clinical' && dom && n >= 3 && S.get(dom[0]) && !TE.accepts(st, S.get(dom[0]))){
        const fit = [...R.stMap.values()].filter(t => t.kind === 'clinical' && !t.any && TE.accepts(t, S.get(dom[0]))).sort((x, y) => x.terms.length - y.terms.length)[0];
        if (fit) rec = fit.type;
      }
      return { dow: c.dow, min: c.min, len: c.len, type: c.type, kind: st.kind, admin: st.kind !== 'clinical' && ADMIN.test(c.type), n, used, fill: n ? used / n : null, mix, roles,
        dominant: dom ? dom[0] : '', recType: rec, convertible: st.kind === 'clinical' && n >= 3 && used / n <= low, takes: typeBuckets(c.type), addr: c.addr };
    });
    // the mix: what the template offers each service line, what was kept, and what the patients in care need a week
    const kept = (o.vs || []).filter(v => v.prov === prov && v.status === 'Kept' && v.date > from && v.date <= R.asOf);
    const keptBy = {}; kept.forEach(v => { keptBy[v.bucket] = (keptBy[v.bucket] || 0) + 1; });
    const needBy = {}; (o.rc || []).filter(r => r.prov === prov && r.exp && /active|current|overdue|maintenance/.test(r.state)).forEach(r => { needBy[r.bucket] = (needBy[r.bucket] || 0) + 7 / r.exp; });
    const all = new Set([...buckets, ...Object.keys(keptBy)]);
    const clinicalCells = cells.filter(c => c.kind === 'clinical');
    const mix = [...all].map(b => {
      const any = clinicalCells.filter(c => c.takes.includes(b));
      const dedicated = any.filter(c => c.takes.length === 1);
      return { bucket: b, slotsAny: any.length, slotsOnly: dedicated.length, hoursAny: any.reduce((n, c) => n + c.len, 0) / 60, keptWk: (keptBy[b] || 0) / weeks, keptShare: kept.length ? (keptBy[b] || 0) / kept.length : 0, needWk: needBy[b] || 0, interventional: INTERVENTIONAL.test(b) };
    }).filter(m => m.slotsAny || m.keptWk || m.needWk).sort((x, y) => y.keptWk - x.keptWk);
    const mins = f => cells.filter(f).reduce((n, c) => n + c.len, 0);
    return { prov, tpl, weeks, cells, mix, samples: S, clinicalHrs: mins(c => c.kind === 'clinical') / 60, adminHrs: mins(c => c.admin) / 60,
      convertibleHrs: mins(c => c.convertible) / 60, keptTotal: kept.length };
  }

  // Growth / conversion. B = baseline(); o: { toType (slot type to create), hours (a week), mode ('convert' | 'add'), from (bucket to take
  //   from, '' = lowest use first), conv (consult -> start rate, 0..1), visitsPerPtWk (target service line), chairs (concurrent cap, optional),
  //   others: other providers' cells of toType by dow|min (for the chair check), contract: { clinical } }
  function growth(R, B, o){
    const st = TE.slotTypeOf(R.stMap, o.toType);
    if (!o.toType || st.kind !== 'clinical') return { error: 'Pick the slot type to add (a clinical one).' };
    const target = [...B.samples.entries()].filter(([, s]) => TE.accepts(st, s)).map(([b]) => b);
    const tb = target.find(b => INTERVENTIONAL.test(b)) || target[0] || o.toType;
    const want = Math.round((+o.hours || 0) * 60); if (want <= 0) return { error: 'Enter the hours a week to add.' };
    const picks = []; let got = 0;
    if (o.mode !== 'add'){
      // donors: clinical slots not already this type, emptiest first; a chosen service line's slots first when one is named
      const pool = B.cells.filter(c => c.kind === 'clinical' && lc(c.type) !== lc(o.toType) && c.n >= 1 && (!o.from || c.takes.includes(o.from) || c.dominant === o.from))
        .sort((x, y) => (y.convertible - x.convertible) || (x.fill ?? 1) - (y.fill ?? 1) || x.min - y.min || x.dow - y.dow);   // ties: the same time across days, not one day filled up
      for (const c of pool){ if (got >= want) break; picks.push(c); got += c.len; }
    }
    const added = o.mode === 'add' ? want : got;
    // what the converted slots carried a week, by service line (the visits that now need a home somewhere else)
    const displaced = {}; for (const c of picks) for (const [b, k] of Object.entries(c.mix)) displaced[b] = (displaced[b] || 0) + k / B.weeks;
    // capacity a week per service line, before and after (flex slots count toward every line they take)
    const after = B.mix.map(m => {
      const lost = picks.filter(c => c.takes.includes(m.bucket)).length;
      const gain = target.includes(m.bucket) ? Math.round(added / (picks[0] ? picks[0].len : 30)) : 0;
      const slotsAfter = m.slotsAny - lost + gain;
      return Object.assign({}, m, { lost, gain, slotsAfter, utilBefore: m.slotsAny ? m.keptWk / m.slotsAny : null, utilAfter: slotsAfter > 0 ? m.keptWk / slotsAfter : null,
        short: Math.max(0, Math.max(m.needWk, m.keptWk) - slotsAfter) });
    });
    const slotsAdded = Math.round(added / (picks[0] ? picks[0].len : 30));
    const vpw = +o.visitsPerPtWk || 1;
    const patients = slotsAdded / vpw;
    const flags = [];
    for (const a of after) if (a.short > 0.5 && a.lost) flags.push({ bad: true, what: `${a.bucket}: short about ${a.short.toFixed(1)} visits a week after the change`, why: `Need ${Math.max(a.needWk, a.keptWk).toFixed(1)} a week, ${a.slotsAfter} slots left. Third next available grows for ${a.bucket} unless the visits move to another provider or day.` });
    for (const a of after) if (!a.short && a.lost && a.utilAfter != null && a.utilAfter > 0.85) flags.push({ what: `${a.bucket}: ${Math.round(a.utilAfter * 100)}% full after the change`, why: 'Little room for new patients or reschedules; watch 3NA.' });
    if (INTERVENTIONAL.test(tb)){
      const conv = o.conv || null;
      const startsWk = patients / (o.courseWeeks || 6);
      if (conv) flags.push({ what: `Pipeline: about ${patients.toFixed(1)} more ${tb} patients in care`, why: `At ${vpw} visits a patient a week. That is roughly ${startsWk.toFixed(1)} new starts a week to fill it over a ${o.courseWeeks || 6}-week course, which needs about ${(startsWk / conv).toFixed(1)} consults a week at the ${Math.round(conv * 100)}% consult-to-start rate.` });
      else flags.push({ what: `Pipeline: about ${patients.toFixed(1)} more ${tb} patients in care`, why: 'No consult-to-start rate yet (Funnel needs Pat Name and kept consults); size consults from the Funnel once it has one.' });
    }
    if (o.chairs && o.others){
      const peak = new Map(); for (const c of picks){ const k = c.dow + '|' + c.min; peak.set(k, (peak.has(k) ? peak.get(k) : (o.others.get(k) || 0)) + 1); }
      const over = [...peak.entries()].filter(([, n]) => n > o.chairs);
      if (over.length) flags.push({ bad: true, what: `Chairs: ${over.length} time${over.length === 1 ? '' : 's'} would need more than ${o.chairs} chairs`, why: over.slice(0, 4).map(([k, n]) => { const [d, m] = k.split('|'); return `${TE.DAYS[+d].slice(0, 3)} ${TE.hhmm(+m)} (${n})`; }).join(', ') });
    }
    if (o.mode === 'add' && o.contract && o.contract.clinical != null){
      const hrs = B.clinicalHrs + added / 60;
      if (hrs > o.contract.clinical + 0.25) flags.push({ bad: true, what: `Contract: ${hrs.toFixed(1)} clinical hours a week, over the ${o.contract.clinical} contracted`, why: 'Adding hours instead of converting needs a contract change.' });
    }
    if (o.mode !== 'add' && got < want) flags.push({ bad: true, what: `Only ${(got / 60).toFixed(1)} of ${(want / 60).toFixed(1)} hours could be found to convert`, why: o.from ? `Not enough ${o.from} slots; pick another service line or none.` : 'Every other clinical slot is already this type.' });
    const proposed = B.cells.map(c => picks.includes(c) ? Object.assign({}, c, { type: o.toType, was: c.type, changed: true }) : c);
    return { toType: o.toType, target: tb, mode: o.mode || 'convert', picks, hours: added / 60, slotsAdded, displaced, after, flags, proposed, patients };
  }

  // Contract check. provs: [{ name, clinical, admin }] (Providers tab hours a week). o: { weeks (6), adminRe }
  // For each provider with contract hours: the template's hours a week, and each coming week with time off and exceptions applied.
  function contract(R, provs, o = {}){
    const weeks = o.weeks || 6, w0 = TE.weekStart(R.asOf);
    const out = [];
    for (const p of provs || []){
      if (p.clinical == null && p.admin == null) continue;
      const tpl = versionOn(R, p.name, R.asOf);
      const tplMins = f => tpl ? tpl.slots.filter(f).reduce((n, c) => n + c.len, 0) / 60 : null;
      const tClin = tplMins(c => TE.slotTypeOf(R.stMap, c.type).kind === 'clinical'), tAdmin = tplMins(c => TE.slotTypeOf(R.stMap, c.type).kind !== 'clinical' && ADMIN.test(c.type));
      const days = tpl ? new Set(tpl.slots.map(c => c.dow)).size : 0;
      const wk = [];
      for (let i = 0; i < weeks; i++){
        const ws = w0 + i * 7, we = ws + 6;
        const sl = R.slots.filter(s => s.prov === p.name && s.date >= ws && s.date <= we);
        const h = f => sl.filter(f).reduce((n, s) => n + s.len, 0) / 60;
        const off = h(s => s.pto), clin = h(s => s.st.kind === 'clinical' && !s.pto), admin = h(s => s.st.kind !== 'clinical' && !s.pto && (ADMIN.test(s.type) || ADMIN.test(s.st.type)));
        const daysOff = new Set(sl.filter(s => s.pto).map(s => s.date)).size;
        // a week with time off owes proportionally less admin; admin moved into the week (Admin time exceptions) counts
        const owed = p.admin != null && days ? p.admin * Math.max(0, days - daysOff) / days : null;
        wk.push({ week: ws, clinical: clin, admin, off, owedAdmin: owed, adminShort: owed != null && admin + 0.25 < owed, clinicalOver: p.clinical != null && clin > p.clinical + 0.25 });
      }
      const flags = [];
      if (!tpl) flags.push({ bad: true, what: 'No template', why: 'Contract hours are set, but no template grid links to this provider.' });
      else {
        if (p.clinical != null && Math.abs(tClin - p.clinical) > 0.25) flags.push({ bad: tClin > p.clinical, what: `Template has ${tClin.toFixed(1)} clinical hours a week; contract says ${p.clinical}`, why: tClin > p.clinical ? 'More clinical time than contracted.' : 'Less clinical time than contracted: room to add access.' });
        if (p.admin != null && Math.abs(tAdmin - p.admin) > 0.25) flags.push({ bad: tAdmin < p.admin, what: `Template has ${tAdmin.toFixed(1)} admin hours a week; contract says ${p.admin}`, why: tAdmin < p.admin ? 'Less protected admin time than contracted.' : 'More admin time than contracted.' });
      }
      for (const w of wk){
        if (w.adminShort) flags.push({ bad: true, week: w.week, what: `Week of ${TE.mdy(w.week)}: ${w.admin.toFixed(1)} admin hours, ${w.owedAdmin.toFixed(1)} owed`, why: w.off ? `Time off took ${w.off.toFixed(1)} hours; move the admin it took (PTO impact › Preserve admin).` : 'Admin is booked over or converted.' });
        if (w.clinicalOver) flags.push({ bad: true, week: w.week, what: `Week of ${TE.mdy(w.week)}: ${w.clinical.toFixed(1)} clinical hours, over the ${p.clinical} contracted`, why: 'Coverage or added clinical time pushes past the contract.' });
      }
      out.push({ prov: p.name, contractClinical: p.clinical, contractAdmin: p.admin, tplClinical: tClin, tplAdmin: tAdmin, weeks: wk, flags });
    }
    return { rows: out, flags: out.flatMap(r => r.flags.map(f => Object.assign({ prov: r.prov }, f))) };
  }

  return { baseline, growth, contract, versionOn, samples, INTERVENTIONAL };
});
