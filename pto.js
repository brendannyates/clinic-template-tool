// PTO impact: what a provider's time off takes out of the schedule, and where it could go.
// Pure functions over TE.analyze() output (no Excel calls), so tests run it under Node.
// Dates are Excel serial days; times are minutes after midnight (the engine's units).
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'));
  else root.TP = factory(root.TE);
})(typeof self !== 'undefined' ? self : this, function (TE) {
  'use strict';

  const DEFAULTS = { others: true, preserveAdmin: true, weekdaysOnly: true, perPatient: 3, searchDays: 45, adminTypes: 'admin', maxFill: 0.5, minSample: 4 };
  const lc = s => String(s == null ? '' : s).trim().toLowerCase();
  const overlaps = (a0, a1, b0, b1) => a0 < b1 && b0 < a1;

  // q: { prov, from, to, start, end } (start/end = minutes, both blank = whole days). Weekends are skipped unless weekdaysOnly is false.
  function inWindow(q, date, min, len){
    if (date < q.from || date > q.to) return false;
    if (q.weekdaysOnly !== false){ const w = TE.dow(date); if (w === 0 || w === 6) return false; }
    if (q.start == null && q.end == null) return true;
    if (min == null) return true;                                   // no time on the visit: it might be in the window, so it counts
    const s = q.start == null ? 0 : q.start, e = q.end == null ? 1440 : q.end;
    return overlaps(min, min + (len || 30), s, e);
  }
  // "Admin" slot types to keep: a comma list of words matched against the template's slot type (default: admin)
  function adminTest(spec){
    const words = String(spec || DEFAULTS.adminTypes).split(',').map(lc).filter(Boolean);
    return type => { const t = lc(type); return words.some(w => t.includes(w)); };
  }
  const ptKey = a => (a.mrn ? 'm:' + lc(a.mrn) : '') || (a.pt ? 'n:' + lc(a.pt) : '');

  // R = TE.analyze() with no provider or service-line filter (cover can come from anyone).
  // q = { prov, from, to, start, end, others, preserveAdmin, weekdaysOnly, perPatient, searchDays, adminTypes, maxFill, now, cred }
  //   now  = serial with a fraction: open slots must start after it (default: the start of R.asOf)
  //   cred = name -> 'MD' | 'NP' | ... (the pane's credOf), to flag cover by a different credential
  function impact(R, q0){
    const q = Object.assign({}, DEFAULTS, q0 || {});
    if (!q.prov) return { error: 'Pick a provider.' };
    if (q.from == null || q.to == null) return { error: 'Pick the first and last day off.' };
    if (q.to < q.from) return { error: 'The last day is before the first day.' };
    if (q.start != null && q.end != null && q.end <= q.start) return { error: 'The time range ends before it starts.' };
    const now = q.now != null ? q.now : R.asOf;
    const today = Math.floor(now);
    const credOf = q.cred || (n => TE.credentialOf(n));
    const isAdmin = adminTest(q.adminTypes);
    const ACTIVE = new Set(['Expected']);

    // ---- 1. patient visits the time off displaces (booked, not yet happened) ----
    const visits = R.appts.filter(a => a.prov === q.prov && a.kind === 'pt' && ACTIVE.has(a.status) && a.date >= today
      && inWindow(q, a.date, a.start, a.dur)).sort((a, b) => a.date - b.date || (a.start || 0) - (b.start || 0));

    // ---- 2. the provider's template time inside the window ----
    const mine = R.slots.filter(s => s.prov === q.prov && s.date >= today && inWindow(q, s.date, s.min, s.len));
    const clinical = mine.filter(s => s.st.kind === 'clinical');
    const adminSlots = mine.filter(s => (s.st.kind !== 'clinical' && isAdmin(s.type)) || (s.st.kind === 'clinical' && s.out === 'admin'));
    const otherBlocked = mine.filter(s => s.st.kind !== 'clinical' && !isAdmin(s.type));
    const byType = new Map(); for (const s of adminSlots){ const k = s.out === 'admin' ? `${s.type} (admin booked)` : s.type; const x = byType.get(k) || { type: k, slots: 0, min: 0 }; x.slots++; x.min += s.len; byType.set(k, x); }
    const adminMin = adminSlots.reduce((n, s) => n + s.len, 0);

    // ---- 3. where each patient could go ----
    // open = a future template slot with nothing booked (engine outcome 'avail'), not inside this time off
    const horizon = Math.min(R.maxD, today + q.searchDays);
    const open = R.slots.filter(s => s.out === 'avail' && s.date <= horizon && (s.date + s.min / 1440) > now
      && (q.others || s.prov === q.prov) && !(s.prov === q.prov && inWindow(q, s.date, s.min, s.len)));
    const byDay = new Map(); for (const s of open){ const k = s.prov + '|' + s.date; if (!byDay.has(k)) byDay.set(k, []); byDay.get(k).push(s); }
    for (const l of byDay.values()) l.sort((a, b) => a.min - b.min);
    // the patient's other active visits, so an option never double-books them
    const busy = new Map();
    for (const a of R.appts){ if (a.kind !== 'pt' || a.status !== 'Expected' || a.date < today) continue; const k = ptKey(a); if (!k) continue; if (!busy.has(k)) busy.set(k, []); busy.get(k).push(a); }
    const claimed = new Set();
    const myCred = credOf(q.prov);
    const out = visits.map(a => {
      const len = a.dur || (a.slots && a.slots[0] ? a.slots[0].len : 30);
      const k = ptKey(a), theirs = (busy.get(k) || []).filter(b => b !== a && !visits.includes(b));
      const opts = [];
      for (const [, list] of byDay){
        for (let i = 0; i < list.length; i++){
          const s = list[i]; if (!TE.accepts(s.st, a)) continue;
          // the run of back-to-back open slots from s must cover the visit's length, and take this visit
          let end = s.min + s.len, j = i, run = [s];
          while (end < s.min + len && j + 1 < list.length && list[j + 1].min === end && TE.accepts(list[j + 1].st, a)){ j++; run.push(list[j]); end = list[j].min + list[j].len; }
          if (end < s.min + len) continue;
          if (theirs.some(b => b.date === s.date && b.start != null && overlaps(b.start, b.start + (b.dur || 30), s.min, s.min + len))) continue;
          const same = s.prov === q.prov, cred = credOf(s.prov);
          opts.push({ prov: s.prov, date: s.date, min: s.min, len, type: s.type, loc: (s.tpl && s.tpl.location) || '', same, cred,
            credDiff: !same && !!cred && !!myCred && cred !== myCred, dist: Math.abs(s.date - a.date), run: run.map(r => r.prov + '|' + r.date + '|' + r.min) });
        }
      }
      // their own provider first, then the closest day to the original visit, then the closest time of day
      opts.sort((x, y) => (y.same - x.same) || x.dist - y.dist || (x.date - y.date) || Math.abs(x.min - (a.start || 0)) - Math.abs(y.min - (a.start || 0)));
      // one suggested slot per patient, never the same slot twice: earlier visits pick first
      const pick = opts.find(o => !o.run.some(r => claimed.has(r))) || null;
      if (pick) pick.run.forEach(r => claimed.add(r));
      const shown = []; if (pick) shown.push(pick);
      for (const o of opts){ if (shown.length >= q.perPatient) break; if (o !== pick) shown.push(o); }
      return { code: TE.lasfir(a.pt), mrn: a.mrn, date: a.date, start: a.start, len, event: a.event, sl: a.sl, loc: a.loc, payer: a.payer,
        noTime: a.start == null, pick, options: shown, found: opts.length };
    });

    // ---- 4. where the admin time could go: the provider's own open slots that historically sit empty ----
    let adminMoves = [], adminPlaced = 0;
    if (q.preserveAdmin && adminMin){
      const hist = new Map();   // prov|dow|hour -> { sup, used } over past template slots
      for (const s of R.slots){
        if (s.prov !== q.prov || s.date > R.asOf || s.st.kind !== 'clinical' || s.out === 'pto' || s.out === 'unresolved') continue;
        const k = TE.dow(s.date) + '|' + Math.floor(s.min / 60); const h = hist.get(k) || { sup: 0, used: 0 };
        h.sup++; if (/^kept|^ns$/.test(s.out)) h.used++; hist.set(k, h);
      }
      const cand = open.filter(s => s.prov === q.prov).map(s => { const h = hist.get(TE.dow(s.date) + '|' + Math.floor(s.min / 60)); return { s, n: h ? h.sup : 0, fill: h && h.sup ? h.used / h.sup : null }; })
        .filter(x => x.n >= q.minSample && x.fill != null && x.fill <= q.maxFill)
        .sort((x, y) => x.fill - y.fill || x.s.date - y.s.date || x.s.min - y.s.min);
      for (const x of cand){
        if (adminPlaced >= adminMin) break;
        if (claimed.has(x.s.prov + '|' + x.s.date + '|' + x.s.min)) continue;   // not a slot just suggested for a displaced patient
        adminMoves.push({ date: x.s.date, min: x.s.min, len: x.s.len, type: x.s.type, fill: x.fill, n: x.n }); adminPlaced += x.s.len;
      }
      adminMoves.sort((a, b) => a.date - b.date || a.min - b.min);
    }
    // back-to-back admin suggestions read better as blocks
    const blocks = [];
    for (const m of adminMoves){ const b = blocks[blocks.length - 1]; if (b && b.date === m.date && b.end === m.min){ b.end = m.min + m.len; b.slots.push(m); } else blocks.push({ date: m.date, start: m.min, end: m.min + m.len, slots: [m] }); }
    blocks.forEach(b => { b.fill = b.slots.reduce((n, m) => n + m.fill, 0) / b.slots.length; b.types = [...new Set(b.slots.map(m => m.type))]; });

    return {
      q, now, horizon, maxD: R.maxD, hasTemplate: R.tByProv.has(q.prov),
      visits: out, placed: out.filter(v => v.pick).length, unplaced: out.filter(v => !v.pick).length,
      clinical: { slots: clinical.length, min: clinical.reduce((n, s) => n + s.len, 0), booked: clinical.filter(s => s.out === 'booked').length, open: clinical.filter(s => s.out === 'avail').length },
      admin: { slots: adminSlots.length, min: adminMin, byType: [...byType.values()] },
      otherBlocked: { slots: otherBlocked.length, min: otherBlocked.reduce((n, s) => n + s.len, 0), types: [...new Set(otherBlocked.map(s => s.type))] },
      adminMoves, adminBlocks: blocks, adminPlaced,
    };
  }

  return { DEFAULTS, impact, inWindow, adminTest };
});
