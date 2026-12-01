// Access: week-by-week demand against the template (the IVK Tracker's Access › Demand, for every service line), and TMS patients
// booked for more than one treatment on a day. Pure functions over TE.analyze() and TC (cadence) output, so tests run them under Node.
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'));
  else root.TA = factory(root.TE);
})(typeof self !== 'undefined' ? self : this, function (TE) {
  'use strict';
  const lc = s => String(s == null ? '' : s).trim().toLowerCase();
  const bucketOf = sl => String(sl || '').split(',')[0].trim() || 'Unassigned';
  const LIVE = new Set(['active', 'current', 'overdue', 'maintenance']);   // patients still in care (recall states)

  // R = TE.analyze(); C = { v: TC.visits(), rc: TC.recall() }. o: { weeks (8), sl ('' = every service line), prov ('' = everyone) }
  // Each week (Sunday to Saturday) from the as-of week:
  //   slots       template slots that take this service line (exceptions and PTO already closed)
  //   booked      visits booked (Expected) in it; open = slots still open
  //   need        visits projected but not booked yet: each patient in care keeps their service line's usual return interval
  //               from their last booked visit (or last kept, when nothing is booked)
  //   through     share of patients in care booked that week or later (the IVK "Scheduled Through")
  //   consults, starts  booked that week
  function demand(R, C, o = {}){
    const weeks = o.weeks || 8, w0 = TE.weekStart(R.asOf), sl = o.sl || '', prov = o.prov || '';
    const vs = (C && C.v && C.v.list) || [], rc = (C && C.rc) || [];
    // a visit that stands for the service line, to ask each slot type whether it takes it
    const sampleOf = new Map();
    for (const v of vs){ if (v.status !== 'Kept' || v.role === 'consult') continue; const m = sampleOf.get(v.bucket) || new Map(); const k = v.cls + '|' + v.event; m.set(k, (m.get(k) || 0) + 1); sampleOf.set(v.bucket, m); }
    const sample = b => { const m = sampleOf.get(b); if (!m) return { cls: b, event: b, sl: b }; const [k] = [...m.entries()].sort((x, y) => y[1] - x[1])[0]; const [cls, event] = k.split('|'); return { cls, event, sl: b }; };
    const takes = sl ? (() => { const s = sample(sl); return st => TE.accepts(st, s); })() : st => st.kind === 'clinical';
    const inScope = p => !prov || p === prov;
    // the last booked visit per patient and service line
    const lastBooked = new Map(); for (const v of vs){ if (v.status !== 'Expected' || v.date < R.asOf) continue; const k = v.key + '|' + v.bucket; lastBooked.set(k, Math.max(lastBooked.get(k) || 0, v.date)); }
    const live = rc.filter(r => LIVE.has(r.state) && r.exp && (!sl || r.bucket === sl) && inScope(r.prov));
    const end = w0 + weeks * 7;
    const needBy = new Map();
    for (const r of live){
      const lb = lastBooked.get(r.key + '|' + r.bucket); let due = (lb || r.last) + r.exp;
      if (!lb && due < R.asOf) due = R.asOf;                      // overdue with nothing booked: due now
      for (let g = 0; due < end && g < 60; g++, due += r.exp){ const wk = TE.weekStart(due); needBy.set(wk, (needBy.get(wk) || 0) + 1); }
    }
    const rows = [];
    for (let i = 0; i < weeks; i++){
      const ws = w0 + i * 7, we = ws + 6;
      const sl_ = R.slots.filter(s => s.date >= ws && s.date <= we && s.date >= R.asOf && s.st.kind === 'clinical' && !s.pto && inScope(s.prov) && takes(s.st));
      const ap = R.appts.filter(a => a.kind === 'pt' && a.status === 'Expected' && a.date >= ws && a.date <= we && a.date >= R.asOf && inScope(a.prov) && (!sl || bucketOf(a.sl) === sl));
      const booked = ap.length, open = sl_.filter(s => s.out === 'avail' || (s.out === 'open' && s.date === R.asOf)).length;   // the as-of day counts as still to come
      const through = live.length ? live.filter(r => (lastBooked.get(r.key + '|' + r.bucket) || 0) >= ws).length / live.length : null;
      const closed = R.slots.filter(s => s.date >= ws && s.date <= we && s.date >= R.asOf && s.st.kind === 'clinical' && s.pto && inScope(s.prov) && takes(s.st)).length;
      const beyond = ws > R.maxD;   // past the end of the NextGen report: no slots are laid there, so no gap is claimed
      rows.push({ week: ws, beyond, slots: sl_.length, booked, open, closed, need: needBy.get(ws) || 0, gap: beyond ? null : open - (needBy.get(ws) || 0), through,
        consults: ap.filter(a => a.role === 'consult').length, starts: ap.filter(a => a.role === 'start').length });
    }
    const first4 = rows.slice(0, 4).filter(r => !r.beyond);
    const sum = k => first4.reduce((n, r) => n + r[k], 0);
    const thru4 = live.length ? live.filter(r => (lastBooked.get(r.key + '|' + r.bucket) || 0) >= w0 + 21).length / live.length : null;
    return { rows, live: live.length, tiles: { through4: thru4, open4: sum('open'), need4: sum('need'), booked4: sum('booked'), consults4: sum('consults'), starts4: sum('starts'), closed4: sum('closed') },
      buckets: [...new Set(rc.map(r => r.bucket))].filter(Boolean).sort() };
  }

  // TMS treatments on the same day for one patient (chairs included: TMS treatments are booked on the device, not the provider).
  // rows: TE.parseAppts rows; ref: Ref tab rows. o: { from, to, locs:Set|null, asOf }. Cancelled visits don't count.
  function tmsSameDay(rows, ref, o = {}){
    const R = TE.buildRef(ref || []); const memo = new Map();
    const isTx = a => { let c = memo.get(a.event); if (!c){ c = TE.classify(R, a.event); memo.set(a.event, c); }
      return c.kind === 'pt' && /\btms\b/i.test(c.sl) && c.role === 'treatment'; };
    const by = new Map();
    for (const a of rows || []){
      if (a.status === 'Cancelled' || !isTx(a)) continue;
      if (o.from != null && a.date < o.from) continue; if (o.to != null && a.date > o.to) continue;
      if (o.locs && !o.locs.has(a.loc)) continue;
      const key = a.mrn ? 'm:' + lc(a.mrn) : a.pt ? 'n:' + lc(a.pt) : ''; if (!key) continue;
      const k = key + '|' + a.date; if (!by.has(k)) by.set(k, []); by.get(k).push(a);
    }
    const days = [];
    for (const [k, list] of by){
      if (list.length < 2) continue;
      list.sort((x, y) => (x.start || 0) - (y.start || 0));
      const a = list[0];
      days.push({ key: k.split('|')[0], code: TE.lasfir(a.pt), mrn: a.mrn, date: a.date, n: list.length, times: list.map(x => x.start), resources: [...new Set(list.map(x => x.prov))],
        payer: (list.find(x => x.payer) || {}).payer || '', loc: a.loc || '', statuses: list.map(x => x.status), past: o.asOf != null ? a.date < o.asOf : false,
        gap: list.length > 1 && list[1].start != null && a.start != null ? list[1].start - a.start : null });
    }
    days.sort((x, y) => x.date - y.date || x.code.localeCompare(y.code));
    const group = f => { const m = new Map(); for (const d of days){ const k = f(d) || '(blank)'; const g = m.get(k) || { key: k, patients: new Set(), days: 0, treatments: 0, upcoming: 0 }; g.patients.add(d.key); g.days++; g.treatments += d.n; if (!d.past) g.upcoming++; m.set(k, g); }
      return [...m.values()].map(g => Object.assign(g, { patients: g.patients.size })).sort((x, y) => y.days - x.days || String(x.key).localeCompare(String(y.key))); };
    // every TMS patient treated in the range, for a share
    const allPts = new Set(); for (const k of by.keys()) allPts.add(k.split('|')[0]);
    return { days, patients: new Set(days.map(d => d.key)).size, allPatients: allPts.size, byLoc: group(d => d.loc), byPayer: group(d => d.payer),
      byLocPayer: group(d => `${d.loc || '(blank)'} · ${d.payer || '(blank)'}`), byWeek: group(d => TE.weekStart(d.date)).sort((x, y) => +x.key - +y.key) };
  }

  return { demand, tmsSameDay, LIVE };
});
