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

  // ---------- TMS access ----------
  // The device a treatment ran on, from the chair (resource) name or the event: MagV(enture), NeuroStar, BrainsWay, ...
  const DEVICES = [[/mag\s*v|magventure/i, 'MagV'], [/neuro\s*star/i, 'NeuroStar'], [/brains\s*way|deep\s*tms|\bh7\b/i, 'BrainsWay'], [/apollo/i, 'Apollo'], [/cloud\s*tms/i, 'CloudTMS'], [/nexstim/i, 'Nexstim']];
  const deviceOf = (...t) => { for (const s of t){ for (const [re, n] of DEVICES) if (re.test(String(s || ''))) return n; } return 'Other'; };
  // rows: TE.parseAppts rows; ref: Ref tab rows. o: { from, to, status: 'booked' (not cancelled) | 'kept' | 'upcoming', asOf, region: Map location -> region }
  // One record per patient per day: n treatments that day; accelerated = 2 or more on the day.
  function tmsAccess(rows, ref, o = {}){
    const R = TE.buildRef(ref || []); const memo = new Map(); const st = o.status || 'booked';
    const isTx = a => { let c = memo.get(a.event); if (!c){ c = TE.classify(R, a.event); memo.set(a.event, c); } return c.kind === 'pt' && /\btms\b/i.test(c.sl) && c.role === 'treatment'; };
    const ok = a => st === 'kept' ? a.status === 'Kept' : st === 'upcoming' ? a.status === 'Expected' && (o.asOf == null || a.date >= o.asOf) : a.status !== 'Cancelled';
    const by = new Map();
    for (const a of rows || []){
      if (!ok(a) || !isTx(a)) continue;
      if (o.from != null && a.date < o.from) continue; if (o.to != null && a.date > o.to) continue;
      const k = a.mrn ? 'm:' + lc(a.mrn) : a.pt ? 'n:' + lc(a.pt) : ''; if (!k) continue;
      const kk = k + '|' + a.date; if (!by.has(kk)) by.set(kk, []); by.get(kk).push(a);
    }
    const recs = [];
    for (const [kk, list] of by){
      const a = list[0], k = kk.split('|')[0], loc = a.loc || '(blank)';
      const day = TE.iso(a.date);
      const devs = list.map(x => deviceOf(x.prov, x.event)); const device = devs.sort((x, y) => devs.filter(d => d === y).length - devs.filter(d => d === x).length)[0];
      recs.push({ k, code: TE.lasfir(a.pt), mrn: String(a.mrn || ''), date: day, month: day.slice(0, 7), week: TE.iso(TE.weekStart(a.date)),
        loc, region: (o.region && o.region.get(loc)) || 'Unassigned', payer: (list.find(x => x.payer) || {}).payer || '(blank)', device, n: list.length, accel: list.length >= 2 ? 1 : 0 });
    }
    recs.sort((x, y) => x.date < y.date ? -1 : x.date > y.date ? 1 : x.code.localeCompare(y.code));
    return { recs, locs: [...new Set(recs.map(r => r.loc))].sort() };
  }
  // Group records by one field, within filters { field: value }. Standalone (no TE): the exported HTML report runs this same code.
  // Per group: unique patients, accelerated patients (2+ treatments on any day in the group), treatments, treatments on accelerated days,
  // patient-days; shares of the filtered total. A patient can sit in more than one group (two months, two payers), so patient shares can add past 100%.
  function tmsPivot(recs, by, filt){
    const f = filt || {}, fk = Object.keys(f);
    const keep = recs.filter(r => fk.every(k => String(r[k]) === String(f[k])));
    const blank = key => ({ key, pts: new Set(), acc: new Set(), tx: 0, atx: 0, days: 0, adays: 0 });
    const tot = blank('Total'), g = new Map();
    for (const r of keep){
      const key = String(r[by] == null || r[by] === '' ? '(blank)' : r[by]);
      let x = g.get(key); if (!x){ x = blank(key); g.set(key, x); }
      for (const t of [x, tot]){ t.pts.add(r.k); t.tx += r.n; t.days++; if (r.accel){ t.acc.add(r.k); t.atx += r.n; t.adays++; } }
    }
    const fin = x => ({ key: x.key, patients: x.pts.size, accelPatients: x.acc.size, treatments: x.tx, accelTreatments: x.atx, days: x.days, accelDays: x.adays,
      accelPtShare: x.pts.size ? x.acc.size / x.pts.size : null, accelTxShare: x.tx ? x.atx / x.tx : null });
    const total = fin(tot);
    const rows = [...g.values()].map(fin).map(r => Object.assign(r, { ptShare: total.patients ? r.patients / total.patients : null, txShare: total.treatments ? r.treatments / total.treatments : null }));
    if (by === 'month' || by === 'week' || by === 'date') rows.sort((a, b) => a.key < b.key ? -1 : a.key > b.key ? 1 : 0);
    else rows.sort((a, b) => b.treatments - a.treatments || (a.key < b.key ? -1 : 1));
    return { rows, total, n: keep.length };
  }
  // the patients inside filters, one row each
  function tmsPatients(recs, filt){
    const f = filt || {}, fk = Object.keys(f); const m = new Map();
    for (const r of recs){ if (!fk.every(k => String(r[k]) === String(f[k]))) continue;
      let p = m.get(r.k); if (!p){ p = { k: r.k, code: r.code, mrn: r.mrn, payers: new Set(), locs: new Set(), devices: new Set(), treatments: 0, days: 0, accelDays: 0, first: r.date, last: r.date }; m.set(r.k, p); }
      p.payers.add(r.payer); p.locs.add(r.loc); p.devices.add(r.device); p.treatments += r.n; p.days++; p.accelDays += r.accel; if (r.date < p.first) p.first = r.date; if (r.date > p.last) p.last = r.date; }
    return [...m.values()].map(p => Object.assign(p, { payers: [...p.payers].join(', '), locs: [...p.locs].join(', '), devices: [...p.devices].join(', ') })).sort((a, b) => b.accelDays - a.accelDays || b.treatments - a.treatments || a.code.localeCompare(b.code));
  }
  const TMS_DIMS = [['region', 'Region'], ['loc', 'Clinic'], ['payer', 'Payer'], ['device', 'Device'], ['month', 'Month'], ['week', 'Week']];

  return { demand, tmsSameDay, tmsAccess, tmsPivot, tmsPatients, deviceOf, TMS_DIMS, LIVE };
});
