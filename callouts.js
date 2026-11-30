// Call-outs and the waitlist. Every visit a provider's time off or call-out (or a clinic closure) displaces gets a row on the
// Call-out Tracker tab: To reschedule, Rescheduled, Cancelled (call-out), Unsuccessful (with attempts) or Waitlisted. A new visit the
// patient booked after the exception is spotted from the NextGen report, and a reschedule shows as confirmed once the report has it.
// The Waitlist tab holds patients who want a sooner or preferred day or time; open template slots are matched to them.
// Patients are LASFIR (+ MRN) only. Pure functions over TE.analyze() output, so tests run them under Node.
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'));
  else root.TO = factory(root.TE);
})(typeof self !== 'undefined' ? self : this, function (TE) {
  'use strict';
  const txt = v => String(v == null ? '' : v).trim();
  const lc = v => txt(v).toLowerCase();
  const bucketOf = sl => String(sl || '').split(',')[0].trim() || 'Unassigned';

  const CO_COLS = ['Key', 'Exception Id', 'LASFIR', 'MRN', 'Provider', 'Visit Date', 'Visit Time', 'Event', 'Status', 'Attempts', 'Last Attempt', 'New Date', 'New Time', 'New Provider', 'Note', 'By', 'When'];
  const CO_STATUS = ['To reschedule', 'Rescheduled', 'Cancelled (call-out)', 'Unsuccessful', 'Waitlisted'];
  const WL_COLS = ['Id', 'LASFIR', 'MRN', 'Provider', 'Visit', 'Service Line', 'Current Appt', 'Days', 'Time of Day', 'Earliest', 'Latest', 'Reason', 'Status', 'Added', 'By', 'Note'];
  const WL_STATUS = ['Waiting', 'Offered', 'Booked', 'Removed'];
  const DAY3 = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

  // a header row, then rows -> objects keyed by lower-case header
  function table(values){
    if (!values || !values.length) return [];
    const hr = values.findIndex(r => r.some(v => txt(v))); if (hr < 0) return [];
    const h = values[hr].map(lc);
    return values.slice(hr + 1).filter(r => r.some(v => txt(v))).map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
  }
  const ptKey = a => (txt(a.mrn) ? 'm:' + lc(a.mrn) : '') || (txt(a.pt) ? 'n:' + lc(a.pt) : '');
  const visitKey = a => `${ptKey(a) || TE.lasfir(a.pt)}|${a.prov}|${a.date}|${a.start ?? ''}`;
  const isoSerial = s => { const t = Date.parse(txt(s)); if (isNaN(t)) return null; const d = new Date(t); return TE.serialFromYMD(d.getFullYear(), d.getMonth() + 1, d.getDate()) + (d.getHours() * 60 + d.getMinutes()) / 1440; };

  // Tracker rows (the Call-out Tracker tab) -> Map key -> row
  function readTracker(values){
    const m = new Map();
    for (const r of table(values)){ const k = txt(r.key); if (!k) continue;
      m.set(k, { key: k, exId: txt(r['exception id']), code: txt(r.lasfir), mrn: txt(r.mrn), prov: txt(r.provider), date: TE.parseDate(r['visit date']), time: TE.parseTime(r['visit time']), event: txt(r.event),
        status: CO_STATUS.find(s => lc(s) === lc(r.status)) || 'To reschedule', attempts: +r.attempts || 0, last: TE.parseDateTime(r['last attempt']), newDate: TE.parseDate(r['new date']), newTime: TE.parseTime(r['new time']),
        newProv: txt(r['new provider']), note: txt(r.note), by: txt(r.by), when: txt(r.when) }); }
    return m;
  }
  function trackerRows(map){
    return [CO_COLS].concat([...map.values()].sort((a, b) => (a.date || 0) - (b.date || 0) || (a.time || 0) - (b.time || 0)).map(t => [t.key, t.exId, t.code, t.mrn, t.prov, t.date ?? '', t.time == null ? '' : TE.hhmm(t.time), t.event,
      t.status, t.attempts || 0, t.last == null ? '' : `${TE.mdy(t.last)} ${TE.hhmm(Math.round((t.last % 1) * 1440))}`, t.newDate ?? '', t.newTime == null ? '' : TE.hhmm(t.newTime), t.newProv || '', t.note || '', t.by || '', t.when || '']));
  }

  // R = TE.analyze() (no provider filter); ex = active exceptions; tracker = readTracker(). o: { asOf, back (30 days) }
  function build(R, ex, tracker, o = {}){
    const asOf = o.asOf != null ? o.asOf : R.asOf, back = o.back == null ? 30 : o.back;
    const patientVisits = new Map(); for (const a of R.appts){ if (a.kind !== 'pt') continue; const k = ptKey(a); if (!k) continue; if (!patientVisits.has(k)) patientVisits.set(k, []); patientVisits.get(k).push(a); }
    const items = [], seen = new Set();
    for (const e of ex || []){
      if (e.kind === 'admin' || e.to < asOf - back) continue;
      const entered = isoSerial(e.updated) ?? (e.submitted != null ? e.submitted : e.from - 14);
      const hit = R.appts.filter(a => a.kind === 'pt' && a.date >= e.from && a.date <= e.to && (e.closed || a.prov === e.provider)
        && (a.start == null || e.start == null && e.end == null || (a.start < (e.end ?? 1440) && (e.start ?? 0) < a.start + (a.dur || 30))));
      for (const a of hit){
        const key = visitKey(a); if (seen.has(key)) continue;
        const t = tracker && tracker.get(key);
        // a cancelled visit belongs here when it's tracked, or was cancelled after the exception was entered
        if (a.status === 'Cancelled' && !t && !(a.cancelAt != null && a.cancelAt >= entered)) continue;
        if (a.status === 'Kept' || a.status === 'No Show'){ if (!t) continue; }
        seen.add(key);
        // a visit the patient booked after the exception, outside it: the likely reschedule
        const mine = patientVisits.get(ptKey(a)) || [];
        // only once the original is cancelled (rescheduling in NextGen cancels it): a patient's regular next visit isn't a rebook
        const rebook = a.status !== 'Cancelled' ? null : mine.filter(b => b !== a && (b.status === 'Expected' || b.status === 'Kept') && b.date >= Math.min(asOf, a.date - 30) && !(b.date >= e.from && b.date <= e.to && (e.closed || b.prov === e.provider))
          && bucketOf(b.sl) === bucketOf(a.sl) && (b.booked == null || b.booked >= entered - 1)).sort((x, y) => Math.abs(x.date - a.date) - Math.abs(y.date - a.date))[0] || null;
        const status = t ? t.status : a.status === 'Cancelled' ? (rebook ? 'Rescheduled' : 'To reschedule') : 'To reschedule';
        const newDate = t && t.newDate != null ? t.newDate : (status === 'Rescheduled' && rebook ? rebook.date : null);
        const confirmed = newDate != null ? mine.some(b => b !== a && (b.status === 'Expected' || b.status === 'Kept') && b.date === newDate && (t && t.newTime != null ? b.start === t.newTime : true)) : false;
        items.push({ key, e, a, code: TE.lasfir(a.pt), mrn: a.mrn, prov: a.prov, date: a.date, start: a.start, event: a.event, sl: bucketOf(a.sl), ngStatus: a.status,
          status, tracked: !!t, attempts: t ? t.attempts : 0, last: t ? t.last : null, note: t ? t.note : '', newDate, newTime: t ? t.newTime : (rebook && status === 'Rescheduled' ? rebook.start : null),
          newProv: t && t.newProv ? t.newProv : (rebook && status === 'Rescheduled' ? rebook.prov : ''), rebook, confirmed, past: a.date < asOf });
      }
    }
    items.sort((x, y) => x.date - y.date || (x.start || 0) - (y.start || 0));
    const count = s => items.filter(i => i.status === s).length;
    return { items, open: count('To reschedule') + count('Unsuccessful'), failed: count('Unsuccessful'), rescheduled: count('Rescheduled'), cancelled: count('Cancelled (call-out)'), waitlisted: count('Waitlisted'),
      confirmed: items.filter(i => i.status === 'Rescheduled' && i.confirmed).length, unconfirmed: items.filter(i => i.status === 'Rescheduled' && !i.confirmed).length,
      // the new visits that came from a call-out (for the pill on other pages): patient key|date
      pills: new Set(items.filter(i => i.status === 'Rescheduled' && i.newDate != null).map(i => (ptKey(i.a) || i.code) + '|' + i.newDate)) };
  }

  // ---------- waitlist ----------
  function readWaitlist(values, opts = {}){
    return table(values).map(r => ({ id: txt(r.id), code: txt(r.lasfir).toUpperCase(), mrn: txt(r.mrn), prov: txt(r.provider), visit: txt(r.visit), sl: txt(r['service line']), current: TE.parseDate(r['current appt']),
      days: txt(r.days).split(/[,\s/]+/).map(d => DAY3.findIndex(x => lc(x) === lc(d).slice(0, 3))).filter(i => i >= 0), tod: /^am/i.test(txt(r['time of day'])) ? 'AM' : /^pm/i.test(txt(r['time of day'])) ? 'PM' : 'Any',
      earliest: TE.parseDate(r.earliest), latest: TE.parseDate(r.latest), reason: txt(r.reason) || 'Sooner', status: WL_STATUS.find(s => lc(s) === lc(r.status)) || 'Waiting', added: TE.parseDate(r.added), by: txt(r.by), note: txt(r.note) }))
      .filter(w => w.id && (opts.keepRemoved || w.status !== 'Removed'));
  }
  function waitlistRows(list){
    return [WL_COLS].concat(list.map(w => [w.id, w.code, w.mrn, w.prov, w.visit, w.sl, w.current ?? '', w.days.map(d => DAY3[d]).join(', '), w.tod, w.earliest ?? '', w.latest ?? '', w.reason, w.status, w.added ?? '', w.by || '', w.note || '']));
  }
  // open template slots for each waiting patient: the visit's slot types, their days and time of day, between earliest and latest,
  // and before their current appointment (they want sooner). Their provider first. o: { now (serial), perPatient (5), refMap }
  function matchWaitlist(R, list, o = {}){
    const now = o.now != null ? o.now : R.asOf, per = o.perPatient || 5, ref = o.refMap || R.ref;
    const open = R.slots.filter(s => s.out === 'avail' && s.date + s.min / 1440 > now).sort((a, b) => a.date - b.date || a.min - b.min);
    return list.filter(w => w.status === 'Waiting' || w.status === 'Offered').map(w => {
      const c = w.visit ? TE.classify(ref, w.visit) : null;
      const visit = { cls: c ? c.cls : w.sl, event: w.visit || w.sl, sl: (c && c.sl !== 'Unassigned' ? c.sl : '') || w.sl };
      const hits = open.filter(s => TE.accepts(s.st, visit) && (!w.days.length || w.days.includes(TE.dow(s.date))) && (w.tod === 'Any' || (w.tod === 'AM' ? s.min < 720 : s.min >= 720))
        && (w.earliest == null || s.date >= w.earliest) && (w.latest == null || s.date <= w.latest) && (w.current == null || s.date < w.current))
        .sort((a, b) => ((b.prov === w.prov) - (a.prov === w.prov)) || a.date - b.date || a.min - b.min).slice(0, per)
        .map(s => ({ prov: s.prov, date: s.date, min: s.min, type: s.type, same: !w.prov || s.prov === w.prov }));
      return { w, hits };
    });
  }

  return { CO_COLS, CO_STATUS, WL_COLS, WL_STATUS, DAY3, readTracker, trackerRows, build, visitKey, ptKey, readWaitlist, waitlistRows, matchWaitlist };
});
