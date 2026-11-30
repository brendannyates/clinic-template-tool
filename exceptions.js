// Template exceptions: a provider's time off, call-outs, leave or moved admin time, and clinic closures (holidays), laid over
// the template grids by date and, when given, a time window. The grids themselves never change, and visit history stays as it
// is: TE.analyze takes the parsed list and closes (or converts) the slots each exception covers.
// Same model as the IVK Tracker's tblIvkExceptions (Provider "Clinic closed" = every provider; Coverage + UseTemplate), plus a
// time window, a type, and where the request stands (Pending until submitted in Rippling, then checked against NextGen).
// Pure functions (no Excel calls), so tests run it under Node.
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'));
  else root.TX = factory(root.TE);
})(typeof self !== 'undefined' ? self : this, function (TE) {
  'use strict';

  const SHEET = 'Template Exceptions';
  const COLS = ['Id', 'Provider', 'Type', 'From', 'To', 'Start', 'End', 'Coverage', 'UseTemplate', 'Status', 'Submitted', 'Source', 'Note', 'By', 'Updated'];
  const CLOSED = 'Clinic closed';
  // kind: what the exception does to the template slots it covers
  //   off   = closed (the provider is out); admin = turned into admin time; closed = the clinic is shut (every provider)
  const TYPES = [
    { type: 'PTO', kind: 'off', ng: true }, { type: 'Half day PTO', kind: 'off', ng: true }, { type: 'Leave', kind: 'off', ng: true },
    { type: 'Call out', kind: 'off', ng: false }, { type: 'Admin time', kind: 'admin', ng: false }, { type: 'Clinic closed', kind: 'closed', ng: false },
  ];
  const STATUSES = ['Pending', 'Submitted', 'Approved', 'Removed'];
  const txt = v => String(v == null ? '' : v).trim();
  const lc = v => txt(v).toLowerCase();
  const isClosedRow = v => /^clinic( closed)?$|^all providers$/i.test(txt(v));
  const typeOf = t => TYPES.find(x => lc(x.type) === lc(t)) || (/admin/i.test(t) ? TYPES[4] : /call/i.test(t) ? TYPES[3] : /leave|loa/i.test(t) ? TYPES[2] : /half|1\/2|½/i.test(t) ? TYPES[1] : /clos|holiday/i.test(t) ? TYPES[5] : TYPES[0]);
  const yes = v => /^(true|yes|y|1)$/i.test(txt(v));
  const statusOf = v => STATUSES.find(s => lc(s) === lc(v)) || (lc(v) === 'removed' ? 'Removed' : 'Pending');

  // the sheet's rows (header row first, any column order) -> exceptions; removed and incomplete rows are kept out
  function parse(values, opts = {}){
    if (!values || !values.length) return [];
    const hr = values.findIndex(r => r.some(v => lc(v) === 'provider') && r.some(v => lc(v) === 'from')); if (hr < 0) return [];
    const h = values[hr].map(lc), at = k => h.indexOf(k.toLowerCase());
    const out = [];
    for (const r of values.slice(hr + 1)){
      const g = k => { const i = at(k); return i < 0 ? '' : r[i]; };
      const from = TE.parseDate(g('From')); if (from == null) continue;
      const to0 = TE.parseDate(g('To')); const to = to0 == null ? from : Math.max(from, to0);
      const closed = isClosedRow(g('Provider')) || /clos|holiday/i.test(txt(g('Type')));
      const t = closed ? TYPES[5] : typeOf(g('Type'));
      const start = TE.parseTime(g('Start')), end = TE.parseTime(g('End'));
      const cov = closed ? '' : txt(g('Coverage'));
      const e = { id: txt(g('Id')) || `x${from}-${out.length}`, provider: closed ? CLOSED : txt(g('Provider')), closed, type: t.type, kind: t.kind, ngCheck: t.ng,
        from, to, start: start == null || (start === 0 && end == null) ? null : start, end: end == null ? null : end, cov, useTpl: !!cov && yes(g('UseTemplate')),
        status: statusOf(g('Status')), submitted: TE.parseDate(g('Submitted')), source: txt(g('Source')) || 'Manual', note: txt(g('Note')), by: txt(g('By')), updated: txt(g('Updated')) };
      if (!closed && !e.provider) continue;
      if (e.status === 'Removed' && !opts.keepRemoved) continue;
      out.push(e);
    }
    return out;
  }
  // exceptions -> the sheet's rows (dates as serials, times as text so Excel keeps them readable)
  function toRows(list){
    return [COLS].concat(list.map(e => [e.id, e.closed ? CLOSED : e.provider, e.type, e.from, e.to, e.start == null ? '' : TE.hhmm(e.start), e.end == null ? '' : TE.hhmm(e.end),
      e.cov || '', e.cov ? (e.useTpl ? 'Yes' : 'No') : '', e.status, e.submitted ?? '', e.source || 'Manual', e.note || '', e.by || '', e.updated || '']));
  }
  const newId = () => 'x' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  const windowText = e => e.start == null && e.end == null ? 'All day' : `${TE.hhmm(e.start ?? 0)}–${TE.hhmm(e.end ?? 1440)}`;
  const datesText = e => `${TE.mdy(e.from)}${e.to !== e.from ? ' – ' + TE.mdy(e.to) : ''}`;
  // minutes of the window inside [min, min+len)
  const covers = (e, min, len) => e.start == null && e.end == null ? true : (min < (e.end ?? 1440) && (e.start ?? 0) < min + len);

  // NextGen check. A PTO, half day or leave is validated when it is Submitted (or Approved) and NextGen has PTO booked on every
  // weekday of it (inside its window, when it has one). Call-outs, admin time and closures aren't booked as PTO, so they aren't checked.
  // appts: TE.parseAppts rows; ref: Ref tab rows (for which events are PTO); today: serial. daySpan(prov, d) -> template minutes that day (optional).
  function validate(list, appts, ref, o = {}){
    const R = TE.buildRef(ref || []);
    const pto = (appts || []).filter(a => a.status !== 'Cancelled' && TE.classify(R, a.event).pto);
    const byProvDay = new Map(); for (const a of pto){ const k = a.prov + '|' + a.date; if (!byProvDay.has(k)) byProvDay.set(k, []); byProvDay.get(k).push(a); }
    const used = new Set();
    const rows = list.map(e => {
      if (e.closed || !e.ngCheck) return { e, ng: 'n/a', state: e.status === 'Pending' && e.kind !== 'closed' ? 'pending' : 'ok', days: [], missing: [], differ: [] };
      const days = []; for (let d = e.from; d <= e.to; d++){ const w = TE.dow(d); if (w !== 0 && w !== 6 && (!o.daySpan || o.daySpan(e.provider, d) !== 0)) days.push(d); }
      const missing = [], differ = [];
      for (const d of days){
        const hits = (byProvDay.get(e.provider + '|' + d) || []);
        const inWin = hits.filter(a => a.start == null || covers(e, a.start, a.dur || 30));
        inWin.forEach(a => used.add(a));
        if (!inWin.length){ missing.push(d); continue; }
        // a window: NextGen PTO should sit inside it; all day: a short PTO booking (under half the template day) is a partial day
        if (e.start != null || e.end != null){ if (inWin.some(a => a.start != null && (a.start < (e.start ?? 0) || a.start + (a.dur || 30) > (e.end ?? 1440)))) differ.push(d); }
        else if (o.daySpan){ const span = o.daySpan(e.provider, d); const got = inWin.reduce((n, a) => n + (a.dur || 30), 0); if (span && got < span / 2) differ.push(d); }
      }
      const ng = !days.length ? 'n/a' : !missing.length ? 'in' : missing.length === days.length ? 'missing' : 'partial';
      const submitted = e.status === 'Submitted' || e.status === 'Approved';
      // state: what the person should do next
      const state = e.status === 'Pending' ? (ng === 'in' ? 'pending-in-ng' : 'pending')
        : ng === 'missing' || ng === 'partial' ? 'not-in-ng' : differ.length ? 'differs' : submitted ? 'validated' : 'pending';
      return { e, ng, state, days, missing, differ };
    });
    // PTO booked in NextGen with no exception entered here (from a lookback to the end of the list)
    const since = o.since != null ? o.since : (o.today != null ? o.today - 30 : -Infinity);
    const orphans = pto.filter(a => !used.has(a) && a.date >= since && !list.some(e => !e.closed && e.provider === a.prov && a.date >= e.from && a.date <= e.to && (a.start == null || covers(e, a.start, a.dur || 30))))
      .sort((a, b) => a.date - b.date || (a.start || 0) - (b.start || 0));
    // group back-to-back days of one provider into one suggested exception
    const groups = [];
    for (const a of orphans){
      const g = groups.find(x => x.prov === a.prov && (a.date === x.to || a.date === x.to + 1 || (TE.dow(x.to) === 5 && a.date === x.to + 3)));
      if (g){ g.to = Math.max(g.to, a.date); g.list.push(a); } else groups.push({ prov: a.prov, from: a.date, to: a.date, list: [a] });
    }
    for (const g of groups){ const one = g.from === g.to && g.list.length === 1 ? g.list[0] : null; g.start = one && one.dur && one.dur < 300 ? one.start : null; g.end = g.start != null ? one.start + one.dur : null; }
    const STATE = { validated: 0, 'n/a': 0, ok: 0 };
    return { rows, orphans: groups, pending: rows.filter(r => !(r.state in STATE)).length };
  }
  // what each state means, as a pill: [class, label, what to do]
  const STATE_PILL = {
    validated: ['ok', 'Validated', 'Submitted and matches NextGen'],
    ok: ['mute', 'Entered', ''],
    pending: ['warn', 'Pending', 'Not submitted yet'],
    'pending-in-ng': ['warn', 'In NextGen, still pending', 'Mark it submitted once Rippling has it'],
    'not-in-ng': ['bad', 'Not in NextGen', 'Submitted, but NextGen has no PTO booked on some days'],
    differs: ['bad', 'NextGen differs', 'NextGen’s PTO times don’t match this window'],
  };

  return { SHEET, COLS, CLOSED, TYPES, STATUSES, parse, toRows, newId, validate, windowText, datesText, covers, typeOf, STATE_PILL };
});
