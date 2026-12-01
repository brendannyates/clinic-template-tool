// Access demand, TMS same-day, template builder, contract check, call-outs and waitlist (synthetic data only, MRNs 9000xx)
const test = require('node:test');
const assert = require('node:assert/strict');
const TE = require('../engine.js'), TC = require('../cadence.js'), TA = require('../access.js'), TB = require('../builder.js'), TO = require('../callouts.js'), TX = require('../exceptions.js');

const D = (y, m, d) => TE.serialFromYMD(y, m, d), h = (H, M = 0) => H * 60 + M;
const MON = D(2026, 3, 2), AS_OF = MON + 28;                 // four weeks of history
const RIV = 'Rivera MD, Alex', NGU = 'Nguyen PMHNP, Sam';
const EV = { mm: 'Med Management Telepsych', esk: 'ESK Follow Up', con: 'TMS Consult In Person', tms: 'TMS Treatment MagV', pto: 'Provider PTO' };
const REF = [
  { event: EV.mm, sched: 'Clinical', cls: 'Medication Management', sl: 'Medication Management', elig: 'Always' },
  { event: EV.esk, sched: 'Clinical', cls: 'EFU', sl: 'ESK', elig: 'Always', role: 'Treatment' },
  { event: EV.con, sched: 'Clinical', cls: 'Consult', sl: 'TMS', elig: 'Always' },
  { event: EV.tms, sched: 'Clinical', cls: 'TMS', sl: 'TMS', elig: 'Always', role: 'Treatment' },
  { event: EV.pto, sched: 'Clinical', cls: 'PTO', sl: 'N/A', elig: 'Always' }];
const ST = [{ type: 'Telepsych', kind: 'Clinical', accepts: 'Medication Management' }, { type: 'Esketamine Follow Up', kind: 'Clinical', accepts: 'EFU, ESK' },
  { type: 'Interventional Consult', kind: 'Clinical', accepts: 'Consult' }, { type: 'Admin', kind: 'Blocked', accepts: '' }];
// Mon-Fri: 9:00 and 9:30 Telepsych, 10:00 ESK, 11:00 Admin, 14:00-15:30 Telepsych (four slots)
function tpl(label){
  const day = [[h(9), 'Telepsych'], [h(9, 30), 'Telepsych'], [h(10), 'Esketamine Follow Up'], [h(11), 'Admin'], [h(14), 'Telepsych'], [h(14, 30), 'Telepsych'], [h(15), 'Telepsych'], [h(15, 30), 'Telepsych']];
  const slots = []; for (let d = 1; d <= 5; d++) for (const [min, type] of day) slots.push({ dow: d, min, len: 30, type });
  return { sheet: 'T', label, title: label, location: 'Castro', slots, effFrom: null, effTo: null, step: 30 };
}
let n = 0;
const ap = (date, H, M, prov, event, status, o = {}) => Object.assign({ date, start: h(H, M), dur: 30, prov, event, status, rawStatus: status, loc: 'Castro', pt: `Pt${o.p ?? n}, Test`, mrn: '9000' + String(o.p ?? n++).padStart(2, '0'), payer: 'Aetna', booked: null, cancelAt: null }, o);
function book(){
  const rows = []; n = 0;
  for (let d = MON; d < AS_OF + 28; d++){
    const w = TE.dow(d); if (w === 0 || w === 6) continue; const st = d < AS_OF ? 'Kept' : 'Expected';
    // med management fills 9:00 every day (5 patients, weekly), ESK 10:00 Mon/Wed; 14:00-15:30 almost never used
    rows.push(ap(d, 9, 0, RIV, EV.mm, st, { p: w }));
    if (w === 1 || w === 3) rows.push(ap(d, 10, 0, RIV, EV.esk, st, { p: 10 + w }));
  }
  // TMS: patient 30 twice on one day (chairs), patient 31 once
  rows.push(ap(AS_OF + 1, 9, 0, 'Castro MagV1', EV.tms, 'Expected', { p: 30, payer: 'Medicare' }), ap(AS_OF + 1, 10, 0, 'Castro MagV1', EV.tms, 'Expected', { p: 30, payer: 'Medicare' }));
  rows.push(ap(AS_OF + 1, 11, 0, 'Castro MagV1', EV.tms, 'Expected', { p: 31, payer: 'Aetna' }));
  return rows;
}
function world(ex = []){
  const rows = book();
  const R = TE.analyze({ templates: [tpl('Rivera'), tpl('Nguyen')], appts: rows.concat([ap(AS_OF + 2, 9, 30, NGU, EV.mm, 'Expected', { p: 50 })]), ref: REF, slotTypes: ST, providers: [], exceptions: ex, opts: { asOf: AS_OF } });
  const o = Object.assign({}, TC.DEFAULTS, { asOf: R.asOf, from: R.from, to: R.to });
  const v = TC.visits(rows, REF, o, new Set(R.people)); const cad = TC.cadence(v.list, o); const rc = TC.recall(v.list, o, cad, null);
  return { R, rows, C: { v, rc } };
}

test('access demand: template slots, booked, open, projected need and scheduled-through, week by week', () => {
  const { R, C } = world();
  const A = TA.demand(R, C, { weeks: 6, sl: 'Medication Management', prov: RIV });
  assert.equal(A.rows.length, 6);
  const w1 = A.rows[0];
  assert.equal(w1.slots, 30, '6 telepsych slots a day x 5');
  assert.equal(w1.booked, 5); assert.equal(w1.open, 25);
  assert.ok(A.rows[4].need >= 1, 'past the booked weeks, weekly patients still need visits');
  assert.ok(A.tiles.through4 != null && A.tiles.through4 >= 0.99, 'everyone is booked four weeks out');
  assert.ok(A.buckets.includes('ESK'));
});

test('a closure takes its slots out of demand and shows as closed', () => {
  const ex = TX.parse([TX.COLS, ['c', 'Clinic closed', 'Clinic closed', TE.mdy(AS_OF + 1), '', '', '', '', '', 'Approved']]);
  const { R, C } = world(ex);
  const A = TA.demand(R, C, { weeks: 2, sl: 'Medication Management', prov: RIV });
  assert.equal(A.rows[0].slots, 24); assert.equal(A.rows[0].closed, 6);
});

test('TMS same day: patients with two treatments on one day, by clinic and payer', () => {
  const { rows } = world();
  const T = TA.tmsSameDay(rows, REF, { asOf: AS_OF });
  assert.equal(T.patients, 1); assert.equal(T.allPatients, 2);
  assert.equal(T.days[0].n, 2); assert.equal(T.days[0].payer, 'Medicare'); assert.equal(T.days[0].gap, 60);
  assert.deepEqual(T.byPayer.map(g => [g.key, g.patients, g.days]), [['Medicare', 1, 1]]);
  assert.equal(T.byLoc[0].key, 'Castro');
  assert.equal(TA.tmsSameDay(rows.filter(a => a.mrn !== '900030'), REF, {}).patients, 0);
});

test('baseline: fill by slot, what fills it, and the slots that sit empty', () => {
  const { R, C } = world();
  const B = TB.baseline(R, { prov: RIV, weeks: 4, vs: C.v.list, rc: C.rc });
  const at = (dow, min) => B.cells.find(c => c.dow === dow && c.min === min);
  assert.equal(at(1, h(9)).fill, 1); assert.equal(at(1, h(9)).dominant, 'Medication Management');
  assert.equal(at(1, h(14)).fill, 0); assert.ok(at(1, h(14)).convertible);
  assert.equal(B.clinicalHrs, 17.5); assert.equal(B.adminHrs, 2.5);
  const mm = B.mix.find(m => m.bucket === 'Medication Management'); assert.ok(mm.keptShare > 0.6, 'med management is most of what is kept');
});

test('growth: converting 4 hours to ESK takes the emptiest slots and flags what follows', () => {
  const { R, C } = world();
  const B = TB.baseline(R, { prov: RIV, weeks: 4, vs: C.v.list, rc: C.rc });
  const G = TB.growth(R, B, { toType: 'Esketamine Follow Up', hours: 4, conv: 0.5, visitsPerPtWk: 2 });
  assert.equal(G.picks.length, 8); assert.ok(G.picks.every(c => c.fill === 0 && c.type === 'Telepsych'));
  assert.equal(G.slotsAdded, 8); assert.equal(G.target, 'ESK');
  const mm = G.after.find(a => a.bucket === 'Medication Management'); assert.equal(mm.slotsAfter, mm.slotsAny - 8); assert.equal(mm.short, 0);
  assert.ok(G.flags.some(f => /Pipeline/.test(f.what)));
  assert.equal(G.proposed.filter(c => c.changed).length, 8);
  const big = TB.growth(R, B, { toType: 'Esketamine Follow Up', hours: 16 });
  assert.ok(big.flags.some(f => f.bad && /Medication Management: short/.test(f.what)), 'taking the used 9:00 slots leaves med management short');
  assert.ok(TB.growth(R, B, { toType: 'Admin', hours: 2 }).error);
});

test('contract: template hours against the contract, and a week with time off owes less admin', () => {
  const ex = TX.parse([TX.COLS, ['p', RIV, 'PTO', TE.mdy(AS_OF + 7), TE.mdy(AS_OF + 8), '', '', '', '', 'Approved']]);
  const { R } = world(ex);
  const K = TB.contract(R, [{ name: RIV, clinical: 17.5, admin: 4 }, { name: NGU, clinical: null, admin: null }]);
  assert.equal(K.rows.length, 1);
  assert.ok(K.flags.some(f => /admin hours a week; contract says 4/.test(f.what)));
  const wk2 = K.rows[0].weeks[1]; assert.equal(wk2.off, 8); assert.ok(Math.abs(wk2.owedAdmin - 2.4) < 1e-9);
});

test('call-outs: displaced visits, a spotted rebook, tracker status and NextGen confirmation', () => {
  const ex = TX.parse([TX.COLS, ['co', RIV, 'Call out', TE.mdy(AS_OF + 2), '', '', '', '', '', 'Pending', '', '', '', '', '2026-03-29T09:00:00Z']]);
  const { R } = world(ex);
  let X = TO.build(R, ex, new Map(), { asOf: AS_OF });
  const it = X.items.find(i => i.start === h(9)); assert.ok(it); assert.equal(it.status, 'To reschedule'); assert.equal(X.open, 2);
  const tr = TO.readTracker(TO.trackerRows(new Map([[it.key, { key: it.key, exId: 'co', code: it.code, mrn: it.mrn, prov: RIV, date: it.date, time: it.start, event: it.event, status: 'Rescheduled', attempts: 2, newDate: AS_OF + 9, newTime: h(9) }]])));
  X = TO.build(R, ex, tr, { asOf: AS_OF });
  const it2 = X.items.find(i => i.key === it.key);
  assert.equal(it2.status, 'Rescheduled'); assert.equal(it2.attempts, 2);
  assert.equal(it2.confirmed, true, 'the patient is on the report on the new day');
  assert.ok(X.pills.size === 1);
});

test('waitlist: open slots that fit the visit, the days, the time of day, and come before the current visit', () => {
  const { R } = world();
  const W = TO.readWaitlist(TO.waitlistRows([{ id: 'w1', code: 'PTXTES', mrn: '900099', prov: RIV, visit: EV.mm, sl: 'Medication Management', current: AS_OF + 20, days: [2, 4], tod: 'PM', earliest: null, latest: null, reason: 'Sooner', status: 'Waiting' }]));
  const M = TO.matchWaitlist(R, W, { now: AS_OF });
  assert.equal(M.length, 1); assert.equal(M[0].hits.length, 5);
  assert.ok(M[0].hits.every(s => [2, 4].includes(TE.dow(s.date)) && s.min >= 720 && s.date < AS_OF + 20 && s.type === 'Telepsych' && s.same));
});

test('call-outs: a visit cancelled after the exception, with a new visit booked since, reads as rescheduled', () => {
  const ex = TX.parse([TX.COLS, ['co', RIV, 'Call out', TE.mdy(AS_OF + 2), '', '', '', '', '', 'Pending', '', '', '', '', '2026-03-29T09:00:00Z']]);
  const rows = book().map(a => a.date === AS_OF + 2 && a.start === h(9) && a.prov === RIV ? Object.assign({}, a, { status: 'Cancelled', cancelAt: AS_OF + 1.5 }) : a);
  rows.push(ap(AS_OF + 3, 14, 0, RIV, EV.mm, 'Expected', { p: 3, booked: AS_OF + 1.6 }));   // patient 3 (Wednesday's) rebooked Thursday 2 PM
  const R = TE.analyze({ templates: [tpl('Rivera')], appts: rows, ref: REF, slotTypes: ST, providers: [], exceptions: ex, opts: { asOf: AS_OF } });
  const X = TO.build(R, ex, new Map(), { asOf: AS_OF });
  const it = X.items.find(i => i.start === h(9));
  assert.equal(it.status, 'Rescheduled'); assert.equal(it.newDate, AS_OF + 3); assert.equal(it.confirmed, true);
  assert.ok(X.items.filter(i => i.ngStatus === 'Expected').every(i => !i.rebook), 'a still-booked visit has no rebook guess');
});

test('access demand: weeks past the end of the report claim no gap', () => {
  const { R, C } = world();
  const A = TA.demand(R, C, { weeks: 12, sl: 'Medication Management', prov: RIV });
  const past = A.rows.filter(r => r.week > R.maxD);
  assert.ok(past.length && past.every(r => r.beyond && r.gap === null));
});

test('TMS access: treatments, unique patients and accelerated mix, grouped and drilled', () => {
  const rows = [];
  const tx = (date, H, p, loc, payer, chair = 'Castro MagV1', status = 'Kept') => rows.push(ap(date, H, 0, chair, EV.tms, status, { p, loc, payer }));
  // Castro: patient 1 accelerated (2 a day) on two days, patient 2 once a day; Austin: patient 3 accelerated on NeuroStar, patient 4 cancelled
  tx(MON, 8, 1, 'Castro', 'Kaiser'); tx(MON, 13, 1, 'Castro', 'Kaiser'); tx(MON + 1, 8, 1, 'Castro', 'Kaiser'); tx(MON + 1, 13, 1, 'Castro', 'Kaiser');
  tx(MON, 9, 2, 'Castro', 'Aetna'); tx(MON + 1, 9, 2, 'Castro', 'Aetna');
  tx(MON + 35, 8, 3, 'Austin', 'Kaiser', 'Austin NeuroStar 1'); tx(MON + 35, 14, 3, 'Austin', 'Kaiser', 'Austin NeuroStar 1');
  tx(MON + 35, 9, 4, 'Austin', 'Aetna', 'Austin NeuroStar 1', 'Cancelled');
  const region = new Map([['Castro', 'Bay Area'], ['Austin', 'Texas']]);
  const T = TA.tmsAccess(rows, REF, { region });
  assert.equal(T.recs.length, 5, 'patient-days, the cancelled one left out');
  const all = TA.tmsPivot(T.recs, 'loc', {});
  assert.deepEqual([all.total.treatments, all.total.patients, all.total.accelPatients, all.total.accelTreatments], [8, 3, 2, 6]);
  const castro = all.rows.find(r => r.key === 'Castro');
  assert.equal(castro.patients, 2); assert.equal(castro.accelPatients, 1); assert.equal(castro.accelPtShare, 0.5); assert.equal(castro.treatments, 6); assert.equal(castro.txShare, 0.75);
  const reg = TA.tmsPivot(T.recs, 'region', {}); assert.deepEqual(reg.rows.map(r => r.key), ['Bay Area', 'Texas']);
  const austinPay = TA.tmsPivot(T.recs, 'payer', { loc: 'Austin' });
  assert.deepEqual(austinPay.rows.map(r => [r.key, r.accelPatients, r.patients]), [['Kaiser', 1, 1]]);
  assert.equal(TA.tmsPivot(T.recs, 'device', { region: 'Texas' }).rows[0].key, 'NeuroStar');
  const months = TA.tmsPivot(T.recs, 'month', {}); assert.deepEqual(months.rows.map(r => r.key), ['2026-03', '2026-04']);
  const pts = TA.tmsPatients(T.recs, { loc: 'Castro' }); assert.equal(pts[0].mrn, '900001'); assert.equal(pts[0].accelDays, 2);
  assert.equal(TA.tmsAccess(rows, REF, { status: 'upcoming', asOf: MON }).recs.length, 0);
  // the exported report runs the same function, so it can't lean on anything outside itself
  const fn = new Function('return ' + TA.tmsPivot.toString())();
  assert.deepEqual(fn(T.recs, 'loc', {}).total, all.total);
});

test('TMS pivot: Region › Clinic › Type tree, share of parent, patient type, payer mix and the MRNs behind a count', () => {
  const TV = require('../tmspivot.js');
  const rows = [];
  const tx = (date, H, p, loc, payer, chair) => rows.push(ap(date, H, 0, chair, EV.tms, 'Kept', { p, loc, payer }));
  tx(MON, 8, 1, 'Castro', 'Kaiser', 'Castro MagV1'); tx(MON, 13, 1, 'Castro', 'Kaiser', 'Castro MagV1');      // accelerated, MagV
  tx(MON, 9, 2, 'Castro', 'Aetna', 'Castro NeuroStar'); tx(MON + 1, 9, 2, 'Castro', 'Aetna', 'Castro NeuroStar');
  tx(MON, 8, 3, 'Austin', 'Kaiser', 'Austin MagV1'); tx(MON, 14, 3, 'Austin', 'Kaiser', 'Austin MagV1');       // accelerated
  for (let i = 0; i < 4; i++) tx(MON + i, 10, 4, 'Austin', 'Medicare', 'Austin MagV1');
  const recs = TA.tmsAccess(rows, REF, { region: new Map([['Castro', 'Bay Area'], ['Austin', 'Texas']]) }).recs;
  const T = TV.tree(recs, ['region', 'loc', 'device'], {});
  assert.deepEqual([T.patients, T.tx, T.accelPatients, T.accelTx], [4, 10, 2, 4]);
  assert.equal(T.accelPtPct, 0.5); assert.equal(T.volAccPct, 0.4, 'accelerated patients’ treatments: 2 + 2 of 10');
  const texas = T.children.find(n => n.key === 'Texas'); assert.equal(texas.share, 0.6);
  const castro = TV.find(T, 'region=Bay Area|loc=Castro'); assert.equal(castro.share, 1, 'Castro is all of Bay Area');
  const magv = castro.children.find(n => n.key === 'MagV'); assert.equal(magv.share, 0.5); assert.equal(magv.accelPatients, 1);
  // filters on any field, and Patient type (accelerated anywhere in the filtered data)
  const k = TV.tree(recs, ['loc'], { payer: ['Kaiser'] }); assert.deepEqual([k.patients, k.tx, k.accelPatients], [2, 4, 2]);
  const st = TV.tree(recs, ['loc'], { ptype: ['Standard'] }); assert.deepEqual([st.patients, st.tx, st.accelPatients], [2, 6, 0]);
  // the MRNs behind Austin's accelerated count
  const austin = TV.find(T, 'region=Texas|loc=Austin');
  const ps = TV.patients(austin.recs, austin.accSet); assert.deepEqual(ps.map(p => p.mrn), ['900003']); assert.equal(ps[0].payers.has('Kaiser'), true);
  // the export embeds the factory: it has to work with nothing around it
  const copy = new Function('return (' + TV.factory.toString() + ')()')();
  assert.deepEqual(copy.tree(recs, ['region'], {}).children.map(n => [n.key, n.tx]), T.children.map(n => [n.key, n.tx]));
});
