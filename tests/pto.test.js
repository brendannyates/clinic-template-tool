// PTO impact (synthetic data only: made-up providers, LASFIR codes and MRNs 9000xx)
const test = require('node:test');
const assert = require('node:assert/strict');
const TE = require('../engine.js');
const TP = require('../pto.js');

const D = (y, m, d) => TE.serialFromYMD(y, m, d);
const MON = D(2026, 3, 2);                 // a Monday
const AS_OF = MON + 14;                    // week 3 Monday
const PATEL = 'Patel MD, Priya', OKAFOR = 'Okafor PMHNP, Jordan';
const h = (H, M = 0) => H * 60 + M;

// Mon-Fri 9:00-12:00 in 30-minute slots: Telepsych x2, Admin x2, Telepsych x2
function tpl(label){
  const day = [[h(9), 'Telepsych'], [h(9, 30), 'Telepsych'], [h(10), 'Admin'], [h(10, 30), 'Admin'], [h(11), 'Telepsych'], [h(11, 30), 'Telepsych']];
  const slots = []; for (let d = 1; d <= 5; d++) for (const [min, type] of day) slots.push({ dow: d, min, len: 30, type });
  return { sheet: 'T', label, title: label, location: 'Eastside', slots, effFrom: null, effTo: null, step: 30 };
}
const REF = [{ event: 'Med Management Telepsych', sched: 'Clinical', cls: 'Medication Management', sl: 'Medication Management', elig: 'Always' }];
const ST = [{ type: 'Telepsych', kind: 'Clinical', accepts: 'Medication Management' }, { type: 'Admin', kind: 'Blocked', accepts: '' }];
const ap = (date, H, M, prov, status, pt, mrn) => ({ date, start: h(H, M), dur: 30, prov, event: 'Med Management Telepsych', status, loc: 'Eastside', pt, mrn });

function data(){
  const rows = [];
  let n = 0;
  // past two weeks: 9:00 always kept with Patel, 11:30 never used (so it is the admin re-home candidate)
  for (let d = MON; d < AS_OF; d++){ const w = TE.dow(d); if (w === 0 || w === 6) continue; rows.push(ap(d, 9, 0, PATEL, 'Kept', `Past${n}, Pat`, '9000' + (50 + n++))); }
  // week 3: Patel's Wed and Thu 9:00 are booked; patient Aaa also sees Okafor Friday 9:00
  rows.push(ap(AS_OF + 2, 9, 0, PATEL, 'Expected', 'Aaron, Aaa', '900001'));
  rows.push(ap(AS_OF + 3, 9, 0, PATEL, 'Expected', 'Bacon, Bea', '900002'));
  rows.push(ap(AS_OF + 4, 9, 0, OKAFOR, 'Expected', 'Aaron, Aaa', '900001'));
  rows.push(ap(AS_OF + 25, 9, 0, OKAFOR, 'Expected', 'Far, Out', '900003'));   // stretches the report out four weeks
  return TE.analyze({ templates: [tpl('Patel'), tpl('Okafor')], appts: rows, ref: REF, slotTypes: ST, providers: [], opts: { asOf: AS_OF } });
}

test('whole days off: displaced visits, admin lost, a slot for each patient', () => {
  const R = data();
  const x = TP.impact(R, { prov: PATEL, from: AS_OF + 2, to: AS_OF + 3, now: AS_OF + h(8) / 1440 });
  assert.equal(x.visits.length, 2);
  assert.deepEqual(x.visits.map(v => v.code), ['AARAAA', 'BACBEA']);
  assert.equal(x.clinical.slots, 8); assert.equal(x.clinical.booked, 2);
  assert.equal(x.admin.min, 120);                                   // 2 days x 2 admin slots x 30 min
  for (const v of x.visits){
    assert.ok(v.pick && v.pick.same, 'own provider first');
    assert.ok(!(v.pick.date >= AS_OF + 2 && v.pick.date <= AS_OF + 3), 'never inside the time off');
  }
  const keys = x.visits.map(v => v.pick.date + '|' + v.pick.min); assert.equal(new Set(keys).size, 2, 'no slot suggested twice');
  // Aaa sees Okafor Friday 9:00, so Patel's Friday 9:00 is never offered to Aaa
  assert.ok(!x.visits[0].options.some(o => o.date === AS_OF + 4 && o.min === h(9)));
});

test('preserve admin: the lost admin time goes to slots that usually sit empty', () => {
  const R = data();
  const x = TP.impact(R, { prov: PATEL, from: AS_OF + 2, to: AS_OF + 3, now: AS_OF + h(8) / 1440 });
  assert.ok(x.adminPlaced >= 120);
  assert.ok(x.adminMoves.every(m => m.fill <= 0.5));
  assert.ok(!x.adminMoves.some(m => m.min === h(9)), '9:00 is always used, so it is never suggested');
  assert.ok(x.adminMoves.some(m => m.min === h(11, 30)));
  const off = TP.impact(R, { prov: PATEL, from: AS_OF + 2, to: AS_OF + 3, preserveAdmin: false });
  assert.equal(off.adminMoves.length, 0); assert.equal(off.admin.min, 120);   // still tallied
});

test('a time range only takes what it overlaps', () => {
  const R = data();
  const x = TP.impact(R, { prov: PATEL, from: AS_OF + 2, to: AS_OF + 2, start: h(9), end: h(9, 30) });
  assert.equal(x.visits.length, 1); assert.equal(x.visits[0].code, 'AARAAA');
  assert.equal(x.admin.min, 0); assert.equal(x.clinical.slots, 1);
  const pm = TP.impact(R, { prov: PATEL, from: AS_OF + 2, to: AS_OF + 3, start: h(10), end: h(11) });
  assert.equal(pm.visits.length, 0); assert.equal(pm.admin.min, 120);
});

test('cover by another provider is offered and flagged when the credential differs', () => {
  const R = data();
  const x = TP.impact(R, { prov: PATEL, from: AS_OF + 2, to: AS_OF + 3, perPatient: 200 });
  const other = x.visits[0].options.find(o => o.prov === OKAFOR);
  assert.ok(other); assert.equal(other.credDiff, true);
  const own = TP.impact(R, { prov: PATEL, from: AS_OF + 2, to: AS_OF + 3, perPatient: 200, others: false });
  assert.ok(own.visits[0].options.every(o => o.prov === PATEL));
});

test('checks and window rules', () => {
  const R = data();
  assert.ok(TP.impact(R, { from: 1, to: 2 }).error);
  assert.ok(TP.impact(R, { prov: PATEL, from: 5, to: 4 }).error);
  assert.ok(TP.impact(R, { prov: PATEL, from: 4, to: 5, start: h(15), end: h(14) }).error);
  const sat = MON + 5;
  assert.equal(TP.inWindow({ from: sat, to: sat }, sat, h(9), 30), false);
  assert.equal(TP.inWindow({ from: sat, to: sat, weekdaysOnly: false }, sat, h(9), 30), true);
  assert.equal(TP.inWindow({ from: MON, to: MON, start: h(15), end: h(17) }, MON, h(14, 30), 30), false);
  assert.equal(TP.inWindow({ from: MON, to: MON, start: h(15), end: h(17) }, MON, h(14, 45), 30), true);
  assert.equal(TP.adminTest('admin, charting')('Charting Block'), true);
});
