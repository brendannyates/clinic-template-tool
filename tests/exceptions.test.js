// Template exceptions (synthetic data only: made-up providers, MRNs 9000xx)
const test = require('node:test');
const assert = require('node:assert/strict');
const TE = require('../engine.js');
const TX = require('../exceptions.js');

const D = (y, m, d) => TE.serialFromYMD(y, m, d);
const MON = D(2026, 3, 2), AS_OF = MON;
const PATEL = 'Patel MD, Priya', OKAFOR = 'Okafor PMHNP, Jordan';
const h = (H, M = 0) => H * 60 + M;
function tpl(label){
  const day = [[h(9), 'Telepsych'], [h(9, 30), 'Telepsych'], [h(10), 'Admin'], [h(15), 'Telepsych'], [h(15, 30), 'Telepsych'], [h(16, 30), 'Telepsych']];
  const slots = []; for (let d = 1; d <= 5; d++) for (const [min, type] of day) slots.push({ dow: d, min, len: 30, type });
  return { sheet: 'T', label, title: label, location: 'Eastside', slots, effFrom: null, effTo: null, step: 30 };
}
const REF = [{ event: 'Med Management Telepsych', sched: 'Clinical', cls: 'Medication Management', sl: 'Medication Management', elig: 'Always' },
  { event: 'Provider PTO', sched: 'Clinical', cls: 'PTO', sl: 'N/A', elig: 'Always' }];
const ST = [{ type: 'Telepsych', kind: 'Clinical', accepts: 'Medication Management' }, { type: 'Admin', kind: 'Blocked', accepts: '' }];
const ap = (date, H, M, prov, event, status, dur = 30) => ({ date, start: h(H, M), dur, prov, event, status, loc: 'Eastside', pt: '', mrn: '' });
const rows = [ap(MON + 13, 9, 0, OKAFOR, 'Med Management Telepsych', 'Expected'), ap(MON + 13, 9, 0, PATEL, 'Med Management Telepsych', 'Expected')];   // templates link to providers on the report
const sheet = list => [TX.COLS].concat(list);
const run = values => TE.analyze({ templates: [tpl('Patel'), tpl('Okafor')], appts: rows, ref: REF, slotTypes: ST, providers: [], exceptions: TX.parse(sheet(values)), opts: { asOf: AS_OF } });
const on = (R, prov, d) => R.slots.filter(s => s.prov === prov && s.date === d);

test('the sheet reads in any column order, keeps removed rows out, and writes back', () => {
  const list = TX.parse([['Note', 'From', 'Provider', 'Type', 'Status', 'Start', 'End'], ['dentist', '3/4/2026', PATEL, 'Half day PTO', 'submitted', '3:00 PM', '5:00 PM'], ['', '3/5/2026', PATEL, 'PTO', 'Removed', '', '']]);
  assert.equal(list.length, 1);
  assert.equal(list[0].start, h(15)); assert.equal(list[0].end, h(17)); assert.equal(list[0].status, 'Submitted'); assert.equal(list[0].to, MON + 2);
  const back = TX.parse(TX.toRows(list)); assert.equal(back[0].start, h(15)); assert.equal(back[0].type, 'Half day PTO');
  assert.equal(TX.windowText(list[0]), '3:00 PM–5:00 PM');
});

test('a clinic closure shuts every provider; a time window closes only what it covers', () => {
  const R = run([['c1', 'Clinic closed', 'Clinic closed', '3/9/2026', '3/9/2026', '', '', '', '', 'Approved'], ['p1', PATEL, 'Half day PTO', '3/10/2026', '', '3:00 PM', '5:00 PM', '', '', 'Pending']]);
  assert.ok(on(R, PATEL, MON + 7).every(s => s.ex && s.ex.closed) && on(R, OKAFOR, MON + 7).every(s => s.ex && s.ex.closed));
  const tue = on(R, PATEL, MON + 8);
  assert.deepEqual(tue.filter(s => s.pto).map(s => s.min), [h(15), h(15, 30), h(16, 30)]);
  assert.ok(tue.filter(s => s.min < h(15)).every(s => !s.pto));
  assert.ok(!on(R, OKAFOR, MON + 8).some(s => s.pto), 'another provider is untouched');
  // closed slots are never offered as open
  assert.ok(!R.slots.some(s => s.date === MON + 7 && s.out === 'avail'));
});

test('admin time turns clinical slots into admin; coverage on the template moves them to the covering provider', () => {
  const R = run([['a1', PATEL, 'Admin time', '3/11/2026', '', '3:00 PM', '4:00 PM', '', '', 'Approved'], ['p2', PATEL, 'PTO', '3/12/2026', '', '', '', OKAFOR, 'Yes', 'Approved']]);
  const wed = on(R, PATEL, MON + 9).filter(s => s.min >= h(15) && s.min < h(16));
  assert.ok(wed.length === 2 && wed.every(s => s.st.kind === 'blocked' && s.wasType === 'Telepsych'));
  assert.equal(on(R, PATEL, MON + 10).length, 0, 'the absent provider has no slots');
  const cov = on(R, OKAFOR, MON + 10);
  assert.equal(cov.length, 6); assert.ok(cov.every(s => s.covering === PATEL), 'Okafor works Patel’s template instead of their own');
});

test('NextGen check: pending, validated, not in NextGen, a different window, and PTO nobody entered', () => {
  const appts = [ap(MON + 7, 8, 0, PATEL, 'Provider PTO', 'Expected', 600), ap(MON + 8, 13, 0, PATEL, 'Provider PTO', 'Expected', 240),
    ap(MON + 14, 8, 0, OKAFOR, 'Provider PTO', 'Expected', 600), ap(MON + 15, 8, 0, OKAFOR, 'Provider PTO', 'Expected', 600)];
  const list = TX.parse(sheet([
    ['v', PATEL, 'PTO', '3/9/2026', '', '', '', '', '', 'Approved'],
    ['w', PATEL, 'Half day PTO', '3/10/2026', '', '3:00 PM', '5:00 PM', '', '', 'Submitted'],
    ['n', PATEL, 'PTO', '3/12/2026', '3/13/2026', '', '', '', '', 'Submitted'],
    ['p', PATEL, 'PTO', '3/19/2026', '', '', '', '', '', 'Pending'],
    ['c', PATEL, 'Call out', '3/20/2026', '', '', '', '', '', 'Pending'],
  ]));
  const V = TX.validate(list, appts, REF, { today: MON });
  const st = id => V.rows.find(r => r.e.id === id).state;
  assert.equal(st('v'), 'validated');
  assert.equal(st('w'), 'differs', 'NextGen has 1-5 PM, the exception says 3-5 PM');
  assert.equal(st('n'), 'not-in-ng');
  assert.equal(st('p'), 'pending');
  assert.equal(V.rows.find(r => r.e.id === 'c').ng, 'n/a', 'call-outs aren’t booked as PTO');
  assert.equal(V.orphans.length, 1); assert.equal(V.orphans[0].prov, OKAFOR); assert.equal(V.orphans[0].from, MON + 14); assert.equal(V.orphans[0].to, MON + 15);
  assert.ok(V.pending >= 3);
});
