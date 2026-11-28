// Run with: node --test Ride_Plan_App/tests
// Expected numbers come from running the original web page's code.
const test = require('node:test');
const assert = require('node:assert/strict');
const L = require('../logic.js');

const S = { ...L.DEF_SETTINGS };
const near = (a, b, eps = 1e-9) => assert.ok(Math.abs(a - b) <= eps, `${a} is not ~${b}`);

test('drive estimates', () => {
  assert.deepEqual(L.est('dt', 'air'), { mi: 6.5, min: 14 });
  assert.deepEqual(L.est('dt', 'dt'), { mi: 3, min: 9 });
  assert.deepEqual(L.est('dt', 'pc'), { mi: 33, min: 52 }); // canyon extra
  assert.deepEqual(L.est('sh', 'sa'), { mi: 13.7, min: 24 });
  assert.deepEqual(L.est('dt', 'og'), { mi: 41.9, min: 50 });
  assert.deepEqual(L.est('dt', 'nowhere'), { mi: 0, min: 0 });
});

test('formatting', () => {
  assert.deepEqual([0, 725, 1515, -30, null].map(L.fmt), ['12:00 am', '12:05 pm', '1:15 am', '11:30 pm', '—']);
  assert.deepEqual([12.5, 12, -3.456, 0].map(L.money), ['$12.50', '$12', '-$3.46', '$0']);
  assert.deepEqual(['06:30', '7:05', 'x', ''].map(L.toMin), [390, 425, null, null]);
});

test('address rule maps 1200 E 2100 S to the airport', () => {
  assert.equal(L.areaOverride('1200 E 2100 S, Salt Lake City'), 'air');
  assert.equal(L.areaOverride('1200 East 2100 South'), 'air');
  assert.equal(L.areaOverride('2100 S. 1200 E'), 'air');
  assert.equal(L.areaOverride('123 Main St'), null);
});

const planRides = [
  { id: 'a', app: 'Lyft', time: '06:00', pay: 28, from: 'dt', to: 'air' },
  { id: 'b', app: 'Uber', time: '07:00', pay: 22, from: 'air', to: 'sh' },
  { id: 'c', app: 'Lyft', time: '07:20', pay: 15, from: 'dr', to: 'dt' },
  { id: 'd', app: 'Lyft', time: '', pay: 10, from: 'dt', to: 'dt' },
];

test('plan analysis: conflict, gap and weakest ride', () => {
  const p = L.analyzePlan(planRides, S);
  assert.equal(p.incomplete, 1);
  assert.equal(p.pay, 65);
  assert.equal(p.shiftStart, 336);
  assert.equal(p.shiftEnd, 505);
  near(p.miles, 64.7, 1e-9);
  near(p.grossHr, 23.076923076923077);
  near(p.gapExtra, 3.96, 1e-9);
  assert.equal(p.conflicts, 1);
  assert.equal(p.gapMin, 33);
  assert.equal(p.weakestId, 'c');
  assert.equal(p.verdict.cls, 'v-bad');
  assert.equal(p.verdict.text, "Timing conflict: 1 ride can't be reached on time");
  assert.deepEqual(p.steps.map(x => [x.r.id, x.cls, x.label, x.arrive, x.end]), [
    ['a', 'ok', '15 min spare', 345, 378],
    ['b', 'gap', '33 min gap', 387, 443],
    ['c', 'bad', 'Late by 34 min', 474, 505],
  ]);
});

test('plan analysis: good schedule verdict', () => {
  const g = L.analyzePlan([{ id: 'x', app: 'Lyft', time: '05:00', pay: 60, from: 'dt', to: 'po' }], S);
  assert.equal(g.verdict.cls, 'v-good');
  assert.equal(g.verdict.text, 'Good schedule: about $43.37/hr before car costs');
  assert.equal(g.verdict.sub, 'That beats your on-demand estimate of $22/hr by 97%.');
});

function sampleDay() {
  const d = L.newDay('2026-11-28');
  d.plan.rides = planRides.slice(0, 3);
  d.actual = { start: '05:30', end: '', miles: null, rides: [
    { id: 'r1', app: 'Lyft', kind: 'Reserved', time: '06:05', dtime: '06:30', pay: 28, tip: 5, from: 'dt', to: 'air' },
    { id: 'r2', app: 'Uber', kind: 'On-demand', time: '06:45', dtime: '', pay: 9.5, tip: null, from: 'air', to: 'dt' },
    { id: 'r3', app: 'Uber', kind: 'Reserved', time: '07:40', dtime: '08:05', pay: 20, tip: 2, from: 'air', to: 'sh', tmi: 9 },
    { id: 'r4', app: 'Lyft', kind: 'On-demand', time: '23:50', dtime: '00:20', pay: 12, tip: null, from: 'dt', to: 'sh' },
  ] };
  return d;
}

test('actual day summary, including a ride past midnight', () => {
  const a = L.analyzeActual(sampleDay(), S);
  assert.deepEqual(a.rides.map(r => [r.id, r.t, r.endT, r.tm, r.mi]), [
    ['r1', 365, 390, 25, 6.5], ['r2', 405, 419, 14, 6.5], ['r3', 460, 485, 25, 9], ['r4', 1430, 1460, 30, 4],
  ]);
  assert.equal(a.total, 76.5);
  assert.equal(a.shiftMin, 1130);
  near(a.miles, 46.5, 1e-9);
  near(a.net, 63.48, 1e-9);
  assert.deepEqual([a.resCount, a.resPay, a.odCount, a.odPay], [2, 48, 2, 21.5]);
});

test('planned rides are matched to actual rides', () => {
  const m = L.matchPlan(sampleDay(), S);
  assert.deepEqual(m.map(x => [x.p.id, x.a && x.a.id, x.status]), [['a', 'r1', 'done'], ['b', 'r2', 'done'], ['c', 'r3', 'done']]);
});

test('screenshot import: areas, address rule, times and notes', () => {
  const [r] = L.importRides([{ app: 'uber', pickup_time: '6:05', pay: '24.5', pickup_area: 'zz', dropoff_area: 'sh',
    pickup_address: '1200 E 2100 S', dropoff_address: null, date: 'Fri, Nov 28', trip_minutes: null, trip_miles: 7 }], 'plan', S);
  assert.equal(r.app, 'Uber');
  assert.equal(r.time, '06:05');
  assert.equal(r.pay, 24.5);
  assert.equal(r.from, 'air');
  assert.equal(r.to, 'sh');
  assert.equal(r.tmi, 7);
  assert.equal(r.note, 'Fri, Nov 28 · 1200 E 2100 S');
  const [a] = L.importRides([{ app: 'Lyft', kind: 'Scheduled', pickup_time: '18:30', dropoff_time: '19:05:00', pay: 30, tip: 4 }], 'actual', S);
  assert.deepEqual([a.kind, a.time, a.dtime, a.tip, a.from, a.to], ['Reserved', '18:30', '19:05', 4, 'dt', 'dt']);
});

test('backup round trip keeps days and fills defaults', () => {
  const d = sampleDay();
  const back = L.parseBackup(JSON.stringify({ settings: { base: 25 }, days: { '2026-11-28': d, junk: {} } }));
  assert.equal(back.settings.base, 25);
  assert.equal(back.settings.cpm, 0.28);
  assert.deepEqual(Object.keys(back.days), ['2026-11-28']);
  assert.equal(back.days['2026-11-28'].actual.rides.length, 4);
  assert.throws(() => L.parseBackup('{"hello":1}'));
});

test('coaching prompt includes the day data', () => {
  const p = L.coachPrompt(sampleDay(), S);
  assert.match(p, /on 2026-11-28/);
  assert.match(p, /"grossPerHour":23/);
  assert.match(p, /Score: X\/10/);
});

test('schema lists every field as required', () => {
  const s = L.rideSchema('actual');
  const item = s.properties.rides.items;
  assert.deepEqual(item.required.sort(), Object.keys(item.properties).sort());
  assert.equal(item.additionalProperties, false);
});
