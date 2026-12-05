// Tithe by month, worked out day by day (FFOS 4.2), on synthetic cases with "today" fixed at 2026-10-30.
// Excel's own results for the same cases are in test/parity (recorded on the day Excel ran them).

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { SCENARIOS, DATED_MONTHS } from './scenarios/index.mjs';
import { buildScenario } from './scenarios/build.mjs';
import { importWorkbook } from '../src/import.js';
import { calculate, suggestedMonth } from '../src/calc.js';
import { dashboardView } from '../src/dashboard.js';
import { dateSerial } from '../src/ffos.js';
import { round } from '../src/excel.js';

const template = readFileSync(new URL('../fixtures/ffos-template.xlsx', import.meta.url));
const today = dateSerial('2026-10-30');
const ym = (iso) => dateSerial(`${iso}-01`);

async function run(name, at = today) {
  const data = await importWorkbook(await buildScenario(template, SCENARIOS.find((s) => s.name === name)));
  const out = calculate(data, at);
  return { data, out, view: dashboardView(out, data, at) };
}

/** History rows for Aug-Oct 2026 as [carried, due, given, balance, extra]. */
const augToOct = (out) => ['2026-08', '2026-09', '2026-10'].map((m) => {
  const t = out.titheMonths.find((x) => x.start === ym(m));
  return [t.carried, t.due, t.given, t.balance, t.extra];
});
const thisMonth = (out) => [out.metrics['Tithe Owed This Month'], out.metrics['Tithe Given This Month'], out.metrics['Tithe Balance Now']];

test('tithe TM: typed pay counts on the 1st; giving beyond what is owed is dropped at once (No)', async () => {
  const { out, view } = await run('tithe-month-no-carry');
  assert.deepEqual(augToOct(out), [[0, 100, 150, 0, 50], [0, 50, 20, 30, 0], [30, 200, 100, 130, 0]]);
  assert.deepEqual(thisMonth(out), [230, 100, 130]);
  assert.equal(view.tithe.line, 'This month: $100 given of $230 owed');
  const oct = out.titheMonths.find((x) => x.start === ym('2026-10'));
  assert.deepEqual([oct.label, oct.status], ['Oct 2026', 'In progress']);
  assert.equal(out.titheMonths.find((x) => x.start === ym('2026-09')).status, 'Carried forward');
  assert.equal(out.titheMonths.find((x) => x.start === ym('2026-08')).status, '✓ Settled');
});

test('tithe TY: the same with extra giving carried forward as a credit (Yes)', async () => {
  const { out } = await run('tithe-month-carry');
  assert.deepEqual(augToOct(out).map((r) => r[3]), [-50, -20, 80]);
  assert.deepEqual(augToOct(out).map((r) => r[4]), [0, 0, 0]);
  assert.deepEqual(thisMonth(out).slice(0, 2), [180, 100]);
});

test('tithe TD: deposits count on their own dates, in the month suggested by the close day', async () => {
  const { data, out } = await run('tithe-dated');
  assert.deepEqual(out.incomeLog.map((g) => g.LgMonth), DATED_MONTHS.map(ym));
  const me = (m, s) => out.months.find((r) => r.ym === m)[`Inc${s}`];
  assert.deepEqual([me('2026-08', 0), me('2026-09', 0), me('2026-10', 0), me('2026-10', 1), me('2026-10', 2), me('2026-11', 2)], [50, 2000, 400, 100, 20, 10]);
  assert.deepEqual(augToOct(out), [[0, 0, 0, 0, 0], [0, 120, 130, 100, 110], [100, 135, 0, 235, 0]]);
  assert.deepEqual(thisMonth(out), [235, 0, 235]);
  // The suggestion (Income log E): close day 11 (<= 15) puts 10/5 and 10/11 in September, 10/12 in October;
  // close day 23 (>= 16) puts 10/20 in October and 10/25 in November; no close day = the calendar month.
  assert.deepEqual(out.incomeLog.map((g) => g.Suggested), ['2026-09', '2026-09', '2026-09', '2026-09', '2026-10', '2026-10', '2026-10', '2026-10', '2026-11'].map(ym));
  assert.equal(suggestedMonth({ date: dateSerial('2026-10-05'), source: 'PAY' }, data.sources), ym('2026-09'), 'source names match whatever the case');
  assert.equal(suggestedMonth({ date: dateSerial('2026-10-05'), source: 'Unknown' }, data.sources), ym('2026-10'), 'an unknown source: the calendar month');
  assert.equal(suggestedMonth({ date: null, source: 'Pay' }, data.sources), null);
});

test('tithe TDT: a typed Month-End amount above its deposits counts the rest on the 1st', async () => {
  const { out } = await run('tithe-dated-typed');
  assert.deepEqual(augToOct(out), [[0, 0, 0, 0, 0], [0, 130, 130, 100, 100], [100, 135, 0, 235, 0]]);
  assert.equal(out.months.find((r) => r.ym === '2026-09').TitheUnd, 100);
});

test('tithe TDK: kept months stay put when a close day changes; only the suggestions move', async () => {
  const { out } = await run('tithe-dated-kept');
  const me = (m) => out.months.find((r) => r.ym === m).Inc0;
  assert.deepEqual([me('2026-08'), me('2026-09'), me('2026-10')], [50, 2000, 400]);
  assert.equal(out.incomeLog[2].Suggested, ym('2026-10'), 'the 10/5 row is now suggested for October');
  assert.equal(out.incomeLog[2].LgMonth, ym('2026-09'), 'but it keeps September');
});

test('tithe invariants: the table\'s given is each month\'s Given; with no dated rows, due = round(rate × tithe-able income)', async () => {
  for (const sc of SCENARIOS) {
    const { data, out } = await run(sc.name);
    const rate = Number(data.settings.titheRate);
    for (const r of out.months) {
      const t = out.titheMonths.find((x) => x.start === r.MonthStart);
      if (!t) continue; // before the tracking-start month
      assert.ok(Math.abs(t.given - r.Given) < 1e-9, `${sc.name} ${r.ym}: given ${t.given} vs Given ${r.Given}`);
      if (data.incomeLog.length === 0) assert.equal(t.due, round(rate * r.TitheInc, 2), `${sc.name} ${r.ym}: due`);
    }
  }
});

test('tithe: a workbook without an Income log (FFOS 4.0/4.1) gives the same months as 4.2 with no dated rows', async () => {
  const sc = SCENARIOS.find((s) => s.name === 'tithe-month-no-carry');
  const old = readFileSync(new URL('../fixtures/ffos-4.0-template.xlsx', import.meta.url));
  const a = await importWorkbook(await buildScenario(old, sc));
  const b = await importWorkbook(await buildScenario(template, sc));
  assert.equal(a.hasIncomeLog, false);
  assert.deepEqual(calculate(a, today).titheMonths, calculate(b, today).titheMonths);
  // Data an older app version saved on the phone has no Income log at all.
  const saved = structuredClone(a);
  delete saved.incomeLog;
  delete saved.hasIncomeLog;
  assert.deepEqual(calculate(saved, today).titheMonths, calculate(a, today).titheMonths);
});

test('tithe: goals that name the old quarter numbers read the month ones (4.0 files)', async () => {
  const { data } = await run('tithe-month-no-carry');
  data.goals[0] = { name: 'Old name', type: 'Fixed Amount', target: 500, basedOn: null, currentFrom: 'Tithe Owed This Quarter', account: null, targetDate: null };
  data.goals[1] = { name: 'Tithe (this month)', type: 'Tithe Balance', target: null, basedOn: null, currentFrom: null, account: null, targetDate: null };
  const out = calculate(data, today);
  assert.equal(out.goals[0].current, 230);
  assert.deepEqual([out.goals[1].target, out.goals[1].current, out.goals[1].note], [230, 100, 'This month']);
});
