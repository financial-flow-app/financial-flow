// Dated deposits (FFOS 4.2's Income log), entered inside a month in the Ledger: listing, adding, changing, deleting,
// renaming the source, the close day, the change count, export (only Income log A-D and F, and Settings K) and the
// step from a 4.1 workbook (no Income log) to 4.2.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { importWorkbook } from '../src/import.js';
import { openWorkbook, exportWorkbook, sheetXml, readCells } from '../src/xlsx.js';
import { calculate } from '../src/calc.js';
import { dateSerial, SHEET } from '../src/ffos.js';
import {
  depositsIn, addDeposit, updateDeposit, deleteDeposit, depositProblem, parseCloseDay, setCloseDay, parseAmount,
  renameSetup, addSource, workbookEdits, changeSummary, changeCount, olderCopyCheck, monthView, setEntry,
} from '../src/entry.js';
import { SCENARIOS, TITHE_MONTH } from './scenarios/index.mjs';
import { buildScenario } from './scenarios/build.mjs';
import { logRows } from './scenarios/helpers.mjs';

const fixture = (f) => readFileSync(new URL(`../fixtures/${f}`, import.meta.url));
const d = dateSerial;
const TODAY = d('2026-10-30');
const ym = (data, s) => data.months.findIndex((m) => m.ym === s);
const dated = async () => {
  const bytes = await buildScenario(fixture('ffos-template.xlsx'), SCENARIOS.find((s) => s.name === 'tithe-dated'));
  return { bytes, base: await importWorkbook(bytes) };
};

test('deposits: a month lists the deposits counted in it, whatever their date', async () => {
  const { base: data } = await dated();
  const dates = (i, slot) => depositsIn(data, i, slot).map((g) => g.date);
  assert.deepEqual(dates(ym(data, '2026-09'), 0), ['2026-09-25', '2026-09-28', '2026-10-05', '2026-10-11'].map(d), 'Pay closes on the 11th');
  assert.deepEqual(dates(ym(data, '2026-08'), 0), [d('2026-10-20')], 'a kept month wins over the suggestion');
  assert.deepEqual(dates(ym(data, '2026-10'), 0), [d('2026-10-12')]);
  assert.deepEqual(dates(ym(data, '2026-11'), 2), [d('2026-10-25')], 'Side closes on the 23rd');
  const view = monthView(data, calculate(data, TODAY), ym(data, '2026-10'));
  const [pay, gift, side] = view.income;
  assert.deepEqual([pay.canDeposit, gift.canDeposit, side.canDeposit], [true, true, false], 'Add only on tithe-able sources');
  assert.equal(side.deposits.length, 1, 'but every source lists its deposits');
  assert.deepEqual([pay.auto, pay.depositTotal, pay.closeDay], [400, 400, 11]);
});

test('deposits: add keeps the month being filled, edit keeps it, delete frees the row', async () => {
  const { base } = await dated();
  const data = structuredClone(base);
  const oct = ym(data, '2026-10');
  const row = addDeposit(data, oct, 0, { date: d('2026-11-06'), amount: 450, note: '  Synthetic  ' });
  assert.equal(row, 16, 'the first empty row after the nine');
  assert.deepEqual(data.incomeLog.find((g) => g.row === 16), { row: 16, date: d('2026-11-06'), amount: 450, source: 'Pay', month: d('2026-10-01'), note: 'Synthetic' });
  assert.ok(depositsIn(data, oct, 0).some((g) => g.row === 16), 'listed in October although Pay closes on the 11th');
  // A row typed in Excel without a month takes the month it was edited in.
  updateDeposit(data, 9, ym(data, '2026-09'), { date: d('2026-10-05'), amount: 550, note: '' });
  assert.deepEqual(data.incomeLog.find((g) => g.row === 9), { row: 9, date: d('2026-10-05'), amount: 550, source: 'Pay', month: d('2026-09-01'), note: null });
  deleteDeposit(data, 10);
  assert.equal(addDeposit(data, oct, 1, { date: d('2026-10-31'), amount: 5 }), 10, 'a deleted row is used again');
  assert.equal(changeSummary(base, data).deposits, 3, "rows 16, 9 and 10 (deleted, then used again)");
  // The grey value follows the deposits.
  const out = calculate(data, TODAY);
  assert.equal(out.months[oct].Auto0, 400 + 450);
  // The log has 600 rows.
  const full = structuredClone(base);
  for (let i = 0; i < 600 - 9; i++) assert.notEqual(addDeposit(full, oct, 0, { date: d('2026-10-01'), amount: 1 }), null);
  assert.equal(addDeposit(full, oct, 0, { date: d('2026-10-01'), amount: 1 }), null, 'all 600 rows used');
});

test('deposits: what the form asks for, and the close day', () => {
  assert.equal(depositProblem(null, parseAmount('5')), 'Pick the date of the deposit.');
  assert.equal(depositProblem(d('2026-10-01'), parseAmount('')), 'Enter the amount.');
  assert.equal(depositProblem(d('2026-10-01'), parseAmount('abc')), 'Enter a number, like 1234.56');
  assert.equal(depositProblem(d('2026-10-01'), parseAmount('1,200.50')), null);
  assert.deepEqual(parseCloseDay(''), { value: null });
  assert.deepEqual(parseCloseDay(' 11 '), { value: 11 });
  for (const bad of ['0', '32', '3.5', 'x']) assert.ok(parseCloseDay(bad).error, bad);
});

test('deposits: renaming a source renames its deposits, so they stay with it', async () => {
  const { base } = await dated();
  const data = structuredClone(base);
  data.incomeLog[0] = { ...data.incomeLog[0], source: 'PAY' }; // typed in Excel in another case
  renameSetup(data, 'sources', 0, 'Wages');
  assert.deepEqual(data.incomeLog.filter((g) => g.source === 'Wages').length, 6);
  assert.deepEqual(calculate(data, TODAY).titheMonths, calculate(base, TODAY).titheMonths, 'tithe is unchanged');
});

test('deposits: export writes only Income log A-D and F, and Settings K; E and every formula stay', async () => {
  const { bytes, base } = await dated();
  const data = structuredClone(base);
  const oct = ym(data, '2026-10');
  addDeposit(data, oct, 0, { date: d('2026-11-06'), amount: 450, note: 'Synthetic' });
  updateDeposit(data, 8, ym(data, '2026-09'), { date: d('2026-09-25'), amount: 250 });
  deleteDeposit(data, 10);
  setCloseDay(data, 1, 28);
  const edits = workbookEdits(base, data);
  assert.deepEqual([...edits.get(SHEET.incomeLog).keys()].sort(),
    ['A10', 'A16', 'A8', 'B10', 'B16', 'B8', 'C10', 'C16', 'C8', 'D10', 'D16', 'D8', 'F10', 'F16', 'F8'].sort());
  assert.deepEqual([...edits.get(SHEET.settings).keys()], ['K46']);
  const wb = await openWorkbook(bytes);
  const out = await exportWorkbook(wb, edits);
  const x0 = await sheetXml(wb, SHEET.incomeLog);
  const x1 = await sheetXml(await openWorkbook(out), SHEET.incomeLog);
  const tail = (x) => x.slice(x.indexOf('</sheetData>'));
  assert.equal(tail(x1), tail(x0), 'validations, filter and merges are untouched');
  const c0 = readCells(x0), c1 = readCells(x1);
  for (let r = 7; r <= 606; r++) assert.equal(c1.get(`E${r}`)?.formula?.text, c0.get(`E${r}`)?.formula?.text, `E${r}`);
  const back = await importWorkbook(out);
  assert.deepEqual(back.incomeLog, data.incomeLog);
  assert.deepEqual(back.sources, data.sources);
  assert.equal(changeCount(back, data), 0);
});

test('from 4.1 to 4.2: data saved by an older app version has no Income log, and nothing changes by itself', async () => {
  const old = await importWorkbook(await buildScenario(fixture('ffos-4.0-template.xlsx'), TITHE_MONTH));
  // As 0.8.2 stored it on the phone: no Income log and no close days at all.
  const phone = structuredClone(old);
  delete phone.incomeLog;
  delete phone.hasIncomeLog;
  phone.sources = phone.sources.map(({ closeDay, ...s }) => s);
  const data = structuredClone(phone);
  assert.equal(changeCount(phone, data), 0);
  assert.equal(monthView(data, calculate(data, TODAY), ym(data, '2026-10')).income[0].canDeposit, false);
  setEntry(data, ym(data, '2026-11'), 'income', 0, 700);
  addSource(data, ym(data, '2026-11'), { name: 'Side', tithe: 'Yes', closeDay: 5 });
  const edits = workbookEdits(phone, data);
  assert.ok(!edits.has(SHEET.incomeLog), 'a 4.1 export writes no Income log');
  assert.ok(![...edits.get(SHEET.settings).keys()].some((ref) => ref.startsWith('K')), 'and no close day');
  // A 4.2 workbook built from that export, with dated deposits and close days: importing it over
  // the phone's 4.1 export doesn't warn just because it has them.
  const next = await importWorkbook(await buildScenario(fixture('ffos-template.xlsx'), {
    ...TITHE_MONTH,
    settings: { ...TITHE_MONTH.settings, K45: 11 },
    incomeLog: logRows([{ date: '2026-10-05', amount: 100, source: 'Pay', month: '2026-09' }]),
  }));
  assert.deepEqual(olderCopyCheck({ exported: phone, exportedAt: '2026-12-06T10:00:00.000Z' }, next).warn, false);
});
