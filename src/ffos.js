// FFOS workbook layout (version 4.2; 4.0 and 4.1 have no Income log): which cells are inputs, and how to edit them.

import { makeRef, parseRef, formulaRefs, rewriteRefs, numToCol } from './cellref.js';
import { FORMULA_MAP } from './formula-map.js';

export const SHEET = { monthEnd: 'Month-End', giving: 'Giving', settings: 'Settings', incomeLog: 'Income log' };

// Month-End: one column per month, C = March 2026 ... FX = December 2040.
export const FIRST_MONTH = { year: 2026, month: 3 };
export const FIRST_COL = 3;
export const MONTH_COUNT = 178;

export const MONTH_END_ROWS = {
  balances: range(7, 20),
  income: range(22, 33),
  familyPaid: [35],
  oneTime: [36],
  investValues: range(38, 43),
  investDeposits: range(45, 50),
  note: [60],
};
export const MONTH_END_INPUT_ROWS = Object.values(MONTH_END_ROWS).flat();

// Giving: rows 7-2006, columns A-F.
export const GIVING_FIRST_ROW = 7;
export const GIVING_LAST_ROW = 2006;
export const GIVING_COLS = { date: 'A', amount: 'B', recipient: 'C', paidFrom: 'D', household: 'E', note: 'F', deductible: 'G' };

// Income log (FFOS 4.2): rows 7-606. A date, B amount, C source (a Settings A45:A56 name), D Month-End month
// (a kept value; the app writes the month being closed), E the suggested month (a formula, never written), F note.
export const INCOME_LOG_FIRST_ROW = 7;
export const INCOME_LOG_LAST_ROW = 606;
export const INCOME_LOG_COLS = { date: 'A', amount: 'B', source: 'C', month: 'D', note: 'F' };

// Settings: the tables of rows (one row per slot, a blank name = an unused slot), column A onwards.
export const LAYOUT = {
  accounts: { first: 19, count: 14, cols: ['name', 'type', 'opening', 'estimate', 'active', 'required', 'notes'] },
  investments: { first: 36, count: 6, cols: ['name', 'type', 'opening', 'contributed', 'contributedThisYear', 'estimate', 'active', 'notes'] },
  // Columns I-J (sources) and H (recurring) exist from FFOS 3.8 on (the tax option); blank before.
  // Column K (sources) is "Statement closes on day" (1-31 or blank), from FFOS 4.2 on.
  sources: { first: 45, count: 12, cols: ['name', 'tithe', 'usual', 'frequency', 'day', 'from', 'until', 'notes', 'taxable', 'withheld', 'closeDay'] },
  recurring: { first: 60, count: 6, cols: ['name', 'amount', 'day', 'from', 'until', 'household', 'notes', 'deductible'] },
  goals: { first: 69, count: 20, cols: ['name', 'type', 'target', 'basedOn', 'currentFrom', 'account', 'targetDate'] },
};

// Settings goal rows: 69-88 (20 slots), columns A-G.
export const GOAL_FIRST_ROW = 69;
export const GOAL_SLOTS = 20;
export const GOAL_COLS = { name: 'A', type: 'B', target: 'C', basedOn: 'D', currentFrom: 'E', account: 'F', targetDate: 'G' };
// The same list as the workbook's validation on B69:B88.
export const GOAL_TYPES = ['Fixed Amount', 'Percentage', 'Multiple', 'Annual Contribution', 'Pay Down To', 'Save By Date', 'Tithe Balance'];

function range(a, b) {
  return Array.from({ length: b - a + 1 }, (_, i) => a + i);
}

/** "2026-04" -> Month-End column number. */
export function monthCol(ym) {
  const [y, m] = ym.split('-').map(Number);
  const idx = (y - FIRST_MONTH.year) * 12 + (m - FIRST_MONTH.month);
  if (!(idx >= 0 && idx < MONTH_COUNT)) throw new Error(`Month ${ym} is outside the workbook (2026-03 to 2040-12).`);
  return FIRST_COL + idx;
}

/** Excel date serial (1900 system) for "YYYY-MM-DD". */
export function dateSerial(iso) {
  const [y, m, d] = iso.split('-').map(Number);
  return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
}

export function serialToIso(n) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
  return d.toISOString().slice(0, 10);
}

// ---------- automatic formulas ----------

/**
 * Infer how a row's formula changes from one column to the next, from its formulas in two
 * neighbouring columns. Each reference gets a step {dc, dr} applied per column, whether or not
 * it carries $ (the Calc row references are absolute but still move with the month).
 */
export function inferSteps(f1, f2) {
  const a = formulaRefs(f1), b = formulaRefs(f2);
  if (a.length !== b.length) return null;
  const steps = a.map((r, i) => ({ dc: b[i].col - r.col, dr: b[i].row - r.row }));
  const check = rewriteRefs(f1, (r, i) => ({ col: r.col + steps[i].dc, row: r.row + steps[i].dr }));
  return check === f2 ? steps : null;
}

/** The template's automatic formula for a Month-End cell, or null when the template cell is blank. */
export function automaticFormula(ref) {
  const { col, row } = parseRef(ref);
  const entry = FORMULA_MAP[row];
  if (!entry) return null;
  if (col === FIRST_COL) return entry.first;
  if (entry.next == null) return null;
  const k = col - (FIRST_COL + 1);
  return rewriteRefs(entry.next, (r, i) => ({ col: r.col + entry.steps[i][0] * k, row: r.row + entry.steps[i][1] * k }));
}

// ---------- edits ----------

export const AUTO = Symbol('automatic');

/**
 * Month-End edits.
 * changes: [{month: 'YYYY-MM', row, value}] where value is a number, a string (note row only),
 * null (clear to blank) or AUTO (restore the automatic formula; blank if the cell has none).
 */
export function monthEndEdits(changes) {
  const edits = new Map();
  for (const { month, row, value } of changes) {
    if (!MONTH_END_INPUT_ROWS.includes(row)) throw new Error(`Month-End row ${row} is not an input row.`);
    const ref = makeRef(monthCol(month), row);
    if (value === AUTO || value === null) {
      const f = automaticFormula(ref);
      edits.set(ref, f ? { formula: f } : null);
    } else if (row === MONTH_END_ROWS.note[0]) {
      edits.set(ref, String(value));
    } else {
      if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error(`${ref}: a number is expected.`);
      edits.set(ref, value);
    }
  }
  return edits;
}

/**
 * Giving edits. rows: [{row, date, amount, recipient, paidFrom, household, note}] (row = sheet row).
 * date is "YYYY-MM-DD" or an Excel serial. Missing or null fields become blank cells.
 * tax: the workbook has the tax option (FFOS 3.8), so column G (Tax-deductible?) is written too.
 */
export function givingEdits(rows, { tax = false } = {}) {
  const edits = new Map();
  for (const g of rows) {
    if (!(g.row >= GIVING_FIRST_ROW && g.row <= GIVING_LAST_ROW)) throw new Error(`Giving row ${g.row} is outside the log.`);
    const r = g.row;
    edits.set(`A${r}`, typeof g.date === 'number' ? g.date : g.date ? dateSerial(g.date) : null);
    edits.set(`B${r}`, g.amount ?? null);
    for (const k of ['recipient', 'paidFrom', 'household', 'note', ...(tax ? ['deductible'] : [])]) {
      edits.set(`${GIVING_COLS[k]}${r}`, g[k] ? String(g[k]) : null);
    }
  }
  return edits;
}

/**
 * Income log edits (FFOS 4.2). rows: [{row, date, amount, source, month, note}] (row = sheet row). date and month
 * are Excel serials (month = the first of the Month-End month). A row with only {row} clears it. Column E (the
 * suggested month) is a formula and is never written.
 */
export function incomeLogEdits(rows) {
  const edits = new Map();
  for (const g of rows) {
    if (!(g.row >= INCOME_LOG_FIRST_ROW && g.row <= INCOME_LOG_LAST_ROW)) throw new Error(`Income log row ${g.row} is outside the log.`);
    for (const [k, col] of Object.entries(INCOME_LOG_COLS)) {
      const v = g[k] ?? null;
      const ref = `${col}${g.row}`;
      if (v === null || v === '') edits.set(ref, null);
      else if (k === 'source' || k === 'note') edits.set(ref, typeof v === 'number' && k === 'source' ? v : String(v));
      else {
        if (typeof v !== 'number' || !Number.isFinite(v)) throw new Error(`${ref}: a number is expected.`);
        edits.set(ref, v);
      }
    }
  }
  return edits;
}

/**
 * Settings goal edits. goals: [{slot, name, type, target, basedOn, currentFrom, account, targetDate}]
 * (slot 0-19). targetDate is "YYYY-MM-DD" or an Excel serial. Missing or null fields become blank cells;
 * a goal with only {slot} clears the row (a blank name is an unused slot).
 */
export function goalEdits(goals) {
  const edits = new Map();
  for (const g of goals) {
    if (!(Number.isInteger(g.slot) && g.slot >= 0 && g.slot < GOAL_SLOTS)) throw new Error(`Goal slot ${g.slot} is outside the list.`);
    const r = GOAL_FIRST_ROW + g.slot;
    for (const [k, col] of Object.entries(GOAL_COLS)) {
      const v = g[k] ?? null;
      const ref = `${col}${r}`;
      if (v === null || v === '') edits.set(ref, null);
      else if (k === 'targetDate') edits.set(ref, typeof v === 'number' ? v : dateSerial(v));
      else if (k === 'target') {
        if (typeof v !== 'number' || !Number.isFinite(v)) throw new Error(`${ref}: a number is expected.`);
        edits.set(ref, v);
      } else edits.set(ref, typeof v === 'number' ? v : String(v)); // a name Excel holds as a number stays a number
    }
  }
  return edits;
}

/**
 * Settings edits for the account, investment and income-source tables: only the cells that changed.
 * changes: [{table: 'accounts' | 'investments' | 'sources', slot, field, value}]; value is a number,
 * a string or null (blank). Dates (an income source's from and until) are Excel serials.
 */
export function settingsEdits(changes) {
  const edits = new Map();
  for (const { table, slot, field, value } of changes) {
    const t = LAYOUT[table];
    const col = t?.cols.indexOf(field);
    if (!t || !['accounts', 'investments', 'sources'].includes(table) || col < 0) throw new Error(`Settings: ${table}.${field} is not editable.`);
    if (!(Number.isInteger(slot) && slot >= 0 && slot < t.count)) throw new Error(`Settings: ${table} slot ${slot} is outside the table.`);
    const ref = `${numToCol(col + 1)}${t.first + slot}`;
    if (value === null || value === undefined || value === '') edits.set(ref, null);
    else if (typeof value === 'number') {
      if (!Number.isFinite(value)) throw new Error(`${ref}: a number is expected.`);
      edits.set(ref, value);
    } else edits.set(ref, String(value));
  }
  return edits;
}

