// Monthly entry logic, kept apart from the screen so it can be tested:
// parsing amounts, which month to fill, what each field shows, and turning
// the user's entries into workbook edits for export.

import { isBlank, N, is, DATE, YEAR, MONTH, DAYOF } from './excel.js';
import {
  MONTH_END_ROWS, AUTO, SHEET, monthEndEdits, givingEdits, goalEdits, settingsEdits, incomeLogEdits, GIVING_FIRST_ROW, GIVING_LAST_ROW,
  INCOME_LOG_FIRST_ROW, INCOME_LOG_LAST_ROW, INCOME_LOG_COLS, GOAL_COLS, GOAL_TYPES,
} from './ffos.js';
import { METRIC_NAMES, sameName, logMonth } from './calc.js';

const LIMIT = 1e9; // the workbook's own validation: a number between -1,000,000,000 and 1,000,000,000

/** "1,234.50", "$1,234", "-50", "(50)" -> number. Blank -> null. Anything else -> {error}. */
export function parseAmount(text) {
  let t = String(text ?? '').trim();
  if (t === '') return { value: null };
  let neg = false;
  if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1); }
  t = t.replace(/[\s$,]/g, '');
  if (t.startsWith('-')) { neg = !neg; t = t.slice(1); }
  if (!/^(\d+\.?\d*|\.\d+)$/.test(t)) return { error: 'Enter a number, like 1234.56' };
  const v = (neg ? -1 : 1) * Number(t);
  if (Math.abs(v) > LIMIT) return { error: 'That number is too large for the workbook.' };
  return { value: v };
}

/** The sections of a month, in Month-End order: data key, sheet rows. */
const SECTIONS = [
  ['balances', MONTH_END_ROWS.balances],
  ['income', MONTH_END_ROWS.income],
  ['family', MONTH_END_ROWS.familyPaid],
  ['oneTime', MONTH_END_ROWS.oneTime],
  ['invValues', MONTH_END_ROWS.investValues],
  ['deposits', MONTH_END_ROWS.investDeposits],
];

const cellsOf = (m, key) => (Array.isArray(m[key]) ? m[key] : [m[key]]);
const sameCell = (a, b) => a.kind === b.kind && a.value === b.value;

/** Set one Month-End input: a number types it, null puts it back to automatic. Returns false if not editable. */
export function setEntry(data, monthIndex, key, slot, value) {
  const m = data.months[monthIndex];
  const cell = cellsOf(m, key)[slot ?? 0];
  if (cell.kind === 'formula') return false; // a formula the user set in Excel: change it there
  const next = value === null ? { kind: 'auto', value: null } : { kind: 'typed', value };
  if (Array.isArray(m[key])) m[key][slot] = next;
  else m[key] = next;
  return true;
}

export function setNote(data, monthIndex, text) {
  const t = String(text ?? '').trim();
  data.months[monthIndex].note = t === '' ? null : t;
}

// ---------- Giving ----------

/** Add a donation in the first empty row of the log. Returns the row, or null if the log is full. */
export function addGift(data, gift) {
  const used = new Set(data.giving.map((g) => g.row));
  for (let r = GIVING_FIRST_ROW; r <= GIVING_LAST_ROW; r++) {
    if (!used.has(r)) {
      data.giving.push(cleanGift({ ...gift, row: r }, data.hasTax));
      data.giving.sort((a, b) => a.row - b.row);
      return r;
    }
  }
  return null;
}

export function updateGift(data, row, gift) {
  const i = data.giving.findIndex((g) => g.row === row);
  if (i >= 0) data.giving[i] = cleanGift({ ...gift, row }, data.hasTax);
}

export function deleteGift(data, row) {
  data.giving = data.giving.filter((g) => g.row !== row);
}

function cleanGift(g, tax) {
  const text = (v) => (isBlank(v) || String(v).trim() === '' ? null : String(v).trim());
  return {
    row: g.row,
    date: typeof g.date === 'number' ? g.date : null,
    amount: typeof g.amount === 'number' ? g.amount : null,
    recipient: text(g.recipient),
    paidFrom: text(g.paidFrom),
    household: text(g.household),
    note: text(g.note),
    ...(tax ? { deductible: text(g.deductible) } : {}),
  };
}

// ---------- Income log (FFOS 4.2): dated deposits, for tithe by date ----------
// A deposit added or edited in month i keeps that month (column D), so it never moves to another Month-End column.

const monthStart = (data, i) => { const [y, m] = data.months[i].ym.split('-').map(Number); return DATE(y, m, 1); };
const LOG_FIELDS = Object.keys(INCOME_LOG_COLS);

/** The deposits of income source `slot` counted in month i (its kept month, else the suggested one), by date. */
export function depositsIn(data, i, slot) {
  const name = data.sources[slot].name;
  const start = monthStart(data, i);
  return (data.incomeLog ?? [])
    .filter((g) => sameName(g.source, name) && logMonth(g, data.sources) === start)
    .sort((a, b) => N(a.date) - N(b.date) || a.row - b.row);
}

/** What's missing before a deposit can be saved, or null. date: a serial or null; amount: parseAmount's result. */
export function depositProblem(date, amount) {
  if (typeof date !== 'number') return 'Pick the date of the deposit.';
  if (amount.error) return amount.error;
  if (amount.value === null) return 'Enter the amount.';
  return null;
}

/** Add a deposit for income source `slot` in month i, in the first empty row. Returns the row, or null when the log is full. */
export function addDeposit(data, i, slot, { date, amount, note = null }) {
  const used = new Set((data.incomeLog ?? []).map((g) => g.row));
  for (let r = INCOME_LOG_FIRST_ROW; r <= INCOME_LOG_LAST_ROW; r++) {
    if (used.has(r)) continue;
    data.incomeLog = [...(data.incomeLog ?? []), { row: r, date, amount, source: data.sources[slot].name, month: monthStart(data, i), note: cleanText(note) }]
      .sort((a, b) => a.row - b.row);
    return r;
  }
  return null;
}

/** Change a deposit's date, amount or note. It keeps its source and now keeps month i (where it was edited). */
export function updateDeposit(data, row, i, { date, amount, note = null }) {
  data.incomeLog = data.incomeLog.map((g) => (g.row === row ? { ...g, date, amount, month: monthStart(data, i), note: cleanText(note) } : g));
}

export function deleteDeposit(data, row) {
  data.incomeLog = data.incomeLog.filter((g) => g.row !== row);
}

/** "Statement closes on day": blank, or a whole day 1-31. Returns {value} or {error}. */
export function parseCloseDay(text) {
  const t = String(text ?? '').trim();
  if (t === '') return { value: null };
  if (!/^\d{1,2}$/.test(t) || Number(t) < 1 || Number(t) > 31) return { error: 'Enter a day from 1 to 31, or leave it blank.' };
  return { value: Number(t) };
}

export function setCloseDay(data, slot, day) {
  data.sources[slot] = { ...data.sources[slot], closeDay: day ?? null };
}

// ---------- Goals (Settings rows 69-88) ----------

const GOAL_FIELDS = Object.keys(GOAL_COLS);
const SPECIFIC = 'Specific Account';

/** Which fields a goal type uses. Tithe Balance takes its target and current value from this month's tithe. */
export function goalNeeds(type) {
  const t = String(type ?? '').toLowerCase();
  const tithe = t === 'tithe balance';
  return {
    target: !tithe,
    basedOn: t === 'percentage' || t === 'multiple',
    currentFrom: !tithe,
    targetDate: t === 'save by date',
  };
}

/** The choices the goal form offers, all from the workbook: types, metrics and the named accounts. */
export function goalChoices(data) {
  const accounts = [...data.accounts, ...data.investments].map((a) => a.name).filter((n) => !isBlank(n)).map(String);
  return { types: GOAL_TYPES, metrics: METRIC_NAMES, accounts };
}

/** A goal as the form saves it: fields its type doesn't use are blank; the account only with Specific Account. */
export function cleanGoal(g) {
  const text = (v) => (isBlank(v) || String(v).trim() === '' ? null : typeof v === 'number' ? v : String(v).trim());
  const need = goalNeeds(g.type);
  const basedOn = need.basedOn ? text(g.basedOn) : null;
  const currentFrom = need.currentFrom ? text(g.currentFrom) : null;
  const usesAccount = is(basedOn, SPECIFIC) || is(currentFrom, SPECIFIC);
  return {
    name: text(g.name),
    type: text(g.type),
    target: need.target && typeof g.target === 'number' ? g.target : null,
    basedOn,
    currentFrom,
    account: usesAccount ? text(g.account) : null,
    targetDate: need.targetDate && typeof g.targetDate === 'number' ? g.targetDate : null,
  };
}

/** What's missing before a goal can be saved, or null. A Save By Date goal may leave its date blank. */
export function goalProblem(g) {
  const need = goalNeeds(g.type);
  if (isBlank(g.name) || String(g.name).trim() === '') return 'Give the goal a name.';
  if (isBlank(g.type)) return 'Pick a type.';
  if (need.target && typeof g.target !== 'number') return 'Enter the target.';
  if (need.basedOn && isBlank(g.basedOn)) return 'Pick what the target is based on.';
  if (need.currentFrom && isBlank(g.currentFrom)) return 'Pick where the current value comes from.';
  if ((is(g.basedOn, SPECIFIC) && need.basedOn) || (is(g.currentFrom, SPECIFIC) && need.currentFrom)) {
    if (isBlank(g.account)) return 'Pick the account.';
  }
  return null;
}

/** Add a goal in the first slot with a blank name. Returns the slot, or null when all 20 are used. */
export function addGoal(data, goal) {
  const slot = data.goals.findIndex((g) => isBlank(g.name));
  if (slot < 0) return null;
  data.goals[slot] = cleanGoal(goal);
  return slot;
}

export function updateGoal(data, slot, goal) {
  data.goals[slot] = cleanGoal(goal);
}

/** Clear the goal's row (a blank name means an unused slot). */
export function deleteGoal(data, slot) {
  data.goals[slot] = Object.fromEntries(GOAL_FIELDS.map((k) => [k, null]));
}

// ---------- Accounts, investments and income sources (Settings rows) ----------
// Adding uses an unused slot (a blank name), so no past month changes. A new account is not
// "required monthly": that would ask for its balance in every month since the opening date.
// Closing types $0 in the month it closed and retires it; ending an income source sets Until.

export const ACCOUNT_TYPES = ['Checking', 'Savings', 'Cash', 'Card', 'Loan'];
export const INVESTMENT_TYPES = ['Investment', 'Retirement'];
const SETUP_FIELDS = {
  accounts: ['name', 'type', 'opening', 'estimate', 'active', 'required'],
  investments: ['name', 'type', 'opening', 'contributed', 'contributedThisYear', 'estimate', 'active'],
  sources: ['name', 'tithe', 'usual', 'frequency', 'day', 'from', 'until', 'taxable', 'withheld', 'closeDay'],
};
const named = (x) => !isBlank(x.name) && String(x.name).trim() !== '';
const cleanText = (v) => (isBlank(v) || String(v).trim() === '' ? null : String(v).trim());

/** Free slots left in a table ('accounts', 'investments' or 'sources'). */
export const freeSlots = (data, table) => data[table].filter((x) => !named(x)).length;

/** What's wrong with a new or renamed account or investment, or null. Names must differ: goals find accounts by name. */
export function setupProblem(data, table, item, slot = null) {
  const name = cleanText(item.name);
  if (!name) return 'Give it a name.';
  if (table === 'accounts' && !ACCOUNT_TYPES.some((t) => is(item.type, t))) return 'Pick a type.';
  if (table === 'investments' && !INVESTMENT_TYPES.some((t) => is(item.type, t))) return 'Pick a type.';
  const others = table === 'sources'
    ? data.sources.filter((x, k) => k !== slot)
    : [...data.accounts.filter((x, k) => !(table === 'accounts' && k === slot)), ...data.investments.filter((x, k) => !(table === 'investments' && k === slot))];
  if (others.some((x) => named(x) && String(x.name).trim().toLowerCase() === name.toLowerCase())) return `"${name}" is already used. Pick another name.`;
  return null;
}

/** Add an everyday account (starts at $0, not required). Returns the slot, or null when all 14 are used. */
export function addAccount(data, { name, type }) {
  const slot = data.accounts.findIndex((x) => !named(x));
  if (slot < 0) return null;
  data.accounts[slot] = { ...data.accounts[slot], name: cleanText(name), type, opening: 0, estimate: 'No', active: 'Yes', required: 'No' };
  return slot;
}

/** Add an investment account (starts at $0). Returns the slot, or null when all 6 are used. */
export function addInvestment(data, { name, type }) {
  const slot = data.investments.findIndex((x) => !named(x));
  if (slot < 0) return null;
  data.investments[slot] = { ...data.investments[slot], name: cleanText(name), type, opening: 0, contributed: 0, contributedThisYear: 0, estimate: 'No', active: 'Yes' };
  return slot;
}

/**
 * Add an income source from the first day of month i. usual + frequency (+ day) make the pay automatic;
 * without them it is typed each month. Returns the slot, or null when all 12 are used.
 */
export function addSource(data, i, { name, tithe, usual = null, frequency = null, day = null, taxable = null, withheld = null, closeDay = null }) {
  const slot = data.sources.findIndex((x) => !named(x));
  if (slot < 0) return null;
  const [y, m] = data.months[i].ym.split('-').map(Number);
  const auto = typeof usual === 'number' && !isBlank(frequency);
  data.sources[slot] = {
    ...data.sources[slot],
    name: cleanText(name), tithe: cleanText(tithe) ?? 'Not Sure',
    usual: auto ? usual : null, frequency: auto ? frequency : null, day: auto ? (isBlank(day) ? null : day) : null,
    from: DATE(y, m, 1), until: null,
    ...(data.hasTax ? { taxable: cleanText(taxable), withheld: cleanText(withheld) } : {}),
    ...(data.hasIncomeLog ? { closeDay: typeof closeDay === 'number' ? closeDay : null } : {}),
  };
  return slot;
}

/**
 * Rename an account, investment or income source. Goals that track an account by name follow it, and so do an
 * income source's deposits on the Income log (they find their source by name).
 */
export function renameSetup(data, table, slot, name) {
  const oldName = data[table][slot].name;
  const old = String(oldName ?? '').trim().toLowerCase();
  data[table][slot] = { ...data[table][slot], name: cleanText(name) };
  if (table === 'sources') {
    if (data.incomeLog) data.incomeLog = data.incomeLog.map((g) => (sameName(g.source, oldName) ? { ...g, source: cleanText(name) } : g));
    return;
  }
  if (!old) return;
  data.goals = data.goals.map((g) => (!isBlank(g.account) && String(g.account).trim().toLowerCase() === old ? { ...g, account: cleanText(name) } : g));
}

/** Close an account or investment in month i: its balance that month is $0, and it is retired (its history stays). */
export function closeAccount(data, i, table, slot) {
  const key = table === 'accounts' ? 'balances' : 'invValues';
  if (data.months[i][key][slot].kind === 'formula') return false; // a formula set in Excel: change it there
  setEntry(data, i, key, slot, 0);
  data[table][slot] = { ...data[table][slot], active: 'No' };
  return true;
}

/** An income source ended in month i: Until = the last day of that month. */
export function endSource(data, i, slot) {
  const [y, m] = data.months[i].ym.split('-').map(Number);
  data.sources[slot] = { ...data.sources[slot], until: DATE(y, m + 1, 0) };
}

// ---------- Changes and export ----------

/** Workbook edits that turn `base` (as imported) into `current`. */
export function workbookEdits(base, current) {
  const { me, gv, gl, su, lg } = differences(base, current);
  return new Map([
    [SHEET.monthEnd, monthEndEdits(me)],
    [SHEET.giving, givingEdits(gv, { tax: current.hasTax })],
    [SHEET.settings, new Map([...goalEdits(gl), ...settingsEdits(su)])],
    ...(current.hasIncomeLog ? [[SHEET.incomeLog, incomeLogEdits(lg)]] : []),
  ]);
}

/**
 * What differs between two copies of the data: Month-End fields (one per field, with its month),
 * Giving rows (one per donation added, changed or removed), goals (one per goal slot changed),
 * accounts, investments and income sources (one per changed cell) and Income log rows (one per deposit
 * added, changed or removed). The Income log and "Statement closes on day" are compared only when both
 * copies come from an FFOS 4.2 workbook, so a 4.1 copy and its 4.2 successor don't differ just by having them.
 */
function differences(base, current) {
  const me = [];
  current.months.forEach((m, i) => {
    const b = base.months[i];
    for (const [key, rows] of SECTIONS) {
      cellsOf(m, key).forEach((cell, slot) => {
        if (sameCell(cell, cellsOf(b, key)[slot])) return;
        me.push({ month: m.ym, row: rows[slot], value: cell.kind === 'typed' ? cell.value : AUTO });
      });
    }
    if (m.note !== b.note) me.push({ month: m.ym, row: MONTH_END_ROWS.note[0], value: m.note });
  });
  const fields = ['date', 'amount', 'recipient', 'paidFrom', 'household', 'note', ...(current.hasTax ? ['deductible'] : [])];
  const before = new Map(base.giving.map((g) => [g.row, g]));
  const after = new Map(current.giving.map((g) => [g.row, g]));
  const gv = [];
  for (const row of new Set([...before.keys(), ...after.keys()])) {
    const a = before.get(row), c = after.get(row);
    if (a && c && fields.every((f) => (a[f] ?? null) === (c[f] ?? null))) continue;
    gv.push(c ?? { row });
  }
  gv.sort((x, y) => x.row - y.row);
  const gl = [];
  current.goals.forEach((g, slot) => {
    const b = base.goals[slot];
    if (!GOAL_FIELDS.every((f) => (g[f] ?? null) === (b?.[f] ?? null))) gl.push({ ...g, slot });
  });
  const bothLog = !!(base.hasIncomeLog && current.hasIncomeLog);
  const su = [];
  for (const [table, fields] of Object.entries(SETUP_FIELDS)) {
    current[table].forEach((x, slot) => {
      for (const field of fields) {
        if (table === 'sources' && !current.hasTax && (field === 'taxable' || field === 'withheld')) continue;
        if (table === 'sources' && field === 'closeDay' && !bothLog) continue;
        if ((x[field] ?? null) !== (base[table][slot]?.[field] ?? null)) su.push({ table, slot, field, value: x[field] ?? null });
      }
    });
  }
  const lg = [];
  if (bothLog) {
    const was = new Map(base.incomeLog.map((g) => [g.row, g]));
    const now = new Map(current.incomeLog.map((g) => [g.row, g]));
    for (const row of new Set([...was.keys(), ...now.keys()])) {
      const a = was.get(row), c = now.get(row);
      if (a && c && LOG_FIELDS.every((f) => (a[f] ?? null) === (c[f] ?? null))) continue;
      lg.push(c ?? { row });
    }
    lg.sort((x, y) => x.row - y.row);
  }
  return { me, gv, gl, su, lg };
}

/**
 * Things done since `base`: each Month-End field typed or cleared, each donation, deposit and goal added, changed or
 * deleted, and each account, investment or income source added, renamed, closed or ended counts 1.
 */
export function changeSummary(base, current) {
  const { me, gv, gl, su, lg } = differences(base, current);
  const setup = new Set(su.map((x) => `${x.table}:${x.slot}`)).size;
  return {
    fields: me.length, gifts: gv.length, goals: gl.length, setup, deposits: lg.length,
    total: me.length + gv.length + gl.length + setup + lg.length,
    months: [...new Set(me.map((x) => x.month))],
  };
}

export const changeCount = (base, current) => changeSummary(base, current).total;

// ---------- Export file name and the older-copy check ----------

// A date and time an earlier export put in the name: "2026-10-17 2.32 PM" (or the older "2026-10-17 1432").
const STAMP_IN_NAME = /\s\d{4}-\d{2}-\d{2} (\d{1,2}\.\d{2} [AP]M|\d{4})$/i;

/**
 * "FFOS.xlsx" or "FFOS 2026-10-01 9.02 AM.xlsx" -> "FFOS 2026-10-18 12.01 AM.xlsx".
 * Local time, 12-hour, with a dot instead of ":" (Windows doesn't allow ":" in file names).
 */
export function exportFileName(name, at = new Date()) {
  const base = String(name || 'FFOS.xlsx').replace(/\.xlsx$/i, '').replace(STAMP_IN_NAME, '') || 'FFOS';
  const p = (n) => String(n).padStart(2, '0');
  const h = at.getHours() % 12 || 12;
  const ampm = at.getHours() < 12 ? 'AM' : 'PM';
  return `${base} ${at.getFullYear()}-${p(at.getMonth() + 1)}-${p(at.getDate())} ${h}.${p(at.getMinutes())} ${ampm}.xlsx`;
}

/** The ± button: "50" -> "-50", "-50" -> "50", "" -> "-" (ready to type), "-" -> "". Text that isn't a number stays as it is. */
export function flipSign(text) {
  const t = String(text ?? '').trim();
  if (t === '') return '-';
  if (t === '-') return '';
  if (parseAmount(t).error) return t;
  if (t.startsWith('-')) return t.slice(1).trim();
  if (/^\(.*\)$/.test(t)) return t.slice(1, -1).trim();
  return `-${t}`;
}

/**
 * Before importing: is the file an older copy than what this phone last exported?
 *   exported    the data as this phone last exported it (null if it never exported)
 *   exportedAt  that export's time (ISO)
 *   incoming    the file being imported; incoming.exportStamp is the stamp inside it (ISO or null)
 * Warns only when the file's stamp is missing or older than the phone's last export AND the file
 * differs from that export. Edits made in Excel after the latest export never warn.
 */
export function olderCopyCheck({ exported, exportedAt }, incoming) {
  if (!exported || !exportedAt) return { warn: false };
  const stamp = incoming.exportStamp ?? null;
  if (stamp && stamp >= exportedAt) return { warn: false, stamp };
  const diff = changeSummary(incoming, exported);
  return { warn: diff.total > 0, stamp, missing: diff.total, months: diff.months, gifts: diff.gifts, goals: diff.goals, setup: diff.setup, deposits: diff.deposits };
}

// ---------- Which month, and what the screen shows ----------

/** Index of the month containing `today` (clamped to the workbook's range). */
export function currentMonthIndex(months, today) {
  const i = months.findIndex((r) => r.MonthStart <= today && today <= r.MonthEnd);
  return i >= 0 ? i : today < months[0].MonthStart ? 0 : months.length - 1;
}

/** The month the workbook's Dashboard says to fill next ("Next: fill <month>"). */
export function nextMonthToFill(out, today) {
  const asOf = out.metrics['As-of date'];
  const start = DATE(YEAR(asOf), MONTH(asOf) + (DAYOF(asOf + 1) === 1 ? 1 : 0), 1);
  const i = out.months.findIndex((r) => r.MonthStart === start);
  const now = currentMonthIndex(out.months, today);
  return i >= 0 && i <= now ? i : now;
}

/**
 * Everything the month screen needs for month i.
 * Each field: {key, slot, label, cell, auto, required, hint}. `auto` is the grey value shown
 * when nothing is typed (null = none).
 */
export function monthView(data, out, i) {
  const r = out.months[i];
  const m = data.months[i];
  const future = r.Future === 1;
  const pre = r.Phase === 'pre';
  const accounts = [];
  data.accounts.forEach((a, k) => {
    if (isBlank(a.name)) return;
    const required = is(a.required, 'Yes') && !is(a.active, 'No');
    const retired = is(a.active, 'No');
    const owed = is(a.type, 'Card') || is(a.type, 'Loan');
    accounts.push({
      key: 'balances', slot: k, label: String(a.name), cell: m.balances[k], required, retired,
      hint: [a.type, owed ? 'the statement\'s new balance' : null, retired ? 'closed' : null].filter(Boolean).join(' · '),
      auto: required || future || pre || m.balances[k].kind !== 'auto' ? null : r[`Val${k}`],
    });
  });
  accounts.sort((x, y) => (y.required - x.required) || (x.retired - y.retired) || (x.slot - y.slot));
  const income = [];
  data.sources.forEach((s, k) => {
    if (isBlank(s.name)) return;
    const auto = r[`Auto${k}`];
    const ended = typeof s.until === 'number' && s.until < r.MonthStart;
    const deposits = data.hasIncomeLog ? depositsIn(data, i, k) : [];
    income.push({
      key: 'income', slot: k, label: String(s.name), cell: m.income[k], ended: typeof s.until === 'number',
      hint: [
        is(s.tithe, 'Yes') ? 'tithe-able' : is(s.tithe, 'Not Sure') ? 'tithe: not sure' : null,
        data.hasTax ? taxHint(s) : null,
        ended ? 'ended' : null,
      ].filter(Boolean).join(' · ') || null,
      auto: m.income[k].kind === 'auto' && auto ? auto : null,
      // Dated deposits (FFOS 4.2): offered for tithe-able sources; any source's deposits in this month are listed.
      deposits,
      depositTotal: deposits.reduce((t, g) => t + N(g.amount), 0),
      canDeposit: !!data.hasIncomeLog && is(s.tithe, 'Yes'),
      closeDay: typeof s.closeDay === 'number' ? s.closeDay : null,
    });
  });
  const investments = [];
  data.investments.forEach((inv, k) => {
    if (isBlank(inv.name)) return;
    const retired = is(inv.active, 'No');
    investments.push({
      key: 'invValues', slot: k, label: String(inv.name), cell: m.invValues[k], retired,
      hint: [inv.type, retired ? 'closed' : null].filter(Boolean).join(' · '),
      auto: future || pre || m.invValues[k].kind !== 'auto' ? null : r[`Val${14 + k}`],
      deposit: { key: 'deposits', slot: k, label: `Moved into ${inv.name}`, cell: m.deposits[k], hint: '+ in / − out', auto: null },
    });
  });
  return {
    ym: m.ym,
    status: r.Status,
    phase: r.Phase,
    accounts: pre ? [] : accounts,
    missing: accounts.filter((f) => f.required && f.cell.kind !== 'typed').length,
    income,
    family: { key: 'family', slot: null, label: 'Family-paid costs', cell: m.family, hint: 'paid for you by family', auto: m.family.kind === 'auto' && r.FamAuto ? r.FamAuto : null },
    oneTime: { key: 'oneTime', slot: null, label: 'One-time costs', cell: m.oneTime, hint: 'part of spending, shown apart', auto: null },
    investments: pre ? [] : investments,
    note: m.note,
    results: {
      income: r.Income, household: r.HHSpend, family: r.Family, trueCost: r.TrueCost,
      given: r.Given, saved: r.Saved, netWorth: r.NetWorth,
    },
  };
}

// ---------- Export reminder ----------

export const REMIND_AFTER_DAYS = 30; // suggest exporting monthly

/**
 * "Last export: N days ago", and whether to remind: there are entries Excel doesn't have yet,
 * and the last export (or the import, if never exported) is a month old.
 * Times are milliseconds; days count calendar days on this phone.
 */
export function exportReminder({ lastExport, importedAt, changes }, now = Date.now()) {
  const day = (ms) => { const d = new Date(ms); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000; };
  const since = (ms) => (ms ? day(now) - day(ms) : null);
  const days = since(lastExport);
  const text = days === null ? 'Not exported yet' : days === 0 ? 'Last export: today' : `Last export: ${days} day${days === 1 ? '' : 's'} ago`;
  const age = since(lastExport ?? importedAt);
  const due = changes > 0 && age !== null && age >= REMIND_AFTER_DAYS;
  return { days, text, due };
}

/** "taxable, withheld" etc. from a source's tax marks (FFOS 3.8); null when unmarked. */
export function taxHint(s) {
  if (is(s.taxable, 'Yes')) return is(s.withheld, 'Yes') ? 'taxable, withheld' : is(s.withheld, 'No') ? 'taxable, not withheld' : 'taxable';
  if (is(s.taxable, 'No')) return 'not taxable';
  if (is(s.taxable, 'Not Sure')) return 'tax: not sure';
  return null;
}

/** Number of typed entries, for the month list. */
export const typedCount = (m) => SECTIONS.reduce((n, [key]) => n + cellsOf(m, key).filter((c) => c.kind === 'typed').length, 0);

export { N };
