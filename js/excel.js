// Excel import/export. The ExcelJS library is passed in so this runs in the browser and in Node.
import { MONTHS, monthKey, monthLabel, expensesIn, summary, byCategory, allCategories, goalCurrent, sum } from './model.js';

/* ---------- export ---------- */
const asDate = iso => (iso ? new Date(iso + 'T00:00:00Z') : null);
const f = (formula, result) => ({ formula, result });

function table(wb, name, headers, widths) {
  const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = widths.map(width => ({ width }));
  styleHeader(ws.addRow(headers));
  return ws;
}
function styleHeader(row) {
  row.eachCell(c => {
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
    c.alignment = { vertical: 'middle', wrapText: true };
  });
}
const format = (ws, cols, numFmt) => cols.forEach(c => { ws.getColumn(c).numFmt = numFmt; });

export function buildWorkbook(ExcelJS, state, key) {
  const wb = new ExcelJS.Workbook();
  const cur = state.currency === 'CAD' ? 'CAD' : '₹';
  const money = '#,##0.##';
  const label = monthLabel(key);
  const year = key.slice(0, 4);
  const entries = expensesIn(state, key).sort((a, b) => a.date.localeCompare(b.date));
  const last = Math.max(entries.length + 1, 2);
  const totals = byCategory(state, key);
  const cats = allCategories(state, key).filter(Boolean);
  const yearKeys = MONTHS.map((_, i) => `${year}-${String(i + 1).padStart(2, '0')}`);

  const help = wb.addWorksheet('Instructions');
  help.getColumn(1).width = 100;
  [`Household Budget – ${label}`,
    'Created by the Household Budget app. Amounts are in ' + (state.currency === 'CAD' ? 'Canadian dollars.' : 'rupees.'),
    `Expense Register, Category Budget: entries for ${label}.`,
    `Monthly Budget, Dashboard: every month of ${year} held in the app.`,
    'Category budgets, SIPs and savings goals show their values at the time of download.',
  ].forEach(t => help.addRow([t]));
  help.getRow(1).font = { bold: true, size: 14 };

  // Dashboard (values from Monthly Budget and Category Budget)
  const dash = wb.addWorksheet('Dashboard');
  dash.columns = [18, 16, 16, 16, 14, 4, 24, 18].map(width => ({ width }));
  const sums = yearKeys.map(k => summary(state, k));
  const income = sum(sums, s => s.income), spent = sum(sums, s => s.spent), savings = sum(sums, s => s.savings);
  dash.getCell('A1').value = 'HOUSEHOLD FINANCE DASHBOARD';
  dash.getCell('A1').font = { bold: true, size: 16 };
  styleHeader(Object.assign(dash.getRow(4), { values: [`Annual Income (${cur})`, '', `Annual Expenses (${cur})`, '', `Annual Savings (${cur})`, '', 'Savings Rate'] }));
  dash.getCell('A5').value = f("SUM('Monthly Budget'!B2:B13)", income);
  dash.getCell('C5').value = f("SUM('Monthly Budget'!D2:D13)", spent);
  dash.getCell('E5').value = f("SUM('Monthly Budget'!F2:F13)", savings);
  dash.getCell('G5').value = f('IFERROR(E5/A5,0)', income ? savings / income : 0);
  ['A5', 'C5', 'E5'].forEach(a => { dash.getCell(a).numFmt = money; });
  dash.getCell('G5').numFmt = '0.0%';
  dash.getCell('A6').value = `Total Monthly SIP (${cur})`;
  dash.getCell('B6').value = sum(state.sips, s => s.monthly);
  dash.getRow(8).values = ['Month', 'Income', 'Expenses', 'Savings', 'Savings Rate', '', 'Category', `Actual Spend (${cur})`];
  styleHeader(dash.getRow(8));
  yearKeys.forEach((k, i) => {
    const r = i + 9, m = i + 2, s = sums[i];
    ['A', 'B', 'C', 'D', 'E'].forEach((col, j) => {
      const src = ['A', 'B', 'D', 'F', 'G'][j];
      const cell = dash.getCell(col + r);
      cell.value = f(`'Monthly Budget'!${src}${m}`, [monthLabel(k), s.income, s.spent, s.savings, s.rate][j]);
      cell.numFmt = col === 'E' ? '0.0%' : money;
    });
  });
  cats.forEach((c, i) => {
    dash.getCell('G' + (i + 9)).value = c;
    dash.getCell('H' + (i + 9)).value = f(`'Category Budget'!C${i + 2}`, totals[c] || 0);
    dash.getCell('H' + (i + 9)).numFmt = money;
  });

  const reg = table(wb, 'Expense Register',
    ['Date', 'Month', 'Expense Type', 'Category', 'Sub-Category', 'Description', 'Payment Mode', `Amount (${cur})`, 'Essential?', 'Recurring?', 'Notes'],
    [13, 11, 14, 22, 18, 40, 15, 14, 11, 11, 30]);
  entries.forEach((e, i) => {
    const r = i + 2;
    reg.addRow([asDate(e.date), f(`IF(A${r}="","",TEXT(A${r},"mmm-yyyy"))`, label), e.type, e.category, e.sub, e.desc,
      e.mode, e.amount, e.essential, e.recurring, e.notes]);
  });
  format(reg, [1], 'dd-mmm-yyyy');
  format(reg, [8], money);
  reg.autoFilter = `A1:K${last}`;

  const mb = table(wb, 'Monthly Budget',
    ['Month', `Income / Available Funds (${cur})`, `Planned Budget (${cur})`, `Actual Expenses (${cur})`, `Planned Savings (${cur})`, `Actual Savings (${cur})`, 'Savings Rate', `Budget Variance (${cur})`, `Savings Variance (${cur})`],
    [12, 22, 18, 18, 18, 18, 13, 18, 18]);
  yearKeys.forEach((k, i) => {
    const r = i + 2, s = sums[i], m = state.months[k] || {};
    mb.addRow([monthLabel(k), m.income ?? null, m.planned ?? null,
      k === key ? f(`SUMIF('Expense Register'!$B:$B,A${r},'Expense Register'!$H:$H)`, s.spent) : s.spent,
      m.plannedSavings ?? null,
      f(`B${r}-D${r}`, s.savings), f(`IFERROR(F${r}/B${r},0)`, s.rate),
      f(`C${r}-D${r}`, sum([s.planned, -s.spent])), f(`F${r}-E${r}`, sum([s.savings, -s.plannedSavings]))]);
  });
  format(mb, [2, 3, 4, 5, 6, 8, 9], money);
  format(mb, [7], '0.0%');

  const cb = table(wb, 'Category Budget', ['Category', `Monthly Budget (${cur})`, `Actual Spend (${cur})`, `Variance (${cur})`, '% Used'], [26, 20, 18, 16, 10]);
  cats.forEach((c, i) => {
    const r = i + 2, b = state.budgets[c], a = totals[c] || 0;
    cb.addRow([c, b ?? null, f(`SUMIF('Expense Register'!$D:$D,A${r},'Expense Register'!$H:$H)`, a),
      f(`B${r}-C${r}`, sum([b, -a])), f(`IFERROR(C${r}/B${r},0)`, b ? a / b : 0)]);
  });
  format(cb, [2, 3, 4], money);
  format(cb, [5], '0%');

  const goals = table(wb, 'Savings Goals',
    ['Goal', `Target Amount (${cur})`, `Starting Amount (${cur})`, `Monthly Contribution (${cur})`, `Current Amount (${cur})`, 'Progress', 'Target Date', `Remaining (${cur})`],
    [26, 18, 18, 20, 18, 11, 14, 16]);
  state.goals.forEach((g, i) => {
    const r = i + 2, now = goalCurrent(g);
    goals.addRow([g.name, g.target, g.starting, g.monthly, now, f(`IFERROR(E${r}/B${r},0)`, g.target ? now / g.target : 0),
      asDate(g.targetDate), f(`MAX(B${r}-E${r},0)`, Math.max(sum([g.target, -now]), 0))]);
  });
  format(goals, [2, 3, 4, 5, 8], money);
  format(goals, [6], '0%');
  format(goals, [7], 'dd-mmm-yyyy');

  const sips = table(wb, 'SIP Tracker', ['SIP / Fund Name', `Monthly SIP (${cur})`, 'Start Date', `Annual Target (${cur})`, `Annual Planned (${cur})`, 'Status', 'Notes'], [34, 18, 14, 18, 18, 10, 30]);
  state.sips.forEach((s, i) => {
    const r = i + 2;
    sips.addRow([s.name, s.monthly, asDate(s.start), s.annualTarget || null, f(`B${r}*12`, sum([s.monthly * 12])),
      s.monthly > 0 ? 'Active' : 'Review', s.notes]);
  });
  format(sips, [2, 4, 5], money);
  format(sips, [3], 'dd-mmm-yyyy');

  // Dropdowns, so the file can still be edited in Excel like the original.
  const list = formulae => ({ type: 'list', allowBlank: true, formulae: [formulae] });
  for (let r = 2; r <= last; r++) {
    reg.getCell('C' + r).dataValidation = list('"Routine,Non-Routine"');
    reg.getCell('D' + r).dataValidation = list(`'Category Budget'!$A$2:$A$${cats.length + 1}`);
    reg.getCell('I' + r).dataValidation = list('"Yes,No"');
    reg.getCell('J' + r).dataValidation = list('"Yes,No"');
  }
  return wb;
}

/* ---------- import ---------- */
function plain(v) {
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if ('formula' in v || 'sharedFormula' in v) return plain(v.result);
    if (v.richText) return v.richText.map(t => t.text).join('');
    if ('text' in v) return plain(v.text);
    return null; // error cells such as #VALUE!
  }
  return v ?? null;
}
const text = v => (v == null ? '' : String(v).trim());
function number(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(text(v).replace(/[^0-9.-]/g, ''));
  return Number.isFinite(n) ? n : null;
}
function isoDate(v) {
  if (v instanceof Date) return Number.isNaN(+v) ? '' : v.toISOString().slice(0, 10);
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  const s = text(v);
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/); // day first
  return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : '';
}
function monthFrom(v) {
  if (typeof v === 'string') {
    const m = v.trim().match(/^([A-Za-z]{3})[a-z]*[- ](\d{4})$/);
    const i = m ? MONTHS.findIndex(x => x.toLowerCase() === m[1].toLowerCase()) : -1;
    if (i >= 0) return `${m[2]}-${String(i + 1).padStart(2, '0')}`;
  }
  const d = isoDate(v);
  return d ? monthKey(d) : '';
}

// Rows of a sheet as objects keyed by header, ignoring the "(₹)" suffix.
function rows(wb, name) {
  const ws = wb.getWorksheet(name);
  if (!ws) return [];
  const heads = [];
  ws.getRow(1).eachCell((c, i) => { heads[i] = text(plain(c.value)).replace(/\s*\(.*\)$/, ''); });
  const out = [];
  ws.eachRow((row, n) => {
    if (n === 1) return;
    const o = {};
    heads.forEach((h, i) => { if (h) o[h] = plain(row.getCell(i).value); });
    out.push(o);
  });
  return out;
}

export function parseWorkbook(wb) {
  if (!wb.getWorksheet('Expense Register')) throw new Error('This file has no "Expense Register" sheet.');
  const data = { expenses: [], categories: [], months: {}, budgets: {}, sips: [], goals: [], skippedRows: 0 };

  for (const r of rows(wb, 'Expense Register')) {
    const date = isoDate(r.Date), amount = number(r.Amount);
    if (!date || amount == null) {
      if (amount != null) data.skippedRows++;
      continue;
    }
    data.expenses.push({
      date, amount, type: text(r['Expense Type']), category: text(r.Category), sub: text(r['Sub-Category']),
      desc: text(r.Description), mode: text(r['Payment Mode']), essential: text(r['Essential?']),
      recurring: text(r['Recurring?']), notes: text(r.Notes),
    });
  }
  for (const r of rows(wb, 'Monthly Budget')) {
    const key = monthFrom(r.Month);
    if (!key) continue;
    const m = {};
    for (const [field, head] of [['income', 'Income / Available Funds'], ['planned', 'Planned Budget'], ['plannedSavings', 'Planned Savings']]) {
      const n = number(r[head]);
      if (n != null) m[field] = n;
    }
    if (Object.keys(m).length) data.months[key] = m;
  }
  for (const r of rows(wb, 'Category Budget')) {
    const c = text(r.Category);
    if (!c) continue;
    data.categories.push(c);
    const b = number(r['Monthly Budget']);
    if (b != null) data.budgets[c] = b;
  }
  for (const r of rows(wb, 'SIP Tracker')) {
    const name = text(r['SIP / Fund Name']);
    if (name) data.sips.push({ name, monthly: number(r['Monthly SIP']) || 0, start: isoDate(r['Start Date']), annualTarget: number(r['Annual Target']) || 0, notes: text(r.Notes) });
  }
  for (const r of rows(wb, 'Savings Goals')) {
    const name = text(r.Goal);
    if (!name) continue;
    const starting = number(r['Starting Amount']) || 0, current = number(r['Current Amount']);
    data.goals.push({ name, target: number(r['Target Amount']) || 0, starting, monthly: number(r['Monthly Contribution']) || 0, saved: current == null ? 0 : sum([current, -starting]), targetDate: isoDate(r['Target Date']) });
  }
  return data;
}
