import * as M from './model.js';
import { load, save } from './store.js';
import { buildWorkbook, parseWorkbook } from './excel.js';

let state;
let tab = 'home';
let month = M.monthKey(M.today());
const filter = { q: '', category: '' };

const $ = s => document.querySelector(s);
const view = $('#view');
const sheet = $('#sheet');
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const money = n => new Intl.NumberFormat(state.currency === 'CAD' ? 'en-CA' : 'en-IN',
  { style: 'currency', currency: state.currency, minimumFractionDigits: 0, maximumFractionDigits: 2 }).format(n || 0);
const symbol = () => (state.currency === 'CAD' ? '$' : '₹');
const name = c => c || 'No category';

// Emoji and tint for each category; unknown (user-added) ones get their first letter.
const ICONS = { Groceries: '🛒', Utilities: '💡', 'House Rent': '🏠', 'Domestic Help': '🧹', Fuel: '⛽', Education: '🎓', Medical: '🩺',
  Insurance: '🛡️', 'EMI/Loan': '🏦', SIP: '📈', Shopping: '🛍️', 'Repairs & Maintenance': '🔧', Entertainment: '🎬', 'Dining Out': '🍽️',
  Travel: '🚌', 'Personal Care': '💇', 'Family/Social': '🎁', Taxes: '🧾', Other: '📦' };
function badge(category) {
  const n = name(category);
  const hue = [...n].reduce((h, ch) => (h * 31 + ch.codePointAt(0)) % 360, 7);
  return `<span class="badge" style="--h:${hue}" aria-hidden="true">${ICONS[n] || (/^food/i.test(n) && '🍛') || esc([...n][0].toUpperCase())}</span>`;
}

async function commit() {
  render();
  try { await save(state); } catch { toast('Could not save. Check the phone storage.'); }
}

let toastTimer;
function toast(message, undo) {
  const el = $('#toast');
  el.innerHTML = `<span>${esc(message)}</span>${undo ? '<button type="button">Undo</button>' : ''}`;
  el.hidden = false;
  if (undo) el.querySelector('button').onclick = () => { el.hidden = true; undo(); };
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.hidden = true; }, undo ? 6000 : 3000);
}

/* ---------- screens ---------- */
function entryRow(e) {
  return `<button class="row" data-act="edit" data-id="${esc(e.id)}">
    ${badge(e.category)}<span class="grow"><b>${esc(e.desc || name(e.category))}</b><small>${esc([name(e.category), e.mode].filter(Boolean).join(' · '))}</small></span>
    <b class="num">${money(e.amount)}</b></button>`;
}
const bar = (value, max, over) => `<div class="bar${over ? ' over' : ''}"><i style="width:${max ? Math.min(100, value / max * 100) : 0}%"></i></div>`;

function home() {
  const s = M.summary(state, month);
  const due = M.dueRepeats(state, month);
  const cats = Object.entries(M.byCategory(state, month)).sort((a, b) => b[1] - a[1]);
  const keys = [-5, -4, -3, -2, -1, 0].map(n => M.shiftMonth(month, n));
  const trend = keys.map(k => ({ k, ...M.summary(state, k) }));
  const top = Math.max(1, ...trend.flatMap(t => [t.income, t.spent]));
  const recent = M.expensesIn(state, month).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 4);
  const backupOld = state.expenses.length > 20 && (!state.lastBackup || (Date.now() - Date.parse(state.lastBackup)) > 30 * 864e5);

  return `
  <section class="hero">
    <small>Spent in ${M.monthLabel(month).replace('-', ' ')}</small>
    <div class="big">${money(s.spent)}</div>
    ${s.planned ? `${bar(s.spent, s.planned, s.spent > s.planned)}<small>${s.spent > s.planned ? `${money(s.spent - s.planned)} over` : `${money(s.planned - s.spent)} left of`} the ${money(s.planned)} budget</small>` : ''}
    <div class="stats">
      <div><small>Income</small><b>${s.income ? money(s.income) : '—'}</b></div>
      <div><small>Savings</small><b>${s.income ? money(s.savings) : '—'}</b></div>
      <div><small>Savings rate</small><b>${s.income ? Math.round(s.rate * 100) + '%' : '—'}</b></div>
    </div>
    <button class="ghost" data-act="income">${s.income ? 'Edit income and plan' : '+ Add income and plan'}</button>
  </section>
  ${due.length ? `<section class="card"><h2>Due this month</h2>${due.map(r => `
    <div class="row">
      <button class="grow plain" data-act="dueEdit" data-id="${esc(r.id)}"><b>${esc(r.desc || name(r.category))}</b><small>Day ${r.day} · ${money(r.amount)} · tap to change</small></button>
      <button class="chip" data-act="dueSkip" data-id="${esc(r.id)}">Skip</button>
      <button class="chip on" data-act="dueAdd" data-id="${esc(r.id)}">Add</button>
    </div>`).join('')}</section>` : ''}
  ${backupOld ? '<section class="card warn"><b>Time for a backup</b><p>Your data is only on this phone.</p><button class="btn" data-act="backup">Save backup file</button></section>' : ''}
  <section class="card"><h2>Spending by category</h2>
    ${cats.length ? cats.map(([c, v]) => `<button class="catline" data-act="showCat" data-id="${esc(c)}">${badge(c)}<span>${esc(name(c))}</span><b class="num">${money(v)}</b>${bar(v, cats[0][1])}</button>`).join('') : '<p class="muted">No expenses yet. Tap + to add one.</p>'}
  </section>
  <section class="card"><h2>Last 6 months</h2>
    <div class="trend">${trend.map(t => `<div title="${M.monthLabel(t.k)}: income ${money(t.income)}, spent ${money(t.spent)}">
      <span><i class="in" style="height:${t.income / top * 100}%"></i><i class="out" style="height:${t.spent / top * 100}%"></i></span>
      <small>${M.monthLabel(t.k).slice(0, 3)}</small></div>`).join('')}</div>
    <p class="legend"><i class="in"></i>Income <i class="out"></i>Spent</p>
  </section>
  ${recent.length ? `<section class="card"><h2>Recent</h2>${recent.map(entryRow).join('')}<button class="ghost" data-act="tab" data-id="list">See all</button></section>` : ''}`;
}

function listBody() {
  const q = filter.q.toLowerCase();
  const items = M.expensesIn(state, month)
    .filter(e => (!filter.category || name(e.category) === filter.category)
      && (!q || [e.desc, e.category, e.mode, e.notes, e.sub, e.amount].join(' ').toLowerCase().includes(q)))
    .sort((a, b) => b.date.localeCompare(a.date));
  if (!items.length) return '<p class="muted center">No expenses found.</p>';
  const days = {};
  for (const e of items) (days[e.date] ||= []).push(e);
  return `<p class="muted">${items.length} entries · ${money(M.sum(items, e => e.amount))}</p>` + Object.entries(days).map(([d, es]) => `
    <section class="card"><h3><span>${new Date(d + 'T00:00').toLocaleDateString('en-IN', { weekday: 'short', day: 'numeric', month: 'short' })}</span><span>${money(M.sum(es, e => e.amount))}</span></h3>${es.map(entryRow).join('')}</section>`).join('');
}
function list() {
  const cats = [...new Set(M.expensesIn(state, month).map(e => name(e.category)))].sort();
  if (filter.category && !cats.includes(filter.category)) cats.push(filter.category);
  return `<div class="filters">
    <input id="q" type="search" placeholder="Search" aria-label="Search" value="${esc(filter.q)}">
    <select id="fcat" aria-label="Category"><option value="">All categories</option>${cats.map(c => `<option${c === filter.category ? ' selected' : ''}>${esc(c)}</option>`).join('')}</select>
  </div><div id="listBody">${listBody()}</div>`;
}

function budgets() {
  const totals = M.byCategory(state, month);
  const cats = M.allCategories(state, month).filter(Boolean);
  const planned = M.sum(cats, c => state.budgets[c]);
  return `<section class="card"><h2>Category budgets</h2>
    <p class="muted">${planned ? `Total budget ${money(planned)} per month.` : 'Tap a category to set its monthly budget.'}</p>
    ${cats.map(c => {
      const b = state.budgets[c] || 0, a = totals[c] || 0;
      return `<button class="catline" data-act="budget" data-id="${esc(c)}">${badge(c)}<span>${esc(c)}</span>
        <b class="num">${money(a)}${b ? ` <small>of ${money(b)}</small>` : ''}</b>${b ? bar(a, b, a > b) : ''}
        ${b && a > b ? `<small class="bad">Over by ${money(a - b)}</small>` : ''}</button>`;
    }).join('')}</section>`;
}

function more() {
  return `
  <section class="card"><h2>SIPs <span class="num">${money(M.sum(state.sips, s => s.monthly))}/month</span></h2>
    ${state.sips.map(s => `<button class="row" data-act="sip" data-id="${esc(s.id)}"><span class="grow"><b>${esc(s.name)}</b><small>${money(s.monthly * 12)} a year</small></span><b class="num">${money(s.monthly)}</b></button>`).join('')}
    <button class="ghost" data-act="sip">+ Add SIP</button></section>
  <section class="card"><h2>Savings goals</h2>
    ${state.goals.map(g => `<button class="catline plainline" data-act="goal" data-id="${esc(g.id)}"><span>${esc(g.name)}</span><b class="num">${money(M.goalCurrent(g))} <small>of ${money(g.target)}</small></b>${bar(M.goalCurrent(g), g.target)}</button>`).join('')}
    <button class="ghost" data-act="goal">+ Add goal</button></section>
  <section class="card"><h2>Monthly repeats</h2>
    ${state.repeats.length ? state.repeats.map(r => `<button class="row" data-act="repeat" data-id="${esc(r.id)}"><span class="grow"><b>${esc(r.desc || name(r.category))}</b><small>Day ${r.day} · ${esc(name(r.category))}</small></span><b class="num">${money(r.amount)}</b></button>`).join('') : '<p class="muted">Turn on “Repeats every month” while adding or editing an expense.</p>'}</section>
  <section class="card"><h2>Excel and backup</h2>
    <button class="btn" data-act="export">Download ${M.monthLabel(month)} as Excel</button>
    <label class="btn alt">Import Excel files<input type="file" id="importFile" accept=".xlsx" multiple hidden></label>
    <button class="btn alt" data-act="backup">Save backup file</button>
    <label class="btn alt">Restore from backup<input type="file" id="restoreFile" accept=".json,application/json" hidden></label>
    <p class="muted">${state.lastBackup ? 'Last backup: ' + esc(state.lastBackup) : 'No backup saved yet.'}</p></section>
  <section class="card"><h2>Settings</h2>
    <label>Currency<select id="currency"><option value="INR"${state.currency === 'INR' ? ' selected' : ''}>Rupees (₹)</option><option value="CAD"${state.currency === 'CAD' ? ' selected' : ''}>Canadian dollars (CAD $)</option></select></label>
    <p class="muted">Changes the symbol only. Amounts are not converted.</p>
    <button class="btn alt" data-act="manage" data-id="categories">Edit categories</button>
    <button class="btn alt" data-act="manage" data-id="modes">Edit payment modes</button></section>
  <section class="card"><h2>Help</h2>
    <p><b>Put the app on your home screen.</b><br>Android (Chrome): menu ⋮ → Add to Home screen.<br>iPhone (Safari): Share → Add to Home Screen. Do this before adding data.</p>
    <p><b>Type in Gujarati.</b> Add Gujarati in your phone's keyboard settings, then switch keyboards while typing. <span lang="gu">ગુજરાતીમાં લખી શકાય છે.</span></p></section>`;
}

function render() {
  view.innerHTML = { home, list, budgets, more }[tab]();
  $('#month').textContent = M.monthLabel(month).replace('-', ' ');
  document.querySelectorAll('nav [data-id]').forEach(b => b.setAttribute('aria-current', b.dataset.id === tab));
}

/* ---------- bottom sheet forms ---------- */
function openSheet(title, body, onSubmit, { saveLabel = 'Save', onDelete } = {}) {
  sheet.innerHTML = `<form novalidate>
    <header><h2>${esc(title)}</h2><button type="button" class="chip" data-close>Close</button></header>
    <div class="body">${body}<p class="bad" id="formError" role="alert"></p></div>
    <footer>${onDelete ? '<button type="button" class="btn danger" data-delete>Delete</button>' : ''}${onSubmit ? `<button class="btn">${esc(saveLabel)}</button>` : ''}</footer>
  </form>`;
  const form = sheet.querySelector('form');
  sheet.querySelector('[data-close]').onclick = () => sheet.close();
  if (onDelete) sheet.querySelector('[data-delete]').onclick = () => { sheet.close(); onDelete(); };
  form.onsubmit = ev => {
    ev.preventDefault();
    const error = onSubmit?.(Object.fromEntries(new FormData(form)), form);
    if (error) sheet.querySelector('#formError').textContent = error;
    else sheet.close();
  };
  if (!sheet.open) sheet.showModal();
  return form;
}
const field = (label, key, value = '', attrs = '') => `<label>${label}<input name="${key}" value="${esc(value)}" ${attrs}></label>`;
const amountField = (label, key, value) => field(label, key, value ?? '', 'type="number" inputmode="decimal" step="any" min="0"');
const choices = (key, options, selected) => `<div class="chips">${options.map(o => `<label><input type="radio" name="${key}" value="${esc(o)}"${o === selected ? ' checked' : ''}><span>${esc(o)}</span></label>`).join('')}</div>`;
const withCurrent = (options, v) => (v && !options.includes(v) ? [...options, v] : options);

function removeWithUndo(list, item, label) {
  const i = state[list].indexOf(item);
  state[list].splice(i, 1);
  commit();
  toast(`${label} deleted`, () => { state[list].splice(i, 0, item); commit(); });
}

function expenseForm(existing, preset = {}) {
  const now = M.today();
  const latest = state.expenses[state.expenses.length - 1];
  const e = existing || {
    date: M.monthKey(now) === month ? now : M.dateInMonth(month, 1), amount: '', category: '', desc: '', sub: '', notes: '',
    mode: latest?.mode || state.modes[0], type: 'Routine', essential: 'Yes', recurring: 'No', ...preset,
  };
  const repeat = state.repeats.find(r => r.id === e.repeatId);

  // Most used categories first.
  const uses = {};
  for (const x of state.expenses) uses[x.category] = (uses[x.category] || 0) + 1;
  const cats = withCurrent([...state.categories].sort((a, b) => (uses[b] || 0) - (uses[a] || 0)), e.category);
  const known = new Map(state.expenses.filter(x => x.desc).map(x => [x.desc.trim(), x]));

  const form = openSheet(existing ? 'Edit expense' : 'Add expense', `
    <label class="amount"><span>${symbol()}</span><input name="amount" type="number" inputmode="decimal" step="any" min="0" placeholder="0" aria-label="Amount" value="${esc(e.amount)}"></label>
    ${field('Description', 'desc', e.desc, 'list="descs" autocomplete="off" placeholder="e.g. Vegetables / શાકભાજી"')}
    <datalist id="descs">${[...known.keys()].map(d => `<option value="${esc(d)}">`).join('')}</datalist>
    <fieldset><legend>Category</legend>${choices('category', cats, e.category)}</fieldset>
    ${field('Date', 'date', e.date, 'type="date"')}
    <fieldset><legend>Payment mode</legend>${choices('mode', withCurrent(state.modes, e.mode), e.mode)}</fieldset>
    <fieldset><legend>Expense type</legend>${choices('type', ['Routine', 'Non-Routine'], e.type)}</fieldset>
    <fieldset><legend>Essential?</legend>${choices('essential', ['Yes', 'No'], e.essential)}</fieldset>
    <label class="check"><input type="checkbox" name="repeats"${repeat ? ' checked' : ''}> Repeats every month</label>
    <details${e.sub || e.notes ? ' open' : ''}><summary>More details</summary>
      ${field('Sub-category', 'sub', e.sub)}${field('Notes', 'notes', e.notes)}
      <fieldset><legend>Recurring?</legend>${choices('recurring', ['Yes', 'No'], e.recurring)}</fieldset>
    </details>`,
  d => {
    const amount = Number(d.amount);
    if (!(amount > 0)) return 'Enter an amount.';
    if (!d.category && !existing) return 'Choose a category.';
    if (!d.date) return 'Choose a date.';
    const entry = {
      ...(existing || { id: M.uid(), repeatId: preset.repeatId }), amount, date: d.date, desc: d.desc.trim(),
      category: d.category || '', mode: d.mode || '', type: d.type || '', essential: d.essential || '',
      sub: d.sub.trim(), notes: d.notes.trim(), recurring: d.repeats ? 'Yes' : (d.recurring || ''),
    };
    const template = { desc: entry.desc, category: entry.category, mode: entry.mode, type: entry.type, essential: entry.essential, amount, day: +d.date.slice(8) };
    if (d.repeats) {
      // Correcting an older month must not overwrite the current repeat amount.
      const newer = repeat && state.expenses.some(x => x !== existing && x.repeatId === repeat.id && x.date > entry.date);
      if (repeat) { if (!newer) Object.assign(repeat, template); }
      else {
        entry.repeatId = M.uid();
        state.repeats.push({ id: entry.repeatId, from: M.monthKey(entry.date), ...template });
      }
    } else if (repeat) {
      state.repeats = state.repeats.filter(r => r !== repeat);
      delete entry.repeatId;
    }
    if (existing) state.expenses[state.expenses.indexOf(existing)] = entry;
    else state.expenses.push(entry);
    month = M.monthKey(entry.date);
    commit();
    toast(existing ? 'Saved' : `Added ${money(amount)}`);
  }, { onDelete: existing && (() => removeWithUndo('expenses', existing, 'Expense')) });

  // Picking an earlier description fills in its category and payment mode.
  form.elements.desc.addEventListener('change', ev => {
    const past = known.get(ev.target.value.trim());
    if (!past || existing) return;
    for (const key of ['category', 'mode', 'type', 'essential']) {
      const radio = [...form.querySelectorAll(`input[name="${key}"]`)].find(r => r.value === past[key]);
      if (radio) radio.checked = true;
    }
  });
  if (!existing && !e.amount) form.elements.amount.focus();
}

function incomeForm() {
  const m = state.months[month] || {};
  openSheet(`Plan for ${M.monthLabel(month)}`,
    amountField('Income / available funds', 'income', m.income) + amountField('Planned spending budget', 'planned', m.planned) + amountField('Planned savings', 'plannedSavings', m.plannedSavings),
    d => {
      const next = {};
      for (const [k, v] of Object.entries(d)) if (v !== '') next[k] = Number(v);
      state.months[month] = next;
      commit();
    });
}

function budgetForm(category) {
  openSheet(category, amountField('Monthly budget (leave empty for none)', 'budget', state.budgets[category]), d => {
    if (d.budget === '') delete state.budgets[category];
    else state.budgets[category] = Number(d.budget);
    commit();
  });
}

function sipForm(id) {
  const s = state.sips.find(x => x.id === id);
  openSheet(s ? 'Edit SIP' : 'Add SIP',
    field('SIP / fund name', 'name', s?.name) + amountField('Monthly amount', 'monthly', s?.monthly) + field('Start date', 'start', s?.start, 'type="date"') + amountField('Annual target', 'annualTarget', s?.annualTarget || '') + field('Notes', 'notes', s?.notes),
    d => {
      if (!d.name.trim()) return 'Enter a name.';
      const item = { name: d.name.trim(), monthly: Number(d.monthly), start: d.start, annualTarget: Number(d.annualTarget), notes: d.notes.trim() };
      if (s) Object.assign(s, item); else state.sips.push({ id: M.uid(), ...item });
      commit();
    }, { onDelete: s && (() => removeWithUndo('sips', s, 'SIP')) });
}

function goalForm(id) {
  const g = state.goals.find(x => x.id === id);
  openSheet(g ? 'Edit goal' : 'Add goal',
    field('Goal', 'name', g?.name) + amountField('Target amount', 'target', g?.target) + amountField('Starting amount', 'starting', g?.starting) + amountField('Monthly contribution', 'monthly', g?.monthly) + field('Target date', 'targetDate', g?.targetDate, 'type="date"') +
    (g ? `<p>Saved so far: <b>${money(M.goalCurrent(g))}</b></p>${amountField('Add money to this goal', 'add', '')}` : ''),
    d => {
      if (!d.name.trim()) return 'Enter a name.';
      const item = { name: d.name.trim(), target: Number(d.target), starting: Number(d.starting), monthly: Number(d.monthly), targetDate: d.targetDate, saved: M.sum([g?.saved, d.add]) };
      if (g) Object.assign(g, item); else state.goals.push({ id: M.uid(), ...item });
      commit();
    }, { onDelete: g && (() => removeWithUndo('goals', g, 'Goal')) });
}

function repeatForm(id) {
  const r = state.repeats.find(x => x.id === id);
  openSheet('Monthly repeat',
    field('Description', 'desc', r.desc) + amountField('Amount', 'amount', r.amount) + field('Day of month', 'day', r.day, 'type="number" inputmode="numeric" min="1" max="31"'),
    d => {
      const amount = Number(d.amount), day = Number(d.day);
      if (!(amount > 0) || !(day >= 1 && day <= 31)) return 'Enter an amount and a day from 1 to 31.';
      Object.assign(r, { desc: d.desc.trim(), amount, day: Math.floor(day) });
      commit();
    }, { onDelete: () => removeWithUndo('repeats', r, 'Repeat') });
}

function manageForm(key) {
  const title = key === 'categories' ? 'Categories' : 'Payment modes';
  const draw = () => {
    const form = openSheet(title,
      `${state[key].map((v, i) => `<div class="row"><input data-i="${i}" value="${esc(v)}" aria-label="Name"><button type="button" class="chip" data-remove="${i}">Remove</button></div>`).join('')}
       <div class="row"><input id="newItem" placeholder="Add new" aria-label="Add new"><button type="button" class="chip on" id="addItem">Add</button></div>
       <p class="muted">Renaming updates past entries. Removing keeps them unchanged.</p>`);
    const add = () => {
      const v = form.querySelector('#newItem').value.trim();
      if (!v || state[key].some(x => x.toLowerCase() === v.toLowerCase())) return;
      state[key].push(v); commit(); draw();
    };
    form.querySelector('#addItem').onclick = add;
    form.querySelector('#newItem').onkeydown = ev => { if (ev.key === 'Enter') { ev.preventDefault(); add(); } };
    form.querySelectorAll('[data-i]').forEach(input => {
      input.onchange = () => {
        const from = state[key][input.dataset.i];
        if (M.renameItem(state, key, from, input.value)) commit();
        input.value = state[key][input.dataset.i];
      };
    });
    form.querySelectorAll('[data-remove]').forEach(b => {
      b.onclick = () => {
        const [removed] = state[key].splice(+b.dataset.remove, 1);
        if (key === 'categories') delete state.budgets[removed];
        commit(); draw();
      };
    });
  };
  draw();
}

/* ---------- files ---------- */
let excelLib;
const loadExcel = () => (excelLib ||= new Promise((resolve, reject) => {
  const s = document.createElement('script');
  s.src = 'vendor/exceljs.min.js';
  s.onload = () => resolve(window.ExcelJS);
  s.onerror = () => { excelLib = null; s.remove(); reject(new Error('Could not load the Excel library. Connect to the internet and try again.')); };
  document.head.append(s);
}));

// Two buttons, because phones only allow sharing straight from a tap.
function offerFile(filename, blob) {
  const file = new File([blob], filename, { type: blob.type });
  const canShare = navigator.canShare?.({ files: [file] });
  openSheet('Your file is ready', `<p>${esc(filename)}</p><button type="button" class="btn" id="dl">Download</button>${canShare ? '<button type="button" class="btn alt" id="share">Share (WhatsApp, email…)</button>' : ''}`);
  sheet.querySelector('#dl').onclick = () => {
    const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(blob), download: filename });
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    sheet.close();
    toast('Saved to Downloads');
  };
  const share = sheet.querySelector('#share');
  if (share) share.onclick = () => navigator.share({ files: [file] }).then(() => sheet.close()).catch(() => {});
}

async function exportExcel() {
  try {
    const wb = buildWorkbook(await loadExcel(), state, month);
    const buffer = await wb.xlsx.writeBuffer();
    offerFile(`Household_Budget_${M.monthLabel(month)}.xlsx`, new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  } catch (err) { toast(err.message); }
}

function backup() {
  state.lastBackup = M.today();
  commit();
  offerFile(`budget-backup-${M.today()}.json`, new Blob([JSON.stringify(state)], { type: 'application/json' }));
}

async function importExcel(files) {
  try {
    const ExcelJS = await loadExcel();
    // Parse everything before changing any data. Oldest first, so the newest budgets win.
    const parsed = [];
    for (const file of files) {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(await file.arrayBuffer());
      parsed.push(parseWorkbook(wb));
    }
    const latestDate = d => d.expenses.reduce((m, e) => (e.date > m ? e.date : m), '');
    parsed.sort((a, b) => latestDate(a).localeCompare(latestDate(b)));
    let added = 0, duplicates = 0, skipped = 0, newest = '';
    for (const data of parsed) {
      const r = M.mergeImport(state, data);
      added += r.added; duplicates += r.duplicates; skipped += data.skippedRows;
      if (latestDate(data) > newest) newest = latestDate(data);
    }
    if (newest) month = M.monthKey(newest);
    commit();
    openSheet('Import finished', `<p><b>${added}</b> expenses added.</p>${duplicates ? `<p>${duplicates} were already in the app.</p>` : ''}${skipped ? `<p class="bad">${skipped} rows had no readable date and were left out.</p>` : ''}`);
  } catch (err) { toast('Import failed: ' + err.message); }
}

async function restore(file) {
  try {
    const data = JSON.parse(await file.text());
    if (data.v !== 1 || !Array.isArray(data.expenses)) throw new Error();
    openSheet('Restore backup?', `<p>This replaces everything in the app (${state.expenses.length} expenses) with the backup (${data.expenses.length} expenses).</p>`,
      () => { state = { ...M.newState(), ...data }; commit(); toast('Backup restored'); }, { saveLabel: 'Replace' });
  } catch { toast('That is not a backup file from this app.'); }
}

/* ---------- events ---------- */
const dueEntry = r => ({ date: M.dateInMonth(month, r.day), amount: r.amount, desc: r.desc, category: r.category, mode: r.mode, type: r.type, essential: r.essential, recurring: 'Yes', repeatId: r.id });
const repeatById = id => state.repeats.find(r => r.id === id);

const actions = {
  tab: id => { tab = id; render(); window.scrollTo(0, 0); },
  prev: () => { month = M.shiftMonth(month, -1); render(); },
  next: () => { month = M.shiftMonth(month, 1); render(); },
  add: () => expenseForm(),
  edit: id => expenseForm(state.expenses.find(e => e.id === id)),
  income: incomeForm,
  budget: budgetForm,
  sip: sipForm,
  goal: goalForm,
  repeat: repeatForm,
  manage: manageForm,
  export: exportExcel,
  backup,
  showCat: c => { filter.category = name(c); filter.q = ''; actions.tab('list'); },
  dueAdd: id => {
    const entry = { id: M.uid(), sub: '', notes: '', ...dueEntry(repeatById(id)) };
    state.expenses.push(entry);
    commit();
    toast(`Added ${money(entry.amount)}`, () => { state.expenses = state.expenses.filter(e => e.id !== entry.id); commit(); });
  },
  dueEdit: id => {
    // The form's "Repeats every month" box stays ticked for due items.
    expenseForm(null, dueEntry(repeatById(id)));
  },
  dueSkip: id => {
    const key = month;
    (state.skipped[key] ||= []).push(id);
    commit();
    toast('Skipped for this month', () => { state.skipped[key] = state.skipped[key].filter(x => x !== id); commit(); });
  },
};

document.addEventListener('click', ev => {
  const el = ev.target.closest('[data-act]');
  if (el) actions[el.dataset.act](el.dataset.id);
});
view.addEventListener('input', ev => {
  if (ev.target.id === 'q') { filter.q = ev.target.value; $('#listBody').innerHTML = listBody(); }
});
view.addEventListener('change', ev => {
  const { id, files, value } = ev.target;
  if (id === 'fcat') { filter.category = value; $('#listBody').innerHTML = listBody(); }
  if (id === 'currency') { state.currency = value; commit(); }
  if (id === 'importFile' && files.length) importExcel([...files]);
  if (id === 'restoreFile' && files.length) restore(files[0]);
});

try {
  state = await load();
  render();
  navigator.storage?.persist?.();
} catch {
  view.innerHTML = '<p class="card">This browser cannot save data. Open the link in Chrome or Safari, not in private mode.</p>';
}
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
