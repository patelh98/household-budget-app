// Data shape and calculations. No DOM here, so it also runs under Node for tests.
export const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
export const DEFAULT_CATEGORIES = ['Groceries', 'Utilities', 'House Rent', 'Domestic Help', 'Fuel', 'Education', 'Medical',
  'Insurance', 'EMI/Loan', 'SIP', 'Shopping', 'Repairs & Maintenance', 'Entertainment', 'Dining Out', 'Travel',
  'Personal Care', 'Family/Social', 'Taxes', 'Other'];
export const DEFAULT_MODES = ['Cash', 'UPI', 'Credit Card', 'Debit Card', 'Net Banking', 'Auto Debit', 'Cheque', 'Other'];

export const newState = () => ({
  v: 1, currency: 'INR', categories: [...DEFAULT_CATEGORIES], modes: [...DEFAULT_MODES],
  expenses: [], months: {}, budgets: {}, sips: [], goals: [], repeats: [], skipped: {}, lastBackup: '',
});

export const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const pad = n => String(n).padStart(2, '0');
export const today = (d = new Date()) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
export const monthKey = date => date.slice(0, 7);
export const monthLabel = key => `${MONTHS[+key.slice(5, 7) - 1]}-${key.slice(0, 4)}`;
export const shiftMonth = (key, by) => {
  const d = new Date(+key.slice(0, 4), +key.slice(5, 7) - 1 + by, 1);
  return today(d).slice(0, 7);
};
export const dateInMonth = (key, day) => {
  const last = new Date(+key.slice(0, 4), +key.slice(5, 7), 0).getDate();
  return `${key}-${pad(Math.min(Math.max(1, day), last))}`;
};

// Sums in paise/cents so that decimals do not drift.
export const sum = (list, get = x => x) => list.reduce((t, x) => t + Math.round((+get(x) || 0) * 100), 0) / 100;

export const expensesIn = (state, key) => state.expenses.filter(e => monthKey(e.date) === key);

export function summary(state, key) {
  const m = state.months[key] || {};
  const spent = sum(expensesIn(state, key), e => e.amount);
  const income = +m.income || 0;
  const savings = sum([income, -spent]);
  return { income, spent, savings, rate: income ? savings / income : 0, planned: +m.planned || 0, plannedSavings: +m.plannedSavings || 0 };
}

export function byCategory(state, key) {
  const totals = {};
  for (const e of expensesIn(state, key)) totals[e.category] = sum([totals[e.category] || 0, e.amount]);
  return totals;
}

// Configured categories plus any still used by entries (e.g. removed or blank ones).
export function allCategories(state, key) {
  const used = Object.keys(byCategory(state, key)).filter(c => c && !state.categories.includes(c));
  return [...state.categories, ...used];
}

export function dueRepeats(state, key, now = today()) {
  if (key > monthKey(now)) return [];
  const done = new Set(expensesIn(state, key).map(e => e.repeatId).filter(Boolean));
  const skipped = new Set(state.skipped[key] || []);
  return state.repeats
    .filter(r => key >= r.from && !done.has(r.id) && !skipped.has(r.id))
    .sort((a, b) => a.day - b.day);
}

export const goalCurrent = g => sum([g.starting, g.saved]);

export function renameItem(state, list, from, to) {
  to = to.trim();
  if (!to || to === from) return false;
  if (state[list].some(x => x !== from && x.toLowerCase() === to.toLowerCase())) return false;
  const field = list === 'categories' ? 'category' : 'mode';
  state[list] = state[list].map(x => (x === from ? to : x));
  for (const e of [...state.expenses, ...state.repeats]) if (e[field] === from) e[field] = to;
  if (list === 'categories' && from in state.budgets) {
    state.budgets[to] = state.budgets[from];
    delete state.budgets[from];
  }
  return true;
}

const signature = e => [e.date, Math.round(e.amount * 100), e.category, (e.desc || '').trim(), e.mode].join('|');

// Merges parsed Excel data. Importing the same file twice adds nothing.
export function mergeImport(state, data) {
  const have = {};
  for (const e of state.expenses) have[signature(e)] = (have[signature(e)] || 0) + 1;
  let added = 0, duplicates = 0;
  for (const e of data.expenses) {
    const s = signature(e);
    if (have[s] > 0) { have[s]--; duplicates++; continue; }
    state.expenses.push({ ...e, id: uid() });
    added++;
  }
  const addMissing = (list, values) => {
    for (const v of values) if (v && !state[list].some(x => x.toLowerCase() === v.toLowerCase())) state[list].push(v);
  };
  addMissing('categories', [...data.categories, ...data.expenses.map(e => e.category)]);
  addMissing('modes', data.expenses.map(e => e.mode));
  for (const [key, m] of Object.entries(data.months)) state.months[key] = { ...state.months[key], ...m };
  Object.assign(state.budgets, data.budgets);
  for (const list of ['sips', 'goals']) {
    for (const item of data[list]) {
      const old = state[list].find(x => x.name === item.name);
      if (old) Object.assign(old, item); else state[list].push({ ...item, id: uid() });
    }
  }
  return { added, duplicates };
}
