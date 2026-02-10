/**
 * Data Processing Layer
 * Aggregates, filters, and computes KPIs from raw expense data.
 */

/* ------------------------------------------------------------------ */
/*  Filtering                                                          */
/* ------------------------------------------------------------------ */
export function filterExpenses(expenses, { startDate, endDate, category, paymentMethod } = {}) {
  return expenses.filter((e) => {
    if (startDate && e.date < startDate) return false;
    if (endDate && e.date > endDate) return false;
    if (category && category !== "All" && e.category !== category) return false;
    if (paymentMethod && paymentMethod !== "All" && e.paymentMethod !== paymentMethod) return false;
    return true;
  });
}

/* ------------------------------------------------------------------ */
/*  KPIs                                                               */
/* ------------------------------------------------------------------ */
export function computeKPIs(expenses) {
  if (!expenses.length) {
    return { total: 0, average: 0, count: 0, maxSingle: 0, topCategory: "—" };
  }

  const total = expenses.reduce((s, e) => s + e.amount, 0);
  const average = total / expenses.length;
  const maxSingle = Math.max(...expenses.map((e) => e.amount));

  // Top category
  const catTotals = aggregateByCategory(expenses);
  const topCategory = Object.entries(catTotals).sort((a, b) => b[1] - a[1])[0][0];

  return { total, average, count: expenses.length, maxSingle, topCategory };
}

/* ------------------------------------------------------------------ */
/*  Aggregations                                                       */
/* ------------------------------------------------------------------ */
export function aggregateByCategory(expenses) {
  const map = {};
  expenses.forEach((e) => {
    map[e.category] = (map[e.category] || 0) + e.amount;
  });
  return map; // { Food: 250, Rent: 400, … }
}

export function aggregateByMonth(expenses) {
  const map = {};
  expenses.forEach((e) => {
    const month = e.date.slice(0, 7); // "2026-02"
    map[month] = (map[month] || 0) + e.amount;
  });

  // Sort chronologically
  const sorted = {};
  Object.keys(map)
    .sort()
    .forEach((k) => (sorted[k] = map[k]));
  return sorted;
}

export function aggregateByPaymentMethod(expenses) {
  const map = {};
  expenses.forEach((e) => {
    map[e.paymentMethod] = (map[e.paymentMethod] || 0) + e.amount;
  });
  return map;
}

export function dailyTotals(expenses) {
  const map = {};
  expenses.forEach((e) => {
    map[e.date] = (map[e.date] || 0) + e.amount;
  });
  const sorted = {};
  Object.keys(map)
    .sort()
    .forEach((k) => (sorted[k] = map[k]));
  return sorted;
}

/* ------------------------------------------------------------------ */
/*  Distinct values (for filter dropdowns)                             */
/* ------------------------------------------------------------------ */
export function distinctCategories(expenses) {
  return [...new Set(expenses.map((e) => e.category))].sort();
}

export function distinctPaymentMethods(expenses) {
  return [...new Set(expenses.map((e) => e.paymentMethod))].sort();
}

/* ------------------------------------------------------------------ */
/*  Budget / overspending alerts                                       */
/* ------------------------------------------------------------------ */

const DEFAULT_BUDGETS = {
  Food: 300,
  Rent: 500,
  Bills: 200,
  Transport: 100,
  Entertainment: 100,
  Shopping: 200,
};

let userBudgets = { ...DEFAULT_BUDGETS };

export function setBudget(category, limit) {
  userBudgets[category] = limit;
  saveBudgets();
}

export function getBudgets() {
  return { ...userBudgets };
}

export function loadBudgets() {
  try {
    const saved = localStorage.getItem("expense_tracker_budgets");
    if (saved) userBudgets = JSON.parse(saved);
  } catch (_) {
    /* ignore */
  }
}

function saveBudgets() {
  try {
    localStorage.setItem("expense_tracker_budgets", JSON.stringify(userBudgets));
  } catch (_) {
    /* ignore */
  }
}

export function checkOverspending(expenses) {
  const catTotals = aggregateByCategory(expenses);
  const alerts = [];

  for (const [cat, limit] of Object.entries(userBudgets)) {
    const spent = catTotals[cat] || 0;
    if (spent > limit) {
      alerts.push({
        category: cat,
        spent,
        limit,
        over: spent - limit,
        pct: Math.round((spent / limit) * 100),
      });
    }
  }

  return alerts.sort((a, b) => b.over - a.over);
}

/* ------------------------------------------------------------------ */
/*  Formatting helpers                                                 */
/* ------------------------------------------------------------------ */
export function formatCurrency(n) {
  return "$" + n.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

export function formatMonth(ym) {
  // "2026-02" → "Feb 2026"
  const [y, m] = ym.split("-");
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  return months[parseInt(m, 10) - 1] + " " + y;
}
