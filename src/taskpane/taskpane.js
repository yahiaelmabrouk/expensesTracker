/**
 * Expense Tracker — Task-pane entry point.
 * Reads data from Excel, processes it, and renders the dashboard.
 */
import { addExpenseRow, readExpenses, onSheetChange } from "../services/excelService.js";
import {
  filterExpenses,
  computeKPIs,
  aggregateByCategory,
  aggregateByMonth,
  aggregateByPaymentMethod,
  distinctCategories,
  distinctPaymentMethods,
  checkOverspending,
  getBudgets,
  setBudget,
  loadBudgets,
  formatCurrency,
  formatMonth,
} from "../services/dataProcessor.js";
import { renderPieChart, renderLineChart, renderBarChart } from "../services/chartManager.js";

/* ----- state ---------------------------------------------------- */
let allExpenses = [];
let debounceTimer = null;

/* ----- boot ----------------------------------------------------- */
Office.onReady(async () => {
  loadBudgets();

  // Wire up form toggle
  const formSection = document.getElementById("expenseFormSection");
  document.getElementById("btnToggleForm").onclick = () => {
    const isOpen = formSection.style.display !== "none";
    formSection.style.display = isOpen ? "none" : "block";
    if (!isOpen) setDefaultDate();
  };
  document.getElementById("btnCancelForm").onclick = () => {
    formSection.style.display = "none";
  };

  // Wire up expense form submission
  document.getElementById("expenseForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    await handleAddExpense();
  });

  document.getElementById("btnRefresh").onclick = () => refreshDashboard();

  // Filter change → refresh
  ["filterStartDate", "filterEndDate", "filterCategory", "filterPayment"].forEach((id) => {
    document.getElementById(id).addEventListener("change", () => refreshDashboard());
  });

  // Listen for sheet changes (debounced)
  try {
    await onSheetChange(() => {
      clearTimeout(debounceTimer);
      debounceTimer = setTimeout(() => refreshDashboard(), 800);
    });
  } catch (_) {
    /* event registration may fail in some hosts */
  }

  // Initial load
  await refreshDashboard();
});

/* ----- main refresh --------------------------------------------- */
async function refreshDashboard() {
  try {
    allExpenses = await readExpenses();
  } catch (err) {
    console.error("Error reading expenses:", err);
    allExpenses = [];
  }

  if (!allExpenses.length) {
    showEmptyState();
    return;
  }

  // Populate filter dropdowns (preserve selection)
  populateDropdown("filterCategory", distinctCategories(allExpenses));
  populateDropdown("filterPayment", distinctPaymentMethods(allExpenses));

  // Apply filters
  const filters = {
    startDate: document.getElementById("filterStartDate").value || undefined,
    endDate: document.getElementById("filterEndDate").value || undefined,
    category: document.getElementById("filterCategory").value,
    paymentMethod: document.getElementById("filterPayment").value,
  };

  const filtered = filterExpenses(allExpenses, filters);

  // KPIs
  const kpis = computeKPIs(filtered);
  document.getElementById("kpiTotal").textContent = formatCurrency(kpis.total);
  document.getElementById("kpiCount").textContent = kpis.count;
  document.getElementById("kpiAvg").textContent = formatCurrency(kpis.average);
  document.getElementById("kpiMax").textContent = formatCurrency(kpis.maxSingle);
  document.getElementById("kpiTopCat").textContent = kpis.topCategory;

  // Charts
  renderPieChart("pieChart", aggregateByCategory(filtered));
  renderLineChart("lineChart", aggregateByMonth(filtered), formatMonth);
  renderBarChart("barChart", aggregateByPaymentMethod(filtered));

  // Overspending alerts
  renderAlerts(checkOverspending(filtered));

  // Budgets
  renderBudgets(filtered);

  // Recent transactions table
  renderRecentTable(filtered);
}

/* ----- filters -------------------------------------------------- */
function populateDropdown(id, values) {
  const el = document.getElementById(id);
  const current = el.value;
  const frag = document.createDocumentFragment();

  const allOpt = document.createElement("option");
  allOpt.value = "All";
  allOpt.textContent = "All";
  frag.appendChild(allOpt);

  values.forEach((v) => {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    frag.appendChild(opt);
  });

  el.innerHTML = "";
  el.appendChild(frag);
  el.value = values.includes(current) ? current : "All";
}

/* ----- alerts --------------------------------------------------- */
function renderAlerts(alerts) {
  const section = document.getElementById("alertsSection");
  const list = document.getElementById("alertsList");

  if (!alerts.length) {
    section.style.display = "none";
    return;
  }

  section.style.display = "block";
  list.innerHTML = alerts
    .map(
      (a) => `
    <div class="alert-item">
      <div class="alert-icon">!</div>
      <div class="alert-details">
        <div class="alert-cat">${a.category}</div>
        <div class="alert-msg">Spent ${formatCurrency(a.spent)} of ${formatCurrency(a.limit)} budget</div>
      </div>
      <span class="alert-badge">${a.pct}%</span>
    </div>`
    )
    .join("");
}

/* ----- budgets -------------------------------------------------- */
function renderBudgets(expenses) {
  const catTotals = aggregateByCategory(expenses);
  const budgets = getBudgets();
  const container = document.getElementById("budgetList");

  // Merge categories: budgets + any new categories from data
  const allCats = [...new Set([...Object.keys(budgets), ...Object.keys(catTotals)])].sort();

  container.innerHTML = allCats
    .map((cat) => {
      const spent = catTotals[cat] || 0;
      const limit = budgets[cat] || 0;
      const pct = limit > 0 ? Math.min(Math.round((spent / limit) * 100), 100) : 0;

      let barClass = "budget-bar";
      let pctClass = "budget-pct budget-pct--ok";
      if (limit > 0 && spent > limit) {
        barClass += " budget-bar--danger";
        pctClass = "budget-pct budget-pct--danger";
      } else if (limit > 0 && spent > limit * 0.8) {
        barClass += " budget-bar--warning";
        pctClass = "budget-pct budget-pct--warning";
      }

      return `
      <div class="budget-row">
        <span class="budget-cat">${cat}</span>
        <div class="budget-bar-wrap">
          <div class="${barClass}" style="width:${pct}%"></div>
        </div>
        <span class="${pctClass}">${limit > 0 ? pct + "%" : "—"}</span>
        <input class="budget-input" type="number" min="0" step="10"
               value="${limit || ""}" placeholder="Limit"
               data-category="${cat}" />
      </div>`;
    })
    .join("");

  // Budget input handlers
  container.querySelectorAll(".budget-input").forEach((input) => {
    input.addEventListener("change", (e) => {
      const cat = e.target.dataset.category;
      const val = parseFloat(e.target.value) || 0;
      setBudget(cat, val);
      refreshDashboard();
    });
  });
}

/* ----- recent transactions table -------------------------------- */
function renderRecentTable(expenses) {
  const body = document.getElementById("recentBody");
  const recent = expenses.slice().reverse().slice(0, 20); // latest 20

  if (!recent.length) {
    body.innerHTML = '<tr><td colspan="5" class="empty-state"><p>No transactions found</p></td></tr>';
    return;
  }

  body.innerHTML = recent
    .map(
      (e) => `
    <tr>
      <td>${e.date}</td>
      <td><span class="category-badge">${e.category}</span></td>
      <td>${e.description}</td>
      <td class="amount-cell">${formatCurrency(e.amount)}</td>
      <td>${e.paymentMethod}</td>
    </tr>`
    )
    .join("");
}

/* ----- add expense handler -------------------------------------- */
async function handleAddExpense() {
  const dateEl = document.getElementById("inputDate");
  const categoryEl = document.getElementById("inputCategory");
  const descriptionEl = document.getElementById("inputDescription");
  const amountEl = document.getElementById("inputAmount");
  const paymentEl = document.getElementById("inputPayment");
  const msgEl = document.getElementById("formMessage");

  const expense = {
    date: dateEl.value,
    category: categoryEl.value,
    description: descriptionEl.value.trim(),
    amount: parseFloat(amountEl.value),
    paymentMethod: paymentEl.value,
  };

  if (!expense.date || !expense.category || !expense.description || isNaN(expense.amount) || !expense.paymentMethod) {
    showFormMessage(msgEl, "Please fill in all fields.", "error");
    return;
  }

  try {
    await addExpenseRow(expense);
    showFormMessage(msgEl, "Expense added successfully!", "success");

    // Reset form fields (keep date & payment for quick re-entry)
    categoryEl.value = "";
    descriptionEl.value = "";
    amountEl.value = "";

    await refreshDashboard();
  } catch (err) {
    console.error("Error adding expense:", err);
    showFormMessage(msgEl, "Failed to add expense. Try again.", "error");
  }
}

function showFormMessage(el, text, type) {
  el.textContent = text;
  el.className = "form-message form-message--" + type;
  el.style.display = "block";
  setTimeout(() => { el.style.display = "none"; }, 3000);
}

function setDefaultDate() {
  const dateInput = document.getElementById("inputDate");
  if (!dateInput.value) {
    dateInput.value = new Date().toISOString().slice(0, 10);
  }
}

/* ----- empty state ---------------------------------------------- */
function showEmptyState() {
  document.getElementById("kpiTotal").textContent = "$0.00";
  document.getElementById("kpiCount").textContent = "0";
  document.getElementById("kpiAvg").textContent = "$0.00";
  document.getElementById("kpiMax").textContent = "$0.00";
  document.getElementById("kpiTopCat").textContent = "—";
  document.getElementById("alertsSection").style.display = "none";
  document.getElementById("recentBody").innerHTML =
    '<tr><td colspan="5" class="empty-state"><p>No data yet — click <b>Add Expense</b> to enter your first expense.</p></td></tr>';
}
