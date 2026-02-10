/**
 * Excel Service — reads, writes, and monitors the Expenses table.
 *
 * Expected sheet columns (row 1 = headers):
 *   A: Date | B: Category | C: Description | D: Amount | E: Payment Method
 */

const HEADERS = ["Date", "Category", "Description", "Amount", "Payment Method"];

/* ------------------------------------------------------------------ */
/*  Ensure header row exists (creates it if sheet is empty)            */
/* ------------------------------------------------------------------ */
export async function ensureHeaders() {
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const headerRange = sheet.getRange("A1:E1");
    headerRange.load("values");

    await context.sync();

    const current = headerRange.values[0].map((h) => String(h).trim());
    const hasHeaders = current[0] === "Date" && current[1] === "Category";

    if (!hasHeaders) {
      headerRange.values = [HEADERS];
      headerRange.format.font.bold = true;
      headerRange.format.font.color = "#FFFFFF";
      headerRange.format.fill.color = "#0078D4";
      headerRange.format.horizontalAlignment = "Center";
      await context.sync();
    }
  });
}

/* ------------------------------------------------------------------ */
/*  Append a single expense row to the sheet                           */
/* ------------------------------------------------------------------ */
export async function addExpenseRow({ date, category, description, amount, paymentMethod }) {
  await ensureHeaders();

  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();
    usedRange.load("rowCount");

    await context.sync();

    const nextRow = usedRange.rowCount + 1;
    const rowRange = sheet.getRange("A" + nextRow + ":E" + nextRow);
    rowRange.values = [[date, category, description, amount, paymentMethod]];

    // Format amount cell as currency
    const amountCell = sheet.getRange("D" + nextRow);
    amountCell.numberFormat = [["$#,##0.00"]];

    // Auto-fit columns
    rowRange.format.autofitColumns();

    await context.sync();
  });
}

/* ------------------------------------------------------------------ */
/*  Read all expense rows from the active sheet                        */
/* ------------------------------------------------------------------ */
export async function readExpenses() {
  let expenses = [];

  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();
    usedRange.load("values, rowCount, columnCount");

    await context.sync();

    if (!usedRange || usedRange.rowCount < 2) return;

    const values = usedRange.values;
    const headers = values[0].map((h) => String(h).trim());
    const dateIdx = headers.indexOf("Date");
    const catIdx = headers.indexOf("Category");
    const descIdx = headers.indexOf("Description");
    const amtIdx = headers.indexOf("Amount");
    const payIdx = headers.indexOf("Payment Method");

    if (dateIdx === -1 || catIdx === -1 || amtIdx === -1) return;

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const amount = parseFloat(row[amtIdx]);
      if (isNaN(amount)) continue;

      expenses.push({
        date: excelDateToString(row[dateIdx]),
        category: String(row[catIdx] || "").trim(),
        description: String(row[descIdx] || "").trim(),
        amount,
        paymentMethod: String(row[payIdx] || "").trim(),
      });
    }
  });

  return expenses;
}

/* ------------------------------------------------------------------ */
/*  Register a worksheet-change listener                               */
/* ------------------------------------------------------------------ */
export async function onSheetChange(callback) {
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.onChanged.add(() => {
      callback();
    });
    await context.sync();
  });
}

/* ------------------------------------------------------------------ */
/*  Helpers                                                            */
/* ------------------------------------------------------------------ */
function excelDateToString(value) {
  if (typeof value === "number") {
    const epoch = new Date(1899, 11, 30);
    const d = new Date(epoch.getTime() + value * 86400000);
    return d.toISOString().slice(0, 10);
  }
  return String(value).trim();
}
