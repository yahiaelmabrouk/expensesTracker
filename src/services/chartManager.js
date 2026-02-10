/**
 * Chart Manager — creates and updates Chart.js instances.
 */
import { Chart, registerables } from "chart.js";
Chart.register(...registerables);

const PALETTE = [
  "#0078D4", "#E74856", "#00B294", "#FFB900",
  "#8764B8", "#FF8C00", "#00BCF2", "#E81123",
  "#107C10", "#5C2D91", "#D83B01", "#008272",
];

let pieChart = null;
let lineChart = null;
let barChart = null;

/* ------------------------------------------------------------------ */
/*  Category Pie Chart                                                 */
/* ------------------------------------------------------------------ */
export function renderPieChart(canvasId, categoryData) {
  const ctx = document.getElementById(canvasId);
  if (!ctx) return;

  const labels = Object.keys(categoryData);
  const data = Object.values(categoryData);

  if (pieChart) pieChart.destroy();

  pieChart = new Chart(ctx, {
    type: "doughnut",
    data: {
      labels,
      datasets: [{
        data,
        backgroundColor: PALETTE.slice(0, labels.length),
        borderWidth: 2,
        borderColor: "#fff",
      }],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: "bottom",
          labels: { padding: 12, usePointStyle: true, font: { size: 11 } },
        },
        tooltip: {
          callbacks: {
            label: (tip) => {
              const total = tip.dataset.data.reduce((a, b) => a + b, 0);
              const pct = ((tip.raw / total) * 100).toFixed(1);
              return ` ${tip.label}: $${tip.raw.toFixed(2)} (${pct}%)`;
            },
          },
        },
      },
    },
  });
}

/* ------------------------------------------------------------------ */
/*  Monthly Spending Line Chart                                        */
/* ------------------------------------------------------------------ */
export function renderLineChart(canvasId, monthlyData, formatMonth) {
  const ctx = document.getElementById(canvasId);
  if (!ctx) return;

  const labels = Object.keys(monthlyData).map(formatMonth);
  const data = Object.values(monthlyData);

  if (lineChart) lineChart.destroy();

  lineChart = new Chart(ctx, {
    type: "line",
    data: {
      labels,
      datasets: [{
        label: "Monthly Spending",
        data,
        borderColor: "#0078D4",
        backgroundColor: "rgba(0, 120, 212, 0.1)",
        fill: true,
        tension: 0.3,
        pointRadius: 5,
        pointHoverRadius: 7,
        pointBackgroundColor: "#0078D4",
        borderWidth: 2,
      }],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        y: {
          beginAtZero: true,
          ticks: { callback: (v) => "$" + v },
          grid: { color: "rgba(0,0,0,0.06)" },
        },
        x: {
          grid: { display: false },
        },
      },
      plugins: {
        legend: { display: false },
        tooltip: {
          callbacks: {
            label: (tip) => `$${tip.raw.toFixed(2)}`,
          },
        },
      },
    },
  });
}

/* ------------------------------------------------------------------ */
/*  Payment Method Bar Chart                                           */
/* ------------------------------------------------------------------ */
export function renderBarChart(canvasId, paymentData) {
  const ctx = document.getElementById(canvasId);
  if (!ctx) return;

  const labels = Object.keys(paymentData);
  const data = Object.values(paymentData);

  if (barChart) barChart.destroy();

  barChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels,
      datasets: [{
        label: "Spending",
        data,
        backgroundColor: PALETTE.slice(0, labels.length),
        borderRadius: 6,
        borderSkipped: false,
      }],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        y: {
          beginAtZero: true,
          ticks: { callback: (v) => "$" + v },
          grid: { color: "rgba(0,0,0,0.06)" },
        },
        x: { grid: { display: false } },
      },
      plugins: {
        legend: { display: false },
        tooltip: {
          callbacks: {
            label: (tip) => `$${tip.raw.toFixed(2)}`,
          },
        },
      },
    },
  });
}
