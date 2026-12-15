/**
 * Gerenciamento dos gráficos interativos Chart.js (100% offline).
 */

const ChartManager = (() => {
  const instances = {};

  const BRL = new Intl.NumberFormat("pt-BR", {
    style: "currency",
    currency: "BRL",
  });

  const PALETTE = [
    "#38bdf8",
    "#f97316",
    "#a855f7",
    "#22c55e",
    "#f43f5e",
    "#eab308",
    "#06b6d4",
    "#ec4899",
    "#6366f1",
    "#14b8a6",
    "#fb7185",
    "#84cc16",
  ];

  function destroyIfExists(key) {
    if (instances[key]) {
      instances[key].destroy();
      delete instances[key];
    }
  }

  function destroyAll() {
    Object.keys(instances).forEach((key) => destroyIfExists(key));
  }

  function getReusableInstance(canvasId, el) {
    const existing = instances[canvasId];
    if (!existing) return null;
    if (existing.canvas !== el) {
      destroyIfExists(canvasId);
      return null;
    }
    return existing;
  }

  function commonTooltipCurrency(ctx) {
    const val = ctx.parsed && typeof ctx.parsed === "object" ? ctx.parsed.y ?? ctx.parsed.x : ctx.parsed;
    return `${ctx.dataset.label}: ${BRL.format(Number(val || 0))}`;
  }

  function renderIncomeVsExpense(canvasId, monthlySeries) {
    const el = document.getElementById(canvasId);
    if (!el || typeof Chart === "undefined") return;

    const labels = monthlySeries.map((m) => m.mes_abrev);
    const receitas = monthlySeries.map((m) => m.receitas);
    const despesas = monthlySeries.map((m) => m.despesas);
    const saldoFinal = monthlySeries.map((m) => m.saldo_final);

    const existing = getReusableInstance(canvasId, el);
    if (existing) {
      existing.data.labels = labels;
      existing.data.datasets[0].data = receitas;
      existing.data.datasets[1].data = despesas;
      existing.data.datasets[2].data = saldoFinal;
      existing.update();
      return;
    }

    instances[canvasId] = new Chart(el, {
      type: "bar",
      data: {
        labels,
        datasets: [
          {
            label: "Receitas",
            data: receitas,
            backgroundColor: "rgba(34, 197, 94, 0.78)",
            borderRadius: 6,
            order: 2,
          },
          {
            label: "Despesas",
            data: despesas,
            backgroundColor: "rgba(244, 63, 94, 0.78)",
            borderRadius: 6,
            order: 2,
          },
          {
            label: "Saldo Acumulado",
            type: "line",
            data: saldoFinal,
            borderColor: "#38bdf8",
            backgroundColor: "rgba(56, 189, 248, 0.16)",
            borderWidth: 2.5,
            pointRadius: 3.5,
            tension: 0.25,
            fill: false,
            order: 1,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 220 },
        interaction: { mode: "index", intersect: false },
        plugins: {
          legend: { labels: { color: "#cbd5e1", boxWidth: 12 } },
          tooltip: { callbacks: { label: commonTooltipCurrency } },
        },
        scales: {
          x: {
            ticks: { color: "#94a3b8" },
            grid: { color: "rgba(148, 163, 184, 0.08)" },
          },
          y: {
            ticks: {
              color: "#94a3b8",
              callback: (v) => BRL.format(v),
            },
            grid: { color: "rgba(148, 163, 184, 0.1)" },
          },
        },
      },
    });
  }

  function renderCategoriesChart(canvasId, items, categoryColorMap = {}) {
    const el = document.getElementById(canvasId);
    if (!el || typeof Chart === "undefined") return;

    const safeItems = items || [];
    const hasData = safeItems.length > 0;
    const labels = hasData ? safeItems.map((i) => i.categoria) : ["Sem despesas"];
    const values = hasData ? safeItems.map((i) => i.valor) : [1];
    const colors = hasData
      ? safeItems.map((i, idx) => categoryColorMap[i.categoria] || PALETTE[idx % PALETTE.length])
      : ["rgba(148, 163, 184, 0.22)"];

    const labelCallback = (ctx) => {
      const item = safeItems[ctx.dataIndex];
      if (!item) return "";
      return `${item.categoria}: ${BRL.format(item.valor)} (${item.percentual.toFixed(1)}%)`;
    };

    const existing = getReusableInstance(canvasId, el);
    if (existing) {
      existing.data.labels = labels;
      existing.data.datasets[0].data = values;
      existing.data.datasets[0].backgroundColor = colors;
      existing.options.plugins.tooltip.enabled = hasData;
      existing.options.plugins.tooltip.callbacks.label = labelCallback;
      existing.update();
      return;
    }

    instances[canvasId] = new Chart(el, {
      type: "doughnut",
      data: {
        labels,
        datasets: [
          {
            data: values,
            backgroundColor: colors,
            borderColor: "#111c33",
            borderWidth: 2,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 180 },
        cutout: "60%",
        plugins: {
          legend: {
            position: "right",
            labels: { color: "#cbd5e1", boxWidth: 12, font: { size: 11.5 } },
          },
          tooltip: {
            enabled: hasData,
            callbacks: {
              label: labelCallback,
            },
          },
        },
      },
    });
  }

  function renderPaymentsComparison(canvasId, paymentComp) {
    const el = document.getElementById(canvasId);
    if (!el || typeof Chart === "undefined") return;

    const labels = paymentComp.labels || [];
    const values = paymentComp.values || [];
    const colors = labels.map((lbl) => {
      const low = lbl.toLowerCase();
      if (low.includes("bradesco")) return "#ef4444";
      if (low.includes("nubank")) return "#9333ea";
      if (low.includes("pix")) return "#10b981";
      if (low.includes("dinheiro")) return "#f59e0b";
      return "#38bdf8";
    });

    const existing = getReusableInstance(canvasId, el);
    if (existing) {
      existing.data.labels = labels;
      existing.data.datasets[0].data = values;
      existing.data.datasets[0].backgroundColor = colors;
      existing.update();
      return;
    }

    instances[canvasId] = new Chart(el, {
      type: "bar",
      data: {
        labels,
        datasets: [
          {
            label: "Total Gasto",
            data: values,
            backgroundColor: colors,
            borderRadius: 8,
            maxBarThickness: 48,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 220 },
        plugins: {
          legend: { display: false },
          tooltip: { callbacks: { label: commonTooltipCurrency } },
        },
        scales: {
          x: {
            ticks: { color: "#cbd5e1" },
            grid: { display: false },
          },
          y: {
            beginAtZero: true,
            ticks: {
              color: "#94a3b8",
              callback: (v) => BRL.format(v),
            },
            grid: { color: "rgba(148, 163, 184, 0.1)" },
          },
        },
      },
    });
  }

  function renderParetoChart(canvasId, items) {
    const el = document.getElementById(canvasId);
    if (!el || typeof Chart === "undefined") return;

    const labels = items.map((i) => i.categoria);
    const values = items.map((i) => i.valor);
    const accPct = items.map((i) => i.acumulado_pct);
    const barColors = items.map((i) =>
      i.vital_80 ? "rgba(245, 158, 11, 0.85)" : "rgba(56, 189, 248, 0.65)"
    );

    const existing = getReusableInstance(canvasId, el);
    if (existing) {
      existing.data.labels = labels;
      existing.data.datasets[0].data = values;
      existing.data.datasets[0].backgroundColor = barColors;
      existing.data.datasets[1].data = accPct;
      existing.update();
      return;
    }

    instances[canvasId] = new Chart(el, {
      type: "bar",
      data: {
        labels,
        datasets: [
          {
            label: "Despesa (R$)",
            data: values,
            backgroundColor: barColors,
            borderRadius: 6,
            yAxisID: "y",
            order: 2,
          },
          {
            label: "% Acumulado (Pareto)",
            type: "line",
            data: accPct,
            borderColor: "#f43f5e",
            backgroundColor: "#f43f5e",
            borderWidth: 2.5,
            pointRadius: 3.5,
            tension: 0.2,
            yAxisID: "y1",
            order: 1,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 220 },
        interaction: { mode: "index", intersect: false },
        plugins: {
          legend: { labels: { color: "#cbd5e1", boxWidth: 12 } },
          tooltip: {
            callbacks: {
              label: (ctx) => {
                if (ctx.dataset.yAxisID === "y1") {
                  return `% Acumulado: ${Number(ctx.parsed.y || 0).toFixed(1)}%`;
                }
                return `Despesa: ${BRL.format(Number(ctx.parsed.y || 0))}`;
              },
            },
          },
        },
        scales: {
          x: {
            ticks: { color: "#cbd5e1" },
            grid: { display: false },
          },
          y: {
            beginAtZero: true,
            position: "left",
            ticks: {
              color: "#94a3b8",
              callback: (v) => BRL.format(v),
            },
            grid: { color: "rgba(148, 163, 184, 0.1)" },
          },
          y1: {
            beginAtZero: true,
            max: 100,
            position: "right",
            ticks: {
              color: "#fda4af",
              callback: (v) => `${v}%`,
            },
            grid: { drawOnChartArea: false },
          },
        },
      },
    });
  }

  return {
    renderIncomeVsExpense,
    renderCategoriesChart,
    renderPaymentsComparison,
    renderParetoChart,
    destroyAll,
  };
})();
