import type {
  BusinessInsight,
  CleanedRow,
  PivotDimension,
  PivotMetric,
} from '../types/workbook';

export function formatCurrency(val: number, decimals = 0): string {
  const abs = Math.abs(val);
  const formatted = abs.toLocaleString('en-US', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
  return val < 0 ? `-$${formatted}` : `$${formatted}`;
}

export function formatCompactCurrency(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 ? '-' : '';
  if (abs >= 1_000_000) return `${sign}$${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}$${(abs / 1_000).toFixed(1)}K`;
  return `${sign}$${abs.toFixed(0)}`;
}

export function formatPercent(val: number, decimals = 1): string {
  return `${(val * 100).toFixed(decimals)}%`;
}

export function formatNumber(val: number): string {
  return val.toLocaleString('en-US');
}

export interface SummaryMetrics {
  orderCount: number;
  totalUnits: number;
  grossSales: number;
  totalDiscount: number;
  netRevenue: number;
  totalCost: number;
  grossProfit: number;
  grossMargin: number;
  avgOrderValue: number;
  medianOrderValue: number;
  maxOrderValue: number;
  minOrderValue: number;
  avgDiscount: number;
  avgShipDays: number;
  onTimeRate: number;
  highDiscountOrders: number;
  atRiskOrders: number;
}

export function computeSummaryMetrics(rows: CleanedRow[]): SummaryMetrics {
  if (!rows.length) {
    return {
      orderCount: 0,
      totalUnits: 0,
      grossSales: 0,
      totalDiscount: 0,
      netRevenue: 0,
      totalCost: 0,
      grossProfit: 0,
      grossMargin: 0,
      avgOrderValue: 0,
      medianOrderValue: 0,
      maxOrderValue: 0,
      minOrderValue: 0,
      avgDiscount: 0,
      avgShipDays: 0,
      onTimeRate: 0,
      highDiscountOrders: 0,
      atRiskOrders: 0,
    };
  }

  let totalUnits = 0;
  let grossSales = 0;
  let totalDiscount = 0;
  let netRevenue = 0;
  let totalCost = 0;
  let grossProfit = 0;
  let discountSum = 0;
  let shipDaysSum = 0;
  let onTimeCount = 0;
  let highDiscountOrders = 0;
  let atRiskOrders = 0;
  const orderRevs: number[] = [];

  for (const r of rows) {
    totalUnits += r.quantity;
    grossSales += r.grossSales;
    totalDiscount += r.discountAmount;
    netRevenue += r.netRevenue;
    totalCost += r.totalCost;
    grossProfit += r.grossProfit;
    discountSum += r.discount;
    shipDaysSum += r.shipDays;
    if (r.shipSla === 'On Time') onTimeCount++;
    if (r.discount >= 0.18) highDiscountOrders++;
    if (r.marginStatus === 'At Risk') atRiskOrders++;
    orderRevs.push(r.netRevenue);
  }

  orderRevs.sort((a, b) => a - b);
  const mid = Math.floor(orderRevs.length / 2);
  const medianOrderValue =
    orderRevs.length % 2 === 0 ? (orderRevs[mid - 1] + orderRevs[mid]) / 2 : orderRevs[mid];

  return {
    orderCount: rows.length,
    totalUnits,
    grossSales,
    totalDiscount,
    netRevenue,
    totalCost,
    grossProfit,
    grossMargin: netRevenue === 0 ? 0 : grossProfit / netRevenue,
    avgOrderValue: netRevenue / rows.length,
    medianOrderValue,
    maxOrderValue: orderRevs[orderRevs.length - 1],
    minOrderValue: orderRevs[0],
    avgDiscount: discountSum / rows.length,
    avgShipDays: shipDaysSum / rows.length,
    onTimeRate: onTimeCount / rows.length,
    highDiscountOrders,
    atRiskOrders,
  };
}

const MONTH_ORDER = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export function computeMonthlyTrend(rows: CleanedRow[]) {
  const buckets = MONTH_ORDER.map((m, idx) => ({
    month: m,
    monthNum: idx + 1,
    revenue: 0,
    profit: 0,
    orders: 0,
    margin: 0,
  }));

  for (const r of rows) {
    const b = buckets[r.monthNum - 1];
    if (!b) continue;
    b.revenue += r.netRevenue;
    b.profit += r.grossProfit;
    b.orders += 1;
  }

  for (const b of buckets) {
    b.margin = b.revenue > 0 ? Number(((b.profit / b.revenue) * 100).toFixed(1)) : 0;
    b.revenue = Math.round(b.revenue);
    b.profit = Math.round(b.profit);
  }

  return buckets;
}

export function computeGroupBreakdown(
  rows: CleanedRow[],
  key: keyof Pick<
    CleanedRow,
    'region' | 'category' | 'segment' | 'channel' | 'salesRep' | 'quarter' | 'orderTier' | 'shippingMode' | 'marginStatus'
  >
) {
  const map = new Map<
    string,
    { name: string; revenue: number; profit: number; orders: number; units: number; discountSum: number; cost: number }
  >();

  for (const r of rows) {
    const k = String(r[key] || '(Blank)');
    let entry = map.get(k);
    if (!entry) {
      entry = { name: k, revenue: 0, profit: 0, orders: 0, units: 0, discountSum: 0, cost: 0 };
      map.set(k, entry);
    }
    entry.revenue += r.netRevenue;
    entry.profit += r.grossProfit;
    entry.orders += 1;
    entry.units += r.quantity;
    entry.discountSum += r.discount;
    entry.cost += r.totalCost;
  }

  return Array.from(map.values())
    .map((e) => ({
      ...e,
      revenue: Math.round(e.revenue),
      profit: Math.round(e.profit),
      margin: e.revenue > 0 ? e.profit / e.revenue : 0,
      avgDiscount: e.orders > 0 ? e.discountSum / e.orders : 0,
      avgOrderValue: e.orders > 0 ? e.revenue / e.orders : 0,
    }))
    .sort((a, b) => b.revenue - a.revenue);
}

export function computeRegionByCategory(rows: CleanedRow[]) {
  const categories = Array.from(new Set(rows.map((r) => r.category))).sort();
  const regions = Array.from(new Set(rows.map((r) => r.region))).sort();
  const data = regions.map((region) => {
    const out: Record<string, string | number> = { region };
    for (const cat of categories) {
      out[cat] = Math.round(
        rows
          .filter((r) => r.region === region && r.category === cat)
          .reduce((acc, r) => acc + r.netRevenue, 0)
      );
    }
    return out;
  });
  return { data, categories };
}

export interface PivotResult {
  rowLabels: string[];
  colLabels: string[];
  matrix: Record<string, Record<string, number>>;
  rowTotals: Record<string, number>;
  colTotals: Record<string, number>;
  grandTotal: number;
  maxCell: number;
  minCell: number;
}

function getMetricValue(rows: CleanedRow[], metric: PivotMetric): number {
  if (!rows.length) return 0;
  switch (metric) {
    case 'netRevenue':
      return rows.reduce((a, r) => a + r.netRevenue, 0);
    case 'grossProfit':
      return rows.reduce((a, r) => a + r.grossProfit, 0);
    case 'quantity':
      return rows.reduce((a, r) => a + r.quantity, 0);
    case 'orderCount':
      return rows.length;
    case 'avgOrderValue':
      return rows.reduce((a, r) => a + r.netRevenue, 0) / rows.length;
    case 'profitMargin': {
      const rev = rows.reduce((a, r) => a + r.netRevenue, 0);
      const prof = rows.reduce((a, r) => a + r.grossProfit, 0);
      return rev === 0 ? 0 : prof / rev;
    }
  }
}

export function sortDimensionLabels(labels: string[], dim: PivotDimension): string[] {
  if (dim === 'monthName') {
    return [...labels].sort((a, b) => MONTH_ORDER.indexOf(a) - MONTH_ORDER.indexOf(b));
  }
  if (dim === 'quarter') {
    return [...labels].sort();
  }
  if (dim === 'orderTier') {
    const ord = ['Enterprise', 'Mid-Market', 'SMB'];
    return [...labels].sort((a, b) => ord.indexOf(a) - ord.indexOf(b));
  }
  if (dim === 'marginStatus') {
    const ord = ['Strong', 'Healthy', 'At Risk'];
    return [...labels].sort((a, b) => ord.indexOf(a) - ord.indexOf(b));
  }
  return [...labels].sort();
}

export function buildPivotTable(
  rows: CleanedRow[],
  rowDim: PivotDimension,
  colDim: PivotDimension | 'none',
  metric: PivotMetric
): PivotResult {
  const rawRowLabels = Array.from(new Set(rows.map((r) => String(r[rowDim] || '(Blank)'))));
  const rowLabels = sortDimensionLabels(rawRowLabels, rowDim);
  const colLabels =
    colDim === 'none'
      ? ['Total']
      : sortDimensionLabels(
          Array.from(new Set(rows.map((r) => String(r[colDim] || '(Blank)')))),
          colDim
        );

  const matrix: Record<string, Record<string, number>> = {};
  const rowTotals: Record<string, number> = {};
  const colTotals: Record<string, number> = {};

  let maxCell = -Infinity;
  let minCell = Infinity;

  for (const rl of rowLabels) {
    matrix[rl] = {};
    const rSubset = rows.filter((r) => String(r[rowDim] || '(Blank)') === rl);
    rowTotals[rl] = getMetricValue(rSubset, metric);

    for (const cl of colLabels) {
      const cellRows =
        colDim === 'none'
          ? rSubset
          : rSubset.filter((r) => String(r[colDim] || '(Blank)') === cl);
      const val = getMetricValue(cellRows, metric);
      matrix[rl][cl] = val;
      if (cellRows.length > 0) {
        if (val > maxCell) maxCell = val;
        if (val < minCell) minCell = val;
      }
    }
  }

  for (const cl of colLabels) {
    const cSubset =
      colDim === 'none'
        ? rows
        : rows.filter((r) => String(r[colDim] || '(Blank)') === cl);
    colTotals[cl] = getMetricValue(cSubset, metric);
  }

  const grandTotal = getMetricValue(rows, metric);
  if (maxCell === -Infinity) maxCell = 0;
  if (minCell === Infinity) minCell = 0;

  return { rowLabels, colLabels, matrix, rowTotals, colTotals, grandTotal, maxCell, minCell };
}

export function generateBusinessInsights(
  rows: CleanedRow[],
  metrics: SummaryMetrics,
  totalDetectedIssues: number,
  removedDuplicates: number
): BusinessInsight[] {
  if (!rows.length) return [];

  const byRegion = computeGroupBreakdown(rows, 'region');
  const byCat = computeGroupBreakdown(rows, 'category');
  const byChannel = computeGroupBreakdown(rows, 'channel');
  const byRep = computeGroupBreakdown(rows, 'salesRep');
  const byQuarter = computeGroupBreakdown(rows, 'quarter');
  const bySegment = computeGroupBreakdown(rows, 'segment');

  const topRegion = byRegion[0];
  const lowMarginRegion = [...byRegion].sort((a, b) => a.margin - b.margin)[0];
  const topCat = byCat[0];
  const bestMarginCat = [...byCat].sort((a, b) => b.margin - a.margin)[0];
  const topQuarter = [...byQuarter].sort((a, b) => b.revenue - a.revenue)[0];
  const lowQuarter = [...byQuarter].sort((a, b) => a.revenue - b.revenue)[0];
  const topChannel = byChannel[0];
  const topTwoReps = byRep.slice(0, 2);
  const topTwoShare =
    metrics.netRevenue > 0
      ? topTwoReps.reduce((acc, r) => acc + r.revenue, 0) / metrics.netRevenue
      : 0;

  const highDiscRows = rows.filter((r) => r.discount >= 0.18);
  const lowDiscRows = rows.filter((r) => r.discount < 0.18);
  const highDiscMargin = (() => {
    const rev = highDiscRows.reduce((a, r) => a + r.netRevenue, 0);
    const prof = highDiscRows.reduce((a, r) => a + r.grossProfit, 0);
    return rev > 0 ? prof / rev : 0;
  })();
  const lowDiscMargin = (() => {
    const rev = lowDiscRows.reduce((a, r) => a + r.netRevenue, 0);
    const prof = lowDiscRows.reduce((a, r) => a + r.grossProfit, 0);
    return rev > 0 ? prof / rev : 0;
  })();
  const marginGap = Math.max(0, lowDiscMargin - highDiscMargin);
  const recoverableProfit = highDiscRows.reduce((a, r) => a + r.grossSales * Math.max(0, r.discount - 0.12), 0);

  const insights: BusinessInsight[] = [];

  if (topRegion) {
    const share = metrics.netRevenue > 0 ? topRegion.revenue / metrics.netRevenue : 0;
    insights.push({
      id: 'top-region',
      category: 'Revenue',
      title: `${topRegion.name} Region Drives Core Revenue Concentration`,
      metric: `${formatCompactCurrency(topRegion.revenue)} (${formatPercent(share)} share)`,
      detail: `${topRegion.name} leads all territories across ${topRegion.orders} transactions at ${formatPercent(topRegion.margin)} gross margin, outperforming the lowest territory (${lowMarginRegion.name}: ${formatPercent(lowMarginRegion.margin)} margin).`,
      recommendation: `Replicate ${topRegion.name}'s product mix and deal structuring playbooks across lower-margin territories while expanding enterprise coverage in ${byRegion[byRegion.length - 1]?.name || 'under-indexed regions'}.`,
      impact: `Potential +${formatCompactCurrency(topRegion.revenue * 0.08)} annual revenue uplift`,
      priority: 'High',
    });
  }

  if (highDiscRows.length > 0) {
    insights.push({
      id: 'discount-erosion',
      category: 'Pricing',
      title: 'Deep Discounting (>=18%) Erodes Gross Margin Significantly',
      metric: `${formatPercent(highDiscMargin)} vs ${formatPercent(lowDiscMargin)} margin`,
      detail: `${highDiscRows.length} orders received discounts of 18% or higher, depressing gross margin by ${(marginGap * 100).toFixed(1)} percentage points relative to disciplined deals (<18% discount). Total discounts surrendered reached ${formatCompactCurrency(metrics.totalDiscount)}.`,
      recommendation: 'Introduce an automated approval threshold in Excel/CRM for discounts above 15% and shift reps toward bundle incentives or multi-year volume tiers.',
      impact: `Recover up to ${formatCompactCurrency(recoverableProfit)} in margin`,
      priority: 'High',
    });
  }

  if (topCat && bestMarginCat) {
    insights.push({
      id: 'category-mix',
      category: 'Profitability',
      title: `${bestMarginCat.name} Yields Peak Margin Efficiency`,
      metric: `${formatPercent(bestMarginCat.margin)} gross margin`,
      detail: `${topCat.name} generates the highest top-line revenue (${formatCompactCurrency(topCat.revenue)}, ${topCat.units.toLocaleString()} units), while ${bestMarginCat.name} delivers ${formatCompactCurrency(bestMarginCat.profit)} in profit at ${formatPercent(bestMarginCat.margin)} margin.`,
      recommendation: `Pair high-volume ${topCat.name} orders with cross-sell bundles featuring ${bestMarginCat.name} items to raise blended gross margin above ${formatPercent(Math.min(0.45, metrics.grossMargin + 0.025))}.`,
      impact: '+2.0–2.5 pts blended margin target',
      priority: 'High',
    });
  }

  if (topQuarter && lowQuarter && topQuarter.name !== lowQuarter.name) {
    const uplift = lowQuarter.revenue > 0 ? (topQuarter.revenue - lowQuarter.revenue) / lowQuarter.revenue : 0;
    insights.push({
      id: 'seasonality',
      category: 'Portfolio',
      title: `Marked Seasonality: ${topQuarter.name} Outpaces ${lowQuarter.name}`,
      metric: `+${formatPercent(uplift, 0)} peak-to-trough swing`,
      detail: `${topQuarter.name} recorded ${formatCompactCurrency(topQuarter.revenue)} across ${topQuarter.orders} orders, compared with ${lowQuarter.name} at ${formatCompactCurrency(lowQuarter.revenue)}. Inventory, staffing, and cash flow planning should anticipate this swing.`,
      recommendation: `Front-load outbound campaigns and early-bird renewal offers during ${lowQuarter.name} to smooth quarterly booking velocity and avoid ${topQuarter.name} fulfillment bottlenecks.`,
      impact: 'Smoother cash conversion & fewer SLA delays',
      priority: 'Medium',
    });
  }

  insights.push({
    id: 'operations-sla',
    category: 'Operations',
    title: 'Fulfillment SLA & Channel Performance Balance',
    metric: `${formatPercent(metrics.onTimeRate)} on-time · ${metrics.avgShipDays.toFixed(1)}d avg`,
    detail: `${topChannel?.name || 'Primary channel'} leads sales volume (${formatCompactCurrency(topChannel?.revenue || 0)}). Top 2 sales reps (${topTwoReps.map((r) => r.name).join(' & ')}) account for ${formatPercent(topTwoShare)} of total net revenue. ${bySegment[0]?.name || 'Top segment'} is the largest customer segment.`,
    recommendation: 'Reduce concentration risk by documenting top-rep discovery scripts and monitoring delayed freight shipments exceeding mode SLA targets.',
    impact: 'Target >=95% on-time fulfillment across all modes',
    priority: 'Medium',
  });

  insights.push({
    id: 'data-hygiene',
    category: 'Data Quality',
    title: 'Data Cleaning Removed Reporting Bias Before Analysis',
    metric: `${totalDetectedIssues} defects flagged · ${removedDuplicates} duplicates`,
    detail: `Standardizing whitespace, letter casing, currency-formatted strings, date conventions, missing values, and duplicate IDs prevented double-counted revenue and ensured SUMIFS/COUNTIFS and PivotTable buckets match accurately.`,
    recommendation: 'Embed Excel Data Validation dropdown lists and ISO date formatting rules into source entry templates before downstream workbook ingestion.',
    impact: '100% formula integrity across all 5 workbook sheets',
    priority: 'Medium',
  });

  return insights;
}
