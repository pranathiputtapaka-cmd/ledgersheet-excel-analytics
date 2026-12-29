import { useMemo, useState } from 'react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Legend,
  Line,
  LineChart,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import { X } from 'lucide-react';
import type { CleanedRow, PivotDimension, PivotMetric } from '../types/workbook';
import {
  buildPivotTable,
  formatCompactCurrency,
  formatCurrency,
  formatNumber,
  formatPercent,
} from '../utils/analyticsEngine';

interface PivotViewProps {
  rows: CleanedRow[];
}

const DIMENSIONS: Array<{ value: PivotDimension; label: string }> = [
  { value: 'region', label: 'Region' },
  { value: 'category', label: 'Category' },
  { value: 'subCategory', label: 'Sub-Category' },
  { value: 'segment', label: 'Segment' },
  { value: 'channel', label: 'Channel' },
  { value: 'salesRep', label: 'Sales Rep' },
  { value: 'quarter', label: 'Quarter' },
  { value: 'monthName', label: 'Month' },
  { value: 'orderTier', label: 'Order Tier' },
  { value: 'marginStatus', label: 'Margin Status' },
  { value: 'shippingMode', label: 'Shipping Mode' },
];

const METRICS: Array<{ value: PivotMetric; label: string }> = [
  { value: 'netRevenue', label: 'Sum of Net Revenue' },
  { value: 'grossProfit', label: 'Sum of Gross Profit' },
  { value: 'quantity', label: 'Sum of Units' },
  { value: 'orderCount', label: 'Count of Orders' },
  { value: 'avgOrderValue', label: 'Average Order Value' },
  { value: 'profitMargin', label: 'Gross Margin %' },
];

const SERIES_COLORS = ['#166534', '#0F766E', '#334155', '#D97706', '#64748B', '#0284C7', '#4D7C0F'];

function formatMetricVal(val: number, metric: PivotMetric, compact = false): string {
  switch (metric) {
    case 'netRevenue':
    case 'grossProfit':
    case 'avgOrderValue':
      return compact ? formatCompactCurrency(val) : formatCurrency(val, 0);
    case 'profitMargin':
      return formatPercent(val);
    case 'quantity':
    case 'orderCount':
      return formatNumber(Math.round(val));
  }
}

export function PivotView({ rows }: PivotViewProps) {
  const [rowDim, setRowDim] = useState<PivotDimension>('region');
  const [colDim, setColDim] = useState<PivotDimension | 'none'>('category');
  const [metric, setMetric] = useState<PivotMetric>('netRevenue');
  const [quarterSlicer, setQuarterSlicer] = useState<string>('All');
  const [chartType, setChartType] = useState<'bar' | 'stacked' | 'line' | 'pie'>('bar');
  const [showHeatmap, setShowHeatmap] = useState(true);
  const [drilldown, setDrilldown] = useState<{ rowVal: string; colVal: string } | null>(null);

  const slicedRows = useMemo(() => {
    if (quarterSlicer === 'All') return rows;
    return rows.filter((r) => r.quarter === quarterSlicer);
  }, [rows, quarterSlicer]);

  const pivot = useMemo(
    () => buildPivotTable(slicedRows, rowDim, colDim, metric),
    [slicedRows, rowDim, colDim, metric]
  );

  const chartData = useMemo(() => {
    return pivot.rowLabels.map((rl) => {
      const point: Record<string, string | number> = { name: rl };
      if (colDim === 'none') {
        const raw = pivot.rowTotals[rl] || 0;
        point['Total'] = metric === 'profitMargin' ? Number((raw * 100).toFixed(1)) : Math.round(raw);
      } else {
        for (const cl of pivot.colLabels) {
          const raw = pivot.matrix[rl][cl] || 0;
          point[cl] = metric === 'profitMargin' ? Number((raw * 100).toFixed(1)) : Math.round(raw);
        }
      }
      return point;
    });
  }, [pivot, colDim, metric]);

  const pieData = useMemo(() => {
    return pivot.rowLabels.map((rl) => ({
      name: rl,
      value: Math.max(0, Math.round(pivot.rowTotals[rl] || 0)),
    }));
  }, [pivot]);

  const drillRows = useMemo(() => {
    if (!drilldown) return [];
    return slicedRows.filter((r) => {
      if (String(r[rowDim] || '(Blank)') !== drilldown.rowVal) return false;
      if (colDim !== 'none' && drilldown.colVal !== 'Total') {
        if (String(r[colDim] || '(Blank)') !== drilldown.colVal) return false;
      }
      return true;
    });
  }, [slicedRows, drilldown, rowDim, colDim]);

  const rowLabel = DIMENSIONS.find((d) => d.value === rowDim)?.label || rowDim;
  const colLabel = colDim === 'none' ? 'None' : DIMENSIONS.find((d) => d.value === colDim)?.label || colDim;
  const metricLabel = METRICS.find((m) => m.value === metric)?.label || metric;

  const getHeatStyle = (val: number): string => {
    if (!showHeatmap || pivot.maxCell <= 0 || val <= 0) return '';
    const ratio = val / pivot.maxCell;
    if (ratio >= 0.75) return 'bg-[#DCFCE7] text-[#14532D] font-semibold';
    if (ratio >= 0.45) return 'bg-[#F0FDF4] text-[#166534]';
    if (ratio >= 0.2) return 'bg-[#F9FAFB] text-[#1F2937]';
    return 'text-[#4B5563]';
  };

  const applyPreset = (r: PivotDimension, c: PivotDimension | 'none', m: PivotMetric, ct: 'bar' | 'stacked' | 'line' | 'pie') => {
    setRowDim(r);
    setColDim(c);
    setMetric(m);
    setChartType(ct);
    setDrilldown(null);
  };

  return (
    <div className="space-y-6">
      {/* Header + Quick Presets */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg px-6 py-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div>
            <h1 className="text-xl font-semibold tracking-tight text-[#111827]">
              PivotTable & PivotChart Studio
            </h1>
            <p className="text-sm text-[#4B5563] mt-1">
              Cross-tabulate any row, column, and value field. Click any cell in the PivotTable to drill down into the underlying orders.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="text-xs text-[#6B7280] mr-1">Presets:</span>
            <PresetBtn label="Region × Category" onClick={() => applyPreset('region', 'category', 'netRevenue', 'stacked')} />
            <PresetBtn label="Quarter × Channel" onClick={() => applyPreset('quarter', 'channel', 'orderCount', 'bar')} />
            <PresetBtn label="Rep Margin" onClick={() => applyPreset('salesRep', 'none', 'profitMargin', 'bar')} />
            <PresetBtn label="Monthly Trend" onClick={() => applyPreset('monthName', 'segment', 'netRevenue', 'line')} />
          </div>
        </div>

        {/* Pivot Field Controls + Slicer */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 pt-4 border-t border-[#F3F4F6]">
          <div>
            <label className="block text-xs font-medium text-[#4B5563] mb-1">Rows Field</label>
            <select
              value={rowDim}
              onChange={(e) => { setRowDim(e.target.value as PivotDimension); setDrilldown(null); }}
              className="w-full text-xs border border-[#D1D5DB] rounded-md px-2.5 py-2 bg-white text-[#111827]"
            >
              {DIMENSIONS.map((d) => <option key={d.value} value={d.value}>{d.label}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-xs font-medium text-[#4B5563] mb-1">Columns Field</label>
            <select
              value={colDim}
              onChange={(e) => { setColDim(e.target.value as PivotDimension | 'none'); setDrilldown(null); }}
              className="w-full text-xs border border-[#D1D5DB] rounded-md px-2.5 py-2 bg-white text-[#111827]"
            >
              <option value="none">(None — Single Total)</option>
              {DIMENSIONS.map((d) => <option key={d.value} value={d.value}>{d.label}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-xs font-medium text-[#4B5563] mb-1">Values Metric</label>
            <select
              value={metric}
              onChange={(e) => setMetric(e.target.value as PivotMetric)}
              className="w-full text-xs border border-[#D1D5DB] rounded-md px-2.5 py-2 bg-white text-[#111827]"
            >
              {METRICS.map((m) => <option key={m.value} value={m.value}>{m.label}</option>)}
            </select>
          </div>
          <div>
            <label className="block text-xs font-medium text-[#4B5563] mb-1">Quarter Slicer</label>
            <div className="flex items-center gap-1 bg-[#F3F4F6] p-1 rounded-md">
              {['All', 'Q1', 'Q2', 'Q3', 'Q4'].map((q) => (
                <button
                  key={q}
                  type="button"
                  onClick={() => { setQuarterSlicer(q); setDrilldown(null); }}
                  className={`flex-1 py-1 text-xs font-medium rounded-[4px] transition-colors cursor-pointer ${
                    quarterSlicer === q
                      ? 'bg-white text-[#111827] shadow-xs'
                      : 'text-[#4B5563] hover:text-[#111827]'
                  }`}
                >
                  {q}
                </button>
              ))}
            </div>
          </div>
          <div className="flex flex-col justify-end">
            <label className="inline-flex items-center gap-2 text-xs text-[#374151] py-2 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={showHeatmap}
                onChange={(e) => setShowHeatmap(e.target.checked)}
                className="accent-[#166534] w-3.5 h-3.5 rounded"
              />
              Conditional color scale
            </label>
          </div>
        </div>
      </div>

      {/* PivotTable Matrix */}
      <section className="bg-white border border-[#E5E7EB] rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-[#E5E7EB] flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-sm font-semibold text-[#111827]">
              PivotTable: {metricLabel} by {rowLabel}{colDim !== 'none' ? ` × ${colLabel}` : ''}
            </h2>
            <p className="text-xs text-[#6B7280] mt-0.5 tabular-nums">
              {slicedRows.length} orders included {quarterSlicer !== 'All' ? `(${quarterSlicer} slicer active)` : ''} · Grand Total: <span className="font-mono font-semibold text-[#111827]">{formatMetricVal(pivot.grandTotal, metric)}</span>
            </p>
          </div>
          <code className="text-[11px] font-mono text-[#166534] bg-[#F0FDF4] border border-[#BBF7D0] px-2.5 py-1 rounded">
            {metric === 'orderCount'
              ? `=COUNTIFS(${rowLabel},$A4${colDim !== 'none' ? `,${colLabel},B$3` : ''})`
              : `=SUMIFS(Metric,${rowLabel},$A4${colDim !== 'none' ? `,${colLabel},B$3` : ''})`}
          </code>
        </div>
        <div className="overflow-x-auto grid-scroll">
          <table className="w-full text-xs border-collapse">
            <thead className="bg-[#F9FAFB] border-b border-[#E5E7EB] text-[#374151]">
              <tr>
                <th className="text-left px-5 py-2.5 font-semibold border-r border-[#E5E7EB]">{rowLabel}</th>
                {pivot.colLabels.map((cl) => (
                  <th key={cl} className="text-right px-4 py-2.5 font-medium border-r border-[#F3F4F6] whitespace-nowrap">
                    {cl}
                  </th>
                ))}
                {colDim !== 'none' && (
                  <th className="text-right px-5 py-2.5 font-semibold bg-[#F3F4F6]/80 text-[#111827] whitespace-nowrap">
                    Grand Total
                  </th>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-[#F3F4F6]">
              {pivot.rowLabels.map((rl) => (
                <tr key={rl} className="h-10 hover:bg-[#F9FAFB]/70">
                  <td className="px-5 py-2 font-medium text-[#111827] border-r border-[#E5E7EB] whitespace-nowrap">
                    {rl}
                  </td>
                  {pivot.colLabels.map((cl) => {
                    const val = pivot.matrix[rl][cl] || 0;
                    const isSelected = drilldown?.rowVal === rl && drilldown?.colVal === cl;
                    return (
                      <td
                        key={cl}
                        onClick={() => setDrilldown({ rowVal: rl, colVal: cl })}
                        title="Click to inspect contributing orders"
                        className={`px-4 py-2 text-right font-mono tabular-nums border-r border-[#F3F4F6] cursor-pointer transition-colors hover:outline hover:outline-1 hover:-outline-offset-1 hover:outline-[#166534] whitespace-nowrap ${getHeatStyle(val)} ${
                          isSelected ? 'outline-2 -outline-offset-2 outline-[#166534]' : ''
                        }`}
                      >
                        {formatMetricVal(val, metric)}
                      </td>
                    );
                  })}
                  {colDim !== 'none' && (
                    <td className="px-5 py-2 text-right font-mono tabular-nums font-semibold bg-[#F9FAFB] text-[#111827] whitespace-nowrap">
                      {formatMetricVal(pivot.rowTotals[rl] || 0, metric)}
                    </td>
                  )}
                </tr>
              ))}
            </tbody>
            <tfoot className="bg-[#F9FAFB] border-t-2 border-[#D1D5DB] font-semibold text-[#111827]">
              <tr className="h-10">
                <td className="px-5 py-2 border-r border-[#E5E7EB]">Grand Total</td>
                {pivot.colLabels.map((cl) => (
                  <td key={cl} className="px-4 py-2 text-right font-mono tabular-nums border-r border-[#F3F4F6] whitespace-nowrap">
                    {formatMetricVal(pivot.colTotals[cl] || 0, metric)}
                  </td>
                ))}
                {colDim !== 'none' && (
                  <td className="px-5 py-2 text-right font-mono tabular-nums bg-[#E5E7EB]/50 whitespace-nowrap">
                    {formatMetricVal(pivot.grandTotal, metric)}
                  </td>
                )}
              </tr>
            </tfoot>
          </table>
        </div>
      </section>

      {/* Drill-down Panel */}
      {drilldown && (
        <section className="bg-white border border-[#86EFAC] rounded-lg overflow-hidden">
          <div className="px-5 py-3 bg-[#F0FDF4] border-b border-[#BBF7D0] flex items-center justify-between">
            <div className="text-xs font-medium text-[#14532D]">
              Drill-down records for <span className="font-semibold">{rowLabel}: {drilldown.rowVal}</span>
              {colDim !== 'none' && drilldown.colVal !== 'Total' && (
                <> · <span className="font-semibold">{colLabel}: {drilldown.colVal}</span></>
              )}
              {' '}({drillRows.length} matching orders)
            </div>
            <button
              type="button"
              onClick={() => setDrilldown(null)}
              className="p-1 text-[#166534] hover:bg-[#DCFCE7] rounded cursor-pointer"
              aria-label="Close drill-down"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
          <div className="overflow-x-auto max-h-[240px] grid-scroll">
            <table className="w-full text-xs border-collapse">
              <thead className="bg-[#F9FAFB] sticky top-0 border-b border-[#E5E7EB] text-[#4B5563]">
                <tr>
                  <th className="text-left px-4 py-2 font-medium">Order ID</th>
                  <th className="text-left px-4 py-2 font-medium">Date</th>
                  <th className="text-left px-4 py-2 font-medium">Customer</th>
                  <th className="text-left px-4 py-2 font-medium">Product</th>
                  <th className="text-left px-4 py-2 font-medium">Sales Rep</th>
                  <th className="text-right px-4 py-2 font-medium">Net Revenue</th>
                  <th className="text-right px-4 py-2 font-medium">Margin</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F3F4F6]">
                {drillRows.map((r) => (
                  <tr key={r.orderId} className="hover:bg-[#F9FAFB] h-9">
                    <td className="px-4 py-1.5 font-mono text-[#111827]">{r.orderId}</td>
                    <td className="px-4 py-1.5 font-mono text-[#4B5563]">{r.orderDate}</td>
                    <td className="px-4 py-1.5 text-[#111827]">{r.customerName}</td>
                    <td className="px-4 py-1.5 text-[#4B5563]">{r.productName}</td>
                    <td className="px-4 py-1.5 text-[#4B5563]">{r.salesRep}</td>
                    <td className="px-4 py-1.5 text-right font-mono tabular-nums text-[#111827]">{formatCurrency(r.netRevenue, 2)}</td>
                    <td className="px-4 py-1.5 text-right font-mono tabular-nums text-[#374151]">{formatPercent(r.profitMargin)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* Synchronized PivotChart */}
      <section className="bg-white border border-[#E5E7EB] rounded-lg p-5">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 mb-4">
          <div>
            <h2 className="text-sm font-semibold text-[#111827]">
              PivotChart — Visual Summary ({metricLabel})
            </h2>
            <p className="text-xs text-[#6B7280] mt-0.5">
              Synchronized directly with your active PivotTable configuration above
            </p>
          </div>
          <div className="flex items-center gap-1 bg-[#F3F4F6] p-1 rounded-md w-fit">
            {(
              [
                { id: 'bar', label: 'Clustered Bar' },
                { id: 'stacked', label: 'Stacked Bar' },
                { id: 'line', label: 'Line' },
                { id: 'pie', label: 'Donut' },
              ] as const
            ).map((ct) => (
              <button
                key={ct.id}
                type="button"
                onClick={() => setChartType(ct.id)}
                className={`px-2.5 py-1 text-xs font-medium rounded-[4px] transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  chartType === ct.id
                    ? 'bg-white text-[#111827] shadow-xs'
                    : 'text-[#4B5563] hover:text-[#111827]'
                }`}
              >
                {ct.label}
              </button>
            ))}
          </div>
        </div>

        <div className="h-[340px] w-full">
          <ResponsiveContainer width="100%" height="100%">
            {chartType === 'line' ? (
              <LineChart data={chartData} margin={{ top: 10, right: 16, left: 0, bottom: 10 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E5E7EB" vertical={false} />
                <XAxis dataKey="name" tick={{ fontSize: 12, fill: '#6B7280' }} axisLine={{ stroke: '#E5E7EB' }} tickLine={false} />
                <YAxis
                  tickFormatter={(v) =>
                    metric === 'profitMargin'
                      ? `${v}%`
                      : metric === 'netRevenue' || metric === 'grossProfit' || metric === 'avgOrderValue'
                        ? `$${v >= 1000 ? `${Math.round(v / 1000)}K` : v}`
                        : String(v)
                  }
                  tick={{ fontSize: 11, fill: '#6B7280' }}
                  axisLine={false}
                  tickLine={false}
                  width={56}
                />
                <Tooltip
                  contentStyle={{ backgroundColor: '#fff', border: '1px solid #E5E7EB', borderRadius: '6px', fontSize: '12px' }}
                  formatter={(v: unknown) =>
                    metric === 'profitMargin' ? `${Number(v).toFixed(1)}%` : formatMetricVal(Number(v), metric)
                  }
                />
                <Legend wrapperStyle={{ fontSize: '12px' }} />
                {pivot.colLabels.map((cl, idx) => (
                  <Line
                    key={cl}
                    type="monotone"
                    dataKey={cl}
                    stroke={SERIES_COLORS[idx % SERIES_COLORS.length]}
                    strokeWidth={2}
                    dot={{ r: 3.5 }}
                  />
                ))}
              </LineChart>
            ) : chartType === 'pie' ? (
              <PieChart>
                <Pie
                  data={pieData}
                  dataKey="value"
                  nameKey="name"
                  innerRadius={70}
                  outerRadius={120}
                  paddingAngle={2}
                >
                  {pieData.map((entry, idx) => (
                    <Cell key={entry.name} fill={SERIES_COLORS[idx % SERIES_COLORS.length]} />
                  ))}
                </Pie>
                <Tooltip
                  contentStyle={{ backgroundColor: '#fff', border: '1px solid #E5E7EB', borderRadius: '6px', fontSize: '12px' }}
                  formatter={(v: unknown) => formatMetricVal(Number(v), metric)}
                />
                <Legend wrapperStyle={{ fontSize: '12px' }} />
              </PieChart>
            ) : (
              <BarChart data={chartData} margin={{ top: 10, right: 16, left: 0, bottom: 10 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E5E7EB" vertical={false} />
                <XAxis dataKey="name" tick={{ fontSize: 12, fill: '#6B7280' }} axisLine={{ stroke: '#E5E7EB' }} tickLine={false} />
                <YAxis
                  tickFormatter={(v) =>
                    metric === 'profitMargin'
                      ? `${v}%`
                      : metric === 'netRevenue' || metric === 'grossProfit' || metric === 'avgOrderValue'
                        ? `$${v >= 1000 ? `${Math.round(v / 1000)}K` : v}`
                        : String(v)
                  }
                  tick={{ fontSize: 11, fill: '#6B7280' }}
                  axisLine={false}
                  tickLine={false}
                  width={56}
                />
                <Tooltip
                  contentStyle={{ backgroundColor: '#fff', border: '1px solid #E5E7EB', borderRadius: '6px', fontSize: '12px' }}
                  formatter={(v: unknown) =>
                    metric === 'profitMargin' ? `${Number(v).toFixed(1)}%` : formatMetricVal(Number(v), metric)
                  }
                />
                <Legend wrapperStyle={{ fontSize: '12px' }} />
                {pivot.colLabels.map((cl, idx) => (
                  <Bar
                    key={cl}
                    dataKey={cl}
                    stackId={chartType === 'stacked' ? 'stack' : undefined}
                    fill={SERIES_COLORS[idx % SERIES_COLORS.length]}
                    radius={
                      chartType === 'stacked'
                        ? idx === pivot.colLabels.length - 1
                          ? [3, 3, 0, 0]
                          : [0, 0, 0, 0]
                        : [3, 3, 0, 0]
                    }
                    maxBarSize={44}
                  />
                ))}
              </BarChart>
            )}
          </ResponsiveContainer>
        </div>
      </section>
    </div>
  );
}

function PresetBtn({ label, onClick }: { label: string; onClick: () => void }) {
  return (
    <button
      type="button"
      onClick={onClick}
      className="px-2.5 py-1 text-xs font-medium text-[#374151] bg-[#F9FAFB] border border-[#E5E7EB] rounded-md hover:border-[#166534] hover:text-[#166534] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
    >
      {label}
    </button>
  );
}
