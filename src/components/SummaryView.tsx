import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  ComposedChart,
  Legend,
  Line,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import { ArrowRight } from 'lucide-react';
import type { CleanedRow, DatasetMeta, NavTab } from '../types/workbook';
import {
  computeGroupBreakdown,
  computeMonthlyTrend,
  computeRegionByCategory,
  computeSummaryMetrics,
  formatCompactCurrency,
  formatCurrency,
  formatNumber,
  formatPercent,
} from '../utils/analyticsEngine';

interface SummaryViewProps {
  meta: DatasetMeta;
  rawCount: number;
  cleanedRows: CleanedRow[];
  totalIssues: number;
  unresolvedIssues: number;
  removedDuplicates: number;
  onNavigate: (tab: NavTab) => void;
}

const CHART_PALETTE = ['#166534', '#0F766E', '#334155', '#64748B', '#D97706'];

export function SummaryView({
  meta,
  rawCount,
  cleanedRows,
  totalIssues,
  unresolvedIssues,
  removedDuplicates,
  onNavigate,
}: SummaryViewProps) {
  const metrics = computeSummaryMetrics(cleanedRows);
  const monthly = computeMonthlyTrend(cleanedRows);
  const regionCat = computeRegionByCategory(cleanedRows);
  const byRep = computeGroupBreakdown(cleanedRows, 'salesRep');
  const byTier = computeGroupBreakdown(cleanedRows, 'orderTier');
  const byRegion = computeGroupBreakdown(cleanedRows, 'region');
  const byCategory = computeGroupBreakdown(cleanedRows, 'category');

  const topRegion = byRegion[0];
  const topCategory = byCategory[0];
  const cleanlinessScore =
    totalIssues === 0 ? 100 : Math.round(((totalIssues - unresolvedIssues) / totalIssues) * 100);

  return (
    <div className="space-y-6">
      {/* Executive Header Strip */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg px-6 py-5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div className="min-w-0">
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-[#6B7280] mb-1">
            <span>{meta.industry}</span>
            <span aria-hidden="true">·</span>
            <span>{meta.fiscalPeriod}</span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums">{formatNumber(cleanedRows.length)} cleaned {meta.rowLabel}</span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums">{cleanlinessScore}% data quality applied</span>
          </div>
          <h1 className="text-xl font-semibold tracking-tight text-[#111827]">
            {meta.name} — Executive Summary Report
          </h1>
          <p className="text-sm text-[#4B5563] mt-1 max-w-3xl">
            {meta.description}
          </p>
        </div>
        <div className="flex items-center gap-3 shrink-0 no-print">
          <button
            type="button"
            onClick={() => onNavigate('cleaning')}
            className="px-3.5 py-2 text-xs font-medium text-[#374151] bg-white border border-[#D1D5DB] rounded-md hover:bg-[#F9FAFB] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Inspect Cleaning ({unresolvedIssues > 0 ? `${unresolvedIssues} open` : '0 open'})
          </button>
          <button
            type="button"
            onClick={() => onNavigate('pivot')}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-[#166534] bg-[#F0FDF4] border border-[#BBF7D0] rounded-md hover:bg-[#DCFCE7] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Open Pivot Analysis
            <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {/* Primary KPI Grid — flat single row with hairline dividers */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 divide-y md:divide-y-0 md:divide-x divide-[#E5E7EB] print-break-inside-avoid">
        <KpiCell
          label="Net Revenue"
          value={formatCompactCurrency(metrics.netRevenue)}
          sub={`Gross ${formatCompactCurrency(metrics.grossSales)}`}
        />
        <KpiCell
          label="Gross Profit"
          value={formatCompactCurrency(metrics.grossProfit)}
          sub={`Cost ${formatCompactCurrency(metrics.totalCost)}`}
        />
        <KpiCell
          label="Gross Margin"
          value={formatPercent(metrics.grossMargin)}
          sub={metrics.atRiskOrders > 0 ? `${metrics.atRiskOrders} orders at risk` : 'All healthy'}
          tone={metrics.grossMargin >= 0.28 ? 'positive' : metrics.grossMargin >= 0.2 ? 'neutral' : 'risk'}
        />
        <KpiCell
          label="Orders Analyzed"
          value={formatNumber(metrics.orderCount)}
          sub={`${formatNumber(metrics.totalUnits)} total units`}
        />
        <KpiCell
          label="Avg Order Value"
          value={formatCurrency(metrics.avgOrderValue, 0)}
          sub={`Median ${formatCurrency(metrics.medianOrderValue, 0)}`}
        />
        <KpiCell
          label="Avg Discount"
          value={formatPercent(metrics.avgDiscount)}
          sub={`${metrics.highDiscountOrders} deep (>=18%)`}
          tone={metrics.avgDiscount >= 0.14 ? 'warn' : 'neutral'}
        />
      </div>

      {/* Primary Charts Row */}
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-stretch">
        {/* Monthly Revenue & Profit Trend */}
        <section className="xl:col-span-7 bg-white border border-[#E5E7EB] rounded-lg p-5 flex flex-col print-break-inside-avoid">
          <div className="flex items-start justify-between gap-4 mb-4">
            <div>
              <h2 className="text-sm font-semibold text-[#111827]">Monthly Revenue, Profit & Margin Trend</h2>
              <p className="text-xs text-[#6B7280] mt-0.5">
                Aggregated from cleaned transaction table using Month/Year date functions
              </p>
            </div>
            <span className="text-xs font-mono text-[#6B7280] tabular-nums whitespace-nowrap shrink-0">
              FY 2025
            </span>
          </div>
          <div className="h-[290px] w-full">
            <ResponsiveContainer width="100%" height="100%">
              <ComposedChart data={monthly} margin={{ top: 8, right: 12, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E5E7EB" vertical={false} />
                <XAxis dataKey="month" tick={{ fontSize: 12, fill: '#6B7280' }} axisLine={{ stroke: '#E5E7EB' }} tickLine={false} />
                <YAxis
                  yAxisId="left"
                  tickFormatter={(v) => `$${Math.round(v / 1000)}K`}
                  tick={{ fontSize: 11, fill: '#6B7280' }}
                  axisLine={false}
                  tickLine={false}
                  width={54}
                />
                <YAxis
                  yAxisId="right"
                  orientation="right"
                  tickFormatter={(v) => `${v}%`}
                  tick={{ fontSize: 11, fill: '#6B7280' }}
                  axisLine={false}
                  tickLine={false}
                  width={42}
                  domain={[0, 100]}
                />
                <Tooltip
                  contentStyle={{
                    backgroundColor: '#FFFFFF',
                    border: '1px solid #E5E7EB',
                    borderRadius: '6px',
                    fontSize: '12px',
                  }}
                  formatter={(value: unknown, name: unknown) => {
                    const num = Number(value ?? 0);
                    if (name === 'Margin %') return [`${num.toFixed(1)}%`, String(name)];
                    return [formatCurrency(num, 0), String(name)];
                  }}
                />
                <Legend wrapperStyle={{ fontSize: '12px', paddingTop: '8px' }} />
                <Bar yAxisId="left" dataKey="revenue" name="Net Revenue" fill="#166534" radius={[3, 3, 0, 0]} maxBarSize={32} />
                <Bar yAxisId="left" dataKey="profit" name="Gross Profit" fill="#86EFAC" radius={[3, 3, 0, 0]} maxBarSize={32} />
                <Line yAxisId="right" type="monotone" dataKey="margin" name="Margin %" stroke="#0F172A" strokeWidth={2} dot={{ r: 3, fill: '#0F172A' }} />
              </ComposedChart>
            </ResponsiveContainer>
          </div>
        </section>

        {/* Region x Category Stacked Bar */}
        <section className="xl:col-span-5 bg-white border border-[#E5E7EB] rounded-lg p-5 flex flex-col print-break-inside-avoid">
          <div className="mb-4">
            <h2 className="text-sm font-semibold text-[#111827]">Revenue by Region & Category</h2>
            <p className="text-xs text-[#6B7280] mt-0.5">
              Cross-tabulated matrix matching Sheet 04 SUMIFS Pivot Analysis
            </p>
          </div>
          <div className="h-[290px] w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={regionCat.data} margin={{ top: 8, right: 12, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E5E7EB" vertical={false} />
                <XAxis dataKey="region" tick={{ fontSize: 12, fill: '#6B7280' }} axisLine={{ stroke: '#E5E7EB' }} tickLine={false} />
                <YAxis
                  tickFormatter={(v) => `$${Math.round(v / 1000)}K`}
                  tick={{ fontSize: 11, fill: '#6B7280' }}
                  axisLine={false}
                  tickLine={false}
                  width={54}
                />
                <Tooltip
                  contentStyle={{
                    backgroundColor: '#FFFFFF',
                    border: '1px solid #E5E7EB',
                    borderRadius: '6px',
                    fontSize: '12px',
                  }}
                  formatter={(value: unknown, name: unknown) => [formatCurrency(Number(value ?? 0), 0), String(name)]}
                />
                <Legend wrapperStyle={{ fontSize: '12px', paddingTop: '8px' }} />
                {regionCat.categories.map((cat, idx) => (
                  <Bar
                    key={cat}
                    dataKey={cat}
                    stackId="a"
                    fill={CHART_PALETTE[idx % CHART_PALETTE.length]}
                    radius={idx === regionCat.categories.length - 1 ? [3, 3, 0, 0] : [0, 0, 0, 0]}
                    maxBarSize={48}
                  />
                ))}
              </BarChart>
            </ResponsiveContainer>
          </div>
        </section>
      </div>

      {/* Bottom Row: Rep Performance Table + Order Tier Distribution */}
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-stretch">
        <section className="xl:col-span-7 bg-white border border-[#E5E7EB] rounded-lg overflow-hidden print-break-inside-avoid">
          <div className="px-5 py-4 border-b border-[#E5E7EB] flex items-center justify-between gap-4">
            <div>
              <h2 className="text-sm font-semibold text-[#111827]">Sales Representative Leaderboard</h2>
              <p className="text-xs text-[#6B7280] mt-0.5">
                Ranked by Net Revenue · Margins and average discounts per rep
              </p>
            </div>
            <button
              type="button"
              onClick={() => onNavigate('table')}
              className="text-xs font-medium text-[#166534] hover:underline whitespace-nowrap shrink-0 cursor-pointer no-print"
            >
              View full table
            </button>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-sm border-collapse">
              <thead>
                <tr className="bg-[#F9FAFB] border-b border-[#E5E7EB] text-xs font-medium text-[#4B5563]">
                  <th className="text-left px-5 py-2.5">Sales Rep</th>
                  <th className="text-right px-4 py-2.5">Orders</th>
                  <th className="text-right px-4 py-2.5">Net Revenue</th>
                  <th className="text-right px-4 py-2.5">Share</th>
                  <th className="text-right px-4 py-2.5">Gross Profit</th>
                  <th className="text-right px-4 py-2.5">Margin</th>
                  <th className="text-right px-5 py-2.5">Avg Disc.</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F3F4F6]">
                {byRep.slice(0, 8).map((rep) => {
                  const share = metrics.netRevenue > 0 ? rep.revenue / metrics.netRevenue : 0;
                  return (
                    <tr key={rep.name} className="hover:bg-[#F9FAFB] transition-colors h-10">
                      <td className="px-5 py-2 font-medium text-[#111827] whitespace-nowrap">{rep.name}</td>
                      <td className="px-4 py-2 text-right font-mono tabular-nums text-[#374151]">{rep.orders}</td>
                      <td className="px-4 py-2 text-right font-mono tabular-nums text-[#111827]">{formatCurrency(rep.revenue, 0)}</td>
                      <td className="px-4 py-2 text-right font-mono tabular-nums text-[#6B7280]">{formatPercent(share)}</td>
                      <td className="px-4 py-2 text-right font-mono tabular-nums text-[#374151]">{formatCurrency(rep.profit, 0)}</td>
                      <td className="px-4 py-2 text-right font-mono tabular-nums">
                        <span
                          className={
                            rep.margin >= 0.30
                              ? 'text-[#166534] font-medium'
                              : rep.margin < 0.20
                                ? 'text-[#B91C1C] font-medium'
                                : 'text-[#374151]'
                          }
                        >
                          {formatPercent(rep.margin)}
                        </span>
                      </td>
                      <td className="px-5 py-2 text-right font-mono tabular-nums text-[#4B5563]">
                        {formatPercent(rep.avgDiscount)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </section>

        {/* Order Tier Mix + Executive Snapshot */}
        <section className="xl:col-span-5 bg-white border border-[#E5E7EB] rounded-lg p-5 flex flex-col justify-between gap-4 print-break-inside-avoid">
          <div>
            <h2 className="text-sm font-semibold text-[#111827]">Order Size Tier Mix (IFS Classification)</h2>
            <p className="text-xs text-[#6B7280] mt-0.5">
              Enterprise (&gt;=$4K) · Mid-Market ($1.2K–$3.99K) · SMB (&lt;$1.2K)
            </p>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 items-center">
            <div className="h-[190px] w-full">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie
                    data={byTier}
                    dataKey="revenue"
                    nameKey="name"
                    innerRadius={48}
                    outerRadius={76}
                    paddingAngle={2}
                  >
                    {byTier.map((entry, idx) => (
                      <Cell key={entry.name} fill={CHART_PALETTE[idx % CHART_PALETTE.length]} />
                    ))}
                  </Pie>
                  <Tooltip
                    contentStyle={{
                      backgroundColor: '#FFFFFF',
                      border: '1px solid #E5E7EB',
                      borderRadius: '6px',
                      fontSize: '12px',
                    }}
                    formatter={(value: unknown, name: unknown) => [formatCurrency(Number(value ?? 0), 0), String(name)]}
                  />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div className="space-y-3">
              {byTier.map((tier, idx) => {
                const share = metrics.netRevenue > 0 ? tier.revenue / metrics.netRevenue : 0;
                return (
                  <div key={tier.name} className="flex items-center justify-between text-xs border-b border-[#F3F4F6] pb-2 last:border-b-0 last:pb-0">
                    <div>
                      <div className="font-medium text-[#111827] flex items-center gap-2">
                        <span
                          className="inline-block w-2.5 h-2.5 rounded-[2px]"
                          style={{ backgroundColor: CHART_PALETTE[idx % CHART_PALETTE.length] }}
                        />
                        {tier.name}
                      </div>
                      <div className="text-[#6B7280] mt-0.5 tabular-nums">{tier.orders} orders · {formatPercent(tier.margin)} margin</div>
                    </div>
                    <div className="text-right font-mono tabular-nums">
                      <div className="font-medium text-[#111827]">{formatCompactCurrency(tier.revenue)}</div>
                      <div className="text-[#6B7280]">{formatPercent(share)}</div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          <div className="border-t border-[#E5E7EB] pt-3 text-xs text-[#4B5563] leading-relaxed">
            <strong className="font-semibold text-[#111827]">Snapshot: </strong>
            Cleaned {rawCount} source rows to {cleanedRows.length} valid records ({removedDuplicates} duplicates removed,{' '}
            {totalIssues - unresolvedIssues} of {totalIssues} defects resolved).{' '}
            {topRegion ? `${topRegion.name} leads territory revenue at ${formatCompactCurrency(topRegion.revenue)}` : ''}{' '}
            {topCategory ? `and ${topCategory.name} drives category volume at ${formatCompactCurrency(topCategory.revenue)}.` : ''}
          </div>
        </section>
      </div>
    </div>
  );
}

function KpiCell({
  label,
  value,
  sub,
  tone = 'neutral',
}: {
  label: string;
  value: string;
  sub: string;
  tone?: 'neutral' | 'positive' | 'warn' | 'risk';
}) {
  const valueClass =
    tone === 'positive'
      ? 'text-[#166534]'
      : tone === 'risk'
        ? 'text-[#B91C1C]'
        : tone === 'warn'
          ? 'text-[#B45309]'
          : 'text-[#111827]';

  return (
    <div className="px-5 py-4">
      <div className="text-xs font-medium text-[#6B7280]">{label}</div>
      <div className={`text-xl font-semibold font-mono tabular-nums mt-1 ${valueClass}`}>{value}</div>
      <div className="text-xs text-[#6B7280] mt-1 tabular-nums">{sub}</div>
    </div>
  );
}
