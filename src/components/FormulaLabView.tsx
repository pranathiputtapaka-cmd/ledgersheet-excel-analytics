import { useMemo, useState } from 'react';
import { Check, Copy } from 'lucide-react';
import type { CleanedRow } from '../types/workbook';
import {
  formatCompactCurrency,
  formatCurrency,
  formatNumber,
  formatPercent,
} from '../utils/analyticsEngine';

interface FormulaLabViewProps {
  rows: CleanedRow[];
}

export function FormulaLabView({ rows }: FormulaLabViewProps) {
  const regions = useMemo(() => ['All', ...Array.from(new Set(rows.map((r) => r.region))).sort()], [rows]);
  const categories = useMemo(() => ['All', ...Array.from(new Set(rows.map((r) => r.category))).sort()], [rows]);
  const segments = useMemo(() => ['All', ...Array.from(new Set(rows.map((r) => r.segment))).sort()], [rows]);
  const quarters = ['All', 'Q1', 'Q2', 'Q3', 'Q4'];

  const [region, setRegion] = useState('All');
  const [category, setCategory] = useState('All');
  const [segment, setSegment] = useState('All');
  const [quarter, setQuarter] = useState('All');
  const [minRev, setMinRev] = useState(0);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  const lastRow = rows.length + 1;

  const matched = useMemo(() => {
    return rows.filter((r) => {
      if (region !== 'All' && r.region !== region) return false;
      if (category !== 'All' && r.category !== category) return false;
      if (segment !== 'All' && r.segment !== segment) return false;
      if (quarter !== 'All' && r.quarter !== quarter) return false;
      if (r.netRevenue < minRev) return false;
      return true;
    });
  }, [rows, region, category, segment, quarter, minRev]);

  const totalRevAll = useMemo(() => rows.reduce((a, r) => a + r.netRevenue, 0), [rows]);
  const sumRev = matched.reduce((a, r) => a + r.netRevenue, 0);
  const sumProfit = matched.reduce((a, r) => a + r.grossProfit, 0);
  const avgOrder = matched.length ? sumRev / matched.length : 0;
  const maxOrder = matched.length ? Math.max(...matched.map((r) => r.netRevenue)) : 0;
  const margin = sumRev > 0 ? sumProfit / sumRev : 0;

  const criteriaArgs = useMemo(() => {
    const parts: string[] = [];
    if (region !== 'All') parts.push(`F2:F${lastRow},"${region}"`);
    if (category !== 'All') parts.push(`H2:H${lastRow},"${category}"`);
    if (segment !== 'All') parts.push(`E2:E${lastRow},"${segment}"`);
    if (quarter !== 'All') parts.push(`AE2:AE${lastRow},"${quarter}"`);
    if (minRev > 0) parts.push(`S2:S${lastRow},">=${minRev}"`);
    return parts;
  }, [region, category, segment, quarter, minRev, lastRow]);

  const sumifsFormula = criteriaArgs.length
    ? `=SUMIFS(S2:S${lastRow},${criteriaArgs.join(',')})`
    : `=SUM(S2:S${lastRow})`;
  const countifsFormula = criteriaArgs.length
    ? `=COUNTIFS(${criteriaArgs.join(',')})`
    : `=COUNTA(A2:A${lastRow})`;
  const avgifsFormula = criteriaArgs.length
    ? `=AVERAGEIFS(S2:S${lastRow},${criteriaArgs.join(',')})`
    : `=AVERAGE(S2:S${lastRow})`;

  const copyText = (id: string, text: string) => {
    navigator.clipboard?.writeText(text).catch(() => {});
    setCopiedId(id);
    window.setTimeout(() => setCopiedId(null), 1500);
  };

  // IF / IFS Bucket Summaries
  const logicTables = useMemo(() => {
    const tiers = ['Enterprise', 'Mid-Market', 'SMB'].map((t) => {
      const sub = rows.filter((r) => r.orderTier === t);
      return {
        bucket: t,
        condition: t === 'Enterprise' ? 'Net Revenue >= $4,000' : t === 'Mid-Market' ? '$1,200 to $3,999' : '< $1,200',
        count: sub.length,
        rev: sub.reduce((a, r) => a + r.netRevenue, 0),
      };
    });

    const margins = ['Strong', 'Healthy', 'At Risk'].map((m) => {
      const sub = rows.filter((r) => r.marginStatus === m);
      return {
        bucket: m,
        condition: m === 'Strong' ? 'Margin >= 30%' : m === 'Healthy' ? '16% to 29.9%' : '< 16%',
        count: sub.length,
        rev: sub.reduce((a, r) => a + r.netRevenue, 0),
      };
    });

    const discounts = ['Standard', 'Moderate', 'High Discount'].map((d) => {
      const sub = rows.filter((r) => r.discountRisk === d);
      return {
        bucket: d,
        condition: d === 'Standard' ? 'Discount < 10%' : d === 'Moderate' ? '10% to 17.9%' : '>= 18%',
        count: sub.length,
        rev: sub.reduce((a, r) => a + r.netRevenue, 0),
      };
    });

    return { tiers, margins, discounts };
  }, [rows]);

  // Text & Date Function live sample row
  const sample = rows[0];
  const textDateDemos = sample
    ? [
        { fn: 'TRIM', formula: `=TRIM("  ${sample.customerName}  ")`, input: `"  ${sample.customerName}  "`, output: sample.customerName, purpose: 'Remove leading/trailing whitespace' },
        { fn: 'PROPER', formula: `=PROPER("${sample.region.toLowerCase()}")`, input: sample.region.toLowerCase(), output: sample.region, purpose: 'Standardize to Title Case' },
        { fn: 'UPPER / LEFT', formula: `=LEFT(A2,3)&"-"&UPPER(LEFT(F2,2))&"-"&YEAR(B2)`, input: `${sample.orderId}, ${sample.region}`, output: sample.orderCode, purpose: 'Generate structured order code' },
        { fn: 'LEN', formula: `=LEN(D2)`, input: sample.customerName, output: String(sample.customerLen), purpose: 'Audit customer name character length' },
        { fn: 'YEAR', formula: `=YEAR(B2)`, input: sample.orderDate, output: String(sample.year), purpose: 'Extract fiscal year integer' },
        { fn: 'MONTH / TEXT', formula: `=TEXT(B2,"mmm")`, input: sample.orderDate, output: sample.monthName, purpose: 'Convert date into short month label' },
        { fn: 'YEAR-MONTH', formula: `=TEXT(B2,"yyyy-mm")`, input: sample.orderDate, output: sample.yearMonth, purpose: 'Sortable period key for trends' },
        { fn: 'QUARTER', formula: `="Q"&ROUNDUP(MONTH(B2)/3,0)`, input: sample.orderDate, output: sample.quarter, purpose: 'Derive fiscal quarter grouping' },
        { fn: 'WEEKDAY', formula: `=TEXT(B2,"ddd")`, input: sample.orderDate, output: sample.weekday, purpose: 'Identify order day of week' },
        { fn: 'DAYS', formula: `=DAYS(C2,B2)`, input: `${sample.orderDate} → ${sample.shipDate}`, output: `${sample.shipDays} days`, purpose: 'Calculate fulfillment lead time' },
      ]
    : [];

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg px-6 py-5">
        <h1 className="text-xl font-semibold tracking-tight text-[#111827]">
          Excel Formula Lab — Logic, Conditional Aggregation, Text & Date Functions
        </h1>
        <p className="text-sm text-[#4B5563] mt-1">
          Build live <span className="font-mono text-[#166534]">SUMIFS</span>, <span className="font-mono text-[#166534]">COUNTIFS</span>, and <span className="font-mono text-[#166534]">AVERAGEIFS</span> queries against the active dataset and inspect every formula exported inside Sheet <span className="font-mono">02_Cleaned_Data</span>.
        </p>
      </div>

      {/* Interactive SUMIFS / COUNTIFS Builder */}
      <section className="bg-white border border-[#E5E7EB] rounded-lg p-6 space-y-5">
        <div>
          <h2 className="text-sm font-semibold text-[#111827]">Interactive SUMIFS / COUNTIFS / AVERAGEIFS Builder</h2>
          <p className="text-xs text-[#6B7280] mt-0.5">
            Combine criteria below to dynamically compute aggregations and generate exact Excel formula syntax.
          </p>
        </div>

        <div className="grid grid-cols-2 md:grid-cols-5 gap-3">
          <FilterSelect label="Region (Col F)" value={region} options={regions} onChange={setRegion} />
          <FilterSelect label="Category (Col H)" value={category} options={categories} onChange={setCategory} />
          <FilterSelect label="Segment (Col E)" value={segment} options={segments} onChange={setSegment} />
          <FilterSelect label="Quarter (Col AE)" value={quarter} options={quarters} onChange={setQuarter} />
          <div>
            <label className="block text-xs font-medium text-[#4B5563] mb-1">Min Net Rev (Col S)</label>
            <select
              value={String(minRev)}
              onChange={(e) => setMinRev(Number(e.target.value))}
              className="w-full text-xs border border-[#D1D5DB] rounded-md px-2.5 py-2 bg-white text-[#111827]"
            >
              <option value="0">Any Amount ($0+)</option>
              <option value="1000">&gt;= $1,000</option>
              <option value="2500">&gt;= $2,500</option>
              <option value="5000">&gt;= $5,000</option>
            </select>
          </div>
        </div>

        {/* Live Outputs */}
        <div className="grid grid-cols-2 md:grid-cols-5 border border-[#E5E7EB] rounded-md divide-y md:divide-y-0 md:divide-x divide-[#E5E7EB] bg-[#F9FAFB]/60">
          <ResultCell label="SUMIFS Revenue" value={formatCurrency(sumRev, 0)} sub={`${formatPercent(totalRevAll > 0 ? sumRev / totalRevAll : 0)} of total`} accent />
          <ResultCell label="COUNTIFS Orders" value={formatNumber(matched.length)} sub={`of ${rows.length} rows`} />
          <ResultCell label="AVERAGEIFS Order" value={formatCurrency(avgOrder, 0)} sub={`Max ${formatCompactCurrency(maxOrder)}`} />
          <ResultCell label="Matching Profit" value={formatCurrency(sumProfit, 0)} sub="Net rev minus COGS" />
          <ResultCell label="Blended Margin" value={formatPercent(margin)} sub={margin >= 0.25 ? 'Healthy mix' : 'Monitor pricing'} />
        </div>

        {/* Generated Formulas with Copy Buttons */}
        <div className="space-y-2">
          {[
            { id: 'sumifs', label: 'SUMIFS', expr: sumifsFormula },
            { id: 'countifs', label: 'COUNTIFS', expr: countifsFormula },
            { id: 'avgifs', label: 'AVERAGEIFS', expr: avgifsFormula },
          ].map((item) => (
            <div
              key={item.id}
              className="flex items-center justify-between gap-3 px-3.5 py-2.5 bg-[#F9FAFB] border border-[#E5E7EB] rounded-md"
            >
              <div className="flex items-center gap-3 min-w-0">
                <span className="text-xs font-semibold text-[#4B5563] w-24 shrink-0">{item.label}</span>
                <code className="text-xs font-mono text-[#166534] truncate">{item.expr}</code>
              </div>
              <button
                type="button"
                onClick={() => copyText(item.id, item.expr)}
                className="inline-flex items-center gap-1 text-xs font-medium text-[#374151] hover:text-[#166534] whitespace-nowrap shrink-0 cursor-pointer"
              >
                {copiedId === item.id ? <Check className="w-3.5 h-3.5 text-[#166534]" /> : <Copy className="w-3.5 h-3.5" />}
                {copiedId === item.id ? 'Copied' : 'Copy'}
              </button>
            </div>
          ))}
        </div>
      </section>

      {/* IF / IFS Business Rules Matrices */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <LogicCard
          title="Order Size Tier"
          formula={`=IFS(S2>=4000,"Enterprise",S2>=1200,"Mid-Market",TRUE,"SMB")`}
          rows={logicTables.tiers}
          totalOrders={rows.length}
        />
        <LogicCard
          title="Margin Health Status"
          formula={`=IFS(V2>=0.30,"Strong",V2>=0.16,"Healthy",TRUE,"At Risk")`}
          rows={logicTables.margins}
          totalOrders={rows.length}
        />
        <LogicCard
          title="Discount Risk Flag"
          formula={`=IF(O2>=0.18,"High Discount",IF(O2>=0.10,"Moderate","Standard"))`}
          rows={logicTables.discounts}
          totalOrders={rows.length}
        />
      </div>

      {/* Text & Date Functions Showcase */}
      <section className="bg-white border border-[#E5E7EB] rounded-lg overflow-hidden">
        <div className="px-6 py-4 border-b border-[#E5E7EB]">
          <h2 className="text-sm font-semibold text-[#111827]">Text & Date Functions Reference (Live Output from Row #2)</h2>
          <p className="text-xs text-[#6B7280] mt-0.5">
            Every formula below is evaluated live on your active dataset and written as a real Excel formula inside Sheet <span className="font-mono">02_Cleaned_Data</span>.
          </p>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-xs border-collapse">
            <thead className="bg-[#F9FAFB] border-b border-[#E5E7EB] text-[#4B5563]">
              <tr>
                <th className="text-left px-5 py-2.5 font-medium">Function</th>
                <th className="text-left px-4 py-2.5 font-medium">Excel Formula</th>
                <th className="text-left px-4 py-2.5 font-medium">Sample Input</th>
                <th className="text-left px-4 py-2.5 font-medium">Evaluated Output</th>
                <th className="text-left px-5 py-2.5 font-medium">Business Purpose</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#F3F4F6]">
              {textDateDemos.map((d) => (
                <tr key={d.fn} className="hover:bg-[#F9FAFB] h-10">
                  <td className="px-5 py-2 font-semibold text-[#111827] whitespace-nowrap">{d.fn}</td>
                  <td className="px-4 py-2 font-mono text-[#166534] whitespace-nowrap">{d.formula}</td>
                  <td className="px-4 py-2 font-mono text-[#4B5563] whitespace-nowrap">{d.input}</td>
                  <td className="px-4 py-2 font-mono font-semibold text-[#111827] whitespace-nowrap">{d.output}</td>
                  <td className="px-5 py-2 text-[#4B5563]">{d.purpose}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
}

function FilterSelect({
  label,
  value,
  options,
  onChange,
}: {
  label: string;
  value: string;
  options: string[];
  onChange: (v: string) => void;
}) {
  return (
    <div>
      <label className="block text-xs font-medium text-[#4B5563] mb-1">{label}</label>
      <select
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="w-full text-xs border border-[#D1D5DB] rounded-md px-2.5 py-2 bg-white text-[#111827]"
      >
        {options.map((opt) => (
          <option key={opt} value={opt}>
            {opt === 'All' ? 'All Values' : opt}
          </option>
        ))}
      </select>
    </div>
  );
}

function ResultCell({
  label,
  value,
  sub,
  accent = false,
}: {
  label: string;
  value: string;
  sub: string;
  accent?: boolean;
}) {
  return (
    <div className="px-4 py-3.5">
      <div className="text-xs font-medium text-[#6B7280]">{label}</div>
      <div className={`text-lg font-semibold font-mono tabular-nums mt-0.5 ${accent ? 'text-[#166534]' : 'text-[#111827]'}`}>
        {value}
      </div>
      <div className="text-xs text-[#6B7280] mt-0.5 tabular-nums">{sub}</div>
    </div>
  );
}

function LogicCard({
  title,
  formula,
  rows,
  totalOrders,
}: {
  title: string;
  formula: string;
  rows: Array<{ bucket: string; condition: string; count: number; rev: number }>;
  totalOrders: number;
}) {
  return (
    <section className="bg-white border border-[#E5E7EB] rounded-lg overflow-hidden flex flex-col">
      <div className="px-5 py-4 border-b border-[#E5E7EB]">
        <h3 className="text-sm font-semibold text-[#111827]">{title}</h3>
        <code className="block text-[11px] font-mono text-[#166534] mt-1.5 break-all">{formula}</code>
      </div>
      <div className="divide-y divide-[#F3F4F6] flex-1">
        {rows.map((r) => {
          const share = totalOrders > 0 ? r.count / totalOrders : 0;
          return (
            <div key={r.bucket} className="px-5 py-3 flex items-center justify-between gap-3 text-xs">
              <div>
                <div className="font-semibold text-[#111827]">{r.bucket}</div>
                <div className="text-[#6B7280] mt-0.5">{r.condition}</div>
              </div>
              <div className="text-right font-mono tabular-nums">
                <div className="font-medium text-[#111827]">{r.count} orders ({formatPercent(share, 0)})</div>
                <div className="text-[#6B7280]">{formatCompactCurrency(r.rev)}</div>
              </div>
            </div>
          );
        })}
      </div>
    </section>
  );
}
