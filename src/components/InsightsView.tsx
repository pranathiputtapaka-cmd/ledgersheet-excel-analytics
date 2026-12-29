import { useState } from 'react';
import { Check, Plus, Printer, Trash2 } from 'lucide-react';
import type { BusinessInsight, CustomNote, DatasetMeta, NavTab } from '../types/workbook';

interface InsightsViewProps {
  meta: DatasetMeta;
  insights: BusinessInsight[];
  customNotes: CustomNote[];
  onAddNote: (note: Omit<CustomNote, 'id' | 'createdAt'>) => void;
  onDeleteNote: (id: string) => void;
  onNavigate: (tab: NavTab) => void;
  unresolvedIssues: number;
}

const RUBRIC_ITEMS: Array<{
  title: string;
  sheet: string;
  detail: string;
  target: NavTab;
}> = [
  { title: 'Dataset Selection', sheet: '01_Raw_Data', detail: 'Structured B2B transaction table with 16 fields and realistic business dimensions', target: 'summary' },
  { title: 'Data Cleaning Pipeline', sheet: '01_Raw_Data → 02', detail: 'TRIM, PROPER, date normalization, numeric parsing, missing imputation, deduplication', target: 'cleaning' },
  { title: 'Sorting & Multi-Filtering', sheet: '02_Cleaned_Data', detail: 'Live column sorting, Region/Category/Tier/Quarter filters, instant search', target: 'table' },
  { title: 'Excel Tables & Totals', sheet: '02_Cleaned_Data', detail: 'AutoFilter table with dynamic SUBTOTAL summary footer row', target: 'table' },
  { title: 'Arithmetic & Profit Formulas', sheet: '02_Cleaned_Data', detail: 'Gross Sales, Discount Amount, Net Revenue, COGS, Gross Profit, Margin %', target: 'table' },
  { title: 'IF / IFS Logic Rules', sheet: '02_Cleaned_Data', detail: 'Order Size Tier, Margin Health Status, Discount Risk classification', target: 'formulas' },
  { title: 'SUMIFS / COUNTIFS / AVERAGEIFS', sheet: '03_Formula_Summary', detail: 'Interactive multi-criteria aggregator + regional formula matrix', target: 'formulas' },
  { title: 'Text & Date Functions', sheet: '02_Cleaned_Data', detail: 'TRIM, PROPER, UPPER, LEFT, LEN, YEAR, MONTH, TEXT, QUARTER, DAYS', target: 'formulas' },
  { title: 'Conditional Formatting', sheet: '02_Cleaned_Data', detail: 'Revenue data bars, at-risk margin flags, high-discount highlights, top 10%', target: 'table' },
  { title: 'PivotTables & PivotCharts', sheet: '04_Pivot_Analysis', detail: 'Dynamic cross-tabulation matrix with slicers, drill-down, and synced charts', target: 'pivot' },
  { title: 'Executive Summary Reporting', sheet: '05_Executive_Insights', detail: 'KPI scorecard, visual trends, rep leaderboard, printable & .xlsx export', target: 'summary' },
  { title: 'Documented Business Insights', sheet: '05_Executive_Insights', detail: 'Data-backed findings, quantified impact estimates, and strategic actions', target: 'insights' },
];

export function InsightsView({
  meta,
  insights,
  customNotes,
  onAddNote,
  onDeleteNote,
  onNavigate,
  unresolvedIssues,
}: InsightsViewProps) {
  const [title, setTitle] = useState('');
  const [category, setCategory] = useState('Strategy');
  const [body, setBody] = useState('');

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!title.trim() || !body.trim()) return;
    onAddNote({ title: title.trim(), category, body: body.trim() });
    setTitle('');
    setBody('');
  };

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg px-6 py-5 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
        <div>
          <div className="text-xs text-[#6B7280] mb-1">
            {meta.name} · {meta.fiscalPeriod} · Executive Findings & Recommendations
          </div>
          <h1 className="text-xl font-semibold tracking-tight text-[#111827]">
            Documented Business Insights & Analysis Checklist
          </h1>
        </div>
        <button
          type="button"
          onClick={() => window.print()}
          className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-[#374151] bg-white border border-[#D1D5DB] rounded-md hover:bg-[#F9FAFB] transition-colors whitespace-nowrap shrink-0 cursor-pointer no-print"
        >
          <Printer className="w-3.5 h-3.5" />
          Print Report
        </button>
      </div>

      {/* Findings Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
        {insights.map((ins, idx) => (
          <article
            key={ins.id}
            className="bg-white border border-[#E5E7EB] rounded-lg p-5 flex flex-col justify-between gap-4 print-break-inside-avoid"
          >
            <div>
              <div className="flex items-center justify-between gap-2 text-xs text-[#6B7280] mb-2">
                <span>
                  {String(idx + 1).padStart(2, '0')}. {ins.category}
                  <span className="mx-1.5" aria-hidden="true">·</span>
                  <span className={ins.priority === 'High' ? 'text-[#B91C1C] font-medium' : 'text-[#4B5563] font-medium'}>
                    {ins.priority} Priority
                  </span>
                </span>
                <span className="font-mono font-semibold text-[#166534] tabular-nums whitespace-nowrap">
                  {ins.metric}
                </span>
              </div>
              <h2 className="text-base font-semibold text-[#111827] leading-snug">{ins.title}</h2>
              <p className="text-sm text-[#4B5563] mt-2 leading-relaxed">{ins.detail}</p>
            </div>
            <div className="pt-3 border-t border-[#F3F4F6] space-y-1.5 text-xs">
              <div>
                <span className="font-semibold text-[#111827]">Recommended Action: </span>
                <span className="text-[#374151]">{ins.recommendation}</span>
              </div>
              <div>
                <span className="font-semibold text-[#166534]">Estimated Impact: </span>
                <span className="text-[#166534] font-medium">{ins.impact}</span>
              </div>
            </div>
          </article>
        ))}
      </div>

      {/* Custom Analyst Notes */}
      <section className="bg-white border border-[#E5E7EB] rounded-lg overflow-hidden print-break-inside-avoid">
        <div className="px-6 py-4 border-b border-[#E5E7EB]">
          <h2 className="text-sm font-semibold text-[#111827]">Analyst Notes & Additional Observations</h2>
          <p className="text-xs text-[#6B7280] mt-0.5">
            Saved locally and automatically appended to Sheet <span className="font-mono">05_Executive_Insights</span> when you export your Excel workbook.
          </p>
        </div>

        <form onSubmit={handleSubmit} className="px-6 py-4 bg-[#F9FAFB] border-b border-[#E5E7EB] grid grid-cols-1 md:grid-cols-12 gap-3 no-print">
          <input
            type="text"
            value={title}
            onChange={(e) => setTitle(e.target.value)}
            placeholder="Insight headline (e.g., Q4 Enterprise deal acceleration)"
            className="md:col-span-4 text-xs border border-[#D1D5DB] rounded-md px-3 py-2 bg-white text-[#111827] focus:outline-none focus:border-[#166534]"
          />
          <select
            value={category}
            onChange={(e) => setCategory(e.target.value)}
            aria-label="Note category"
            className="md:col-span-2 text-xs border border-[#D1D5DB] rounded-md px-2.5 py-2 bg-white text-[#374151]"
          >
            <option value="Strategy">Strategy</option>
            <option value="Pricing">Pricing</option>
            <option value="Operations">Operations</option>
            <option value="Risk">Risk</option>
            <option value="Growth">Growth</option>
          </select>
          <input
            type="text"
            value={body}
            onChange={(e) => setBody(e.target.value)}
            placeholder="Supporting observation and recommended next step..."
            className="md:col-span-4 text-xs border border-[#D1D5DB] rounded-md px-3 py-2 bg-white text-[#111827] focus:outline-none focus:border-[#166534]"
          />
          <button
            type="submit"
            className="md:col-span-2 inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-medium text-white bg-[#166534] rounded-md hover:bg-[#14532D] transition-colors cursor-pointer whitespace-nowrap"
          >
            <Plus className="w-3.5 h-3.5" />
            Add Note
          </button>
        </form>

        <div className="divide-y divide-[#F3F4F6]">
          {customNotes.length === 0 ? (
            <div className="px-6 py-6 text-xs text-[#6B7280]">
              No custom analyst notes added yet. Add your own observations above to include them in the exported report.
            </div>
          ) : (
            customNotes.map((note) => (
              <div key={note.id} className="px-6 py-3.5 flex items-start justify-between gap-4">
                <div>
                  <div className="text-xs text-[#6B7280] mb-0.5">
                    {note.category} · <span className="font-mono">{note.createdAt}</span>
                  </div>
                  <div className="text-sm font-semibold text-[#111827]">{note.title}</div>
                  <p className="text-xs text-[#4B5563] mt-1">{note.body}</p>
                </div>
                <button
                  type="button"
                  onClick={() => onDeleteNote(note.id)}
                  className="p-1.5 text-[#9CA3AF] hover:text-[#B91C1C] transition-colors cursor-pointer no-print"
                  aria-label="Delete note"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            ))
          )}
        </div>
      </section>

      {/* Complete Assignment & Workbook Verification Checklist */}
      <section className="bg-white border border-[#E5E7EB] rounded-lg overflow-hidden print-break-inside-avoid">
        <div className="px-6 py-4 border-b border-[#E5E7EB] flex items-center justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold text-[#111827]">Workbook Requirements Coverage</h2>
            <p className="text-xs text-[#6B7280] mt-0.5">
              Maps each mandatory Excel analysis requirement to its live workspace view and exported worksheet tab.
            </p>
          </div>
          <span className="text-xs font-mono text-[#166534] font-semibold tabular-nums whitespace-nowrap">
            {unresolvedIssues === 0 ? '12 / 12 Complete' : '11 / 12 (Cleaning Open)'}
          </span>
        </div>
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 divide-y md:divide-y-0 md:gap-px bg-[#E5E7EB]">
          {RUBRIC_ITEMS.map((item) => {
            const pendingCleaning = item.target === 'cleaning' && unresolvedIssues > 0;
            return (
              <button
                key={item.title}
                type="button"
                onClick={() => onNavigate(item.target)}
                className="bg-white px-5 py-3.5 text-left hover:bg-[#F9FAFB] transition-colors flex items-start gap-3 cursor-pointer"
              >
                <span
                  className={`mt-0.5 inline-flex items-center justify-center w-4 h-4 rounded-full shrink-0 ${
                    pendingCleaning ? 'bg-[#FEF3C7] text-[#B45309]' : 'bg-[#DCFCE7] text-[#166534]'
                  }`}
                >
                  <Check className="w-2.5 h-2.5" strokeWidth={3} />
                </span>
                <div className="min-w-0">
                  <div className="text-xs font-semibold text-[#111827]">{item.title}</div>
                  <div className="text-[11px] font-mono text-[#166534] mt-0.5">{item.sheet}</div>
                  <p className="text-xs text-[#6B7280] mt-1 leading-relaxed">{item.detail}</p>
                </div>
              </button>
            );
          })}
        </div>
      </section>
    </div>
  );
}
