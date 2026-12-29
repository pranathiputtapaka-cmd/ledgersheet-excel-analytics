import { useState } from 'react';
import { Check, RotateCcw } from 'lucide-react';
import type {
  CleaningLogEntry,
  CleaningRules,
  IssueType,
  QualityIssue,
  RawRecord,
} from '../types/workbook';
import { DEFAULT_CLEANING_RULES, NO_CLEANING_RULES } from '../utils/cleaningEngine';

interface CleaningViewProps {
  rawRows: RawRecord[];
  rules: CleaningRules;
  onChangeRules: (next: CleaningRules) => void;
  allIssues: QualityIssue[];
  auditLog: CleaningLogEntry[];
  removedDuplicates: number;
  cleanedCount: number;
}

const RULE_META: Array<{
  key: keyof CleaningRules;
  title: string;
  excelFormula: string;
  description: string;
  issueType: IssueType;
}> = [
  {
    key: 'trimWhitespace',
    title: 'Trim Extra Whitespace',
    excelFormula: '=TRIM(D2)',
    description: 'Removes leading, trailing, and repeated internal spaces across text columns.',
    issueType: 'Whitespace',
  },
  {
    key: 'standardizeCase',
    title: 'Standardize Letter Casing',
    excelFormula: '=PROPER(TRIM(F2))',
    description: 'Normalizes inconsistent lowercase and all-caps entries to Title Case.',
    issueType: 'Case Mismatch',
  },
  {
    key: 'normalizeDates',
    title: 'Normalize Date Formats',
    excelFormula: '=TEXT(DATEVALUE(B2),"yyyy-mm-dd")',
    description: 'Converts M/D/YYYY and DD-MMM-YYYY strings into ISO YYYY-MM-DD dates.',
    issueType: 'Date Format',
  },
  {
    key: 'parseNumericStrings',
    title: 'Parse Currency & % Text',
    excelFormula: '=VALUE(SUBSTITUTE(M2,"$",""))',
    description: 'Strips currency symbols ($), commas, and % signs so numeric formulas compute cleanly.',
    issueType: 'Numeric Text',
  },
  {
    key: 'imputeMissingValues',
    title: 'Impute Missing Values',
    excelFormula: '=IF(ISBLANK(F2),"East",F2)',
    description: 'Fills blank Region, Segment, and Rep fields with column mode and blank Discounts with 0%.',
    issueType: 'Missing Value',
  },
  {
    key: 'removeDuplicates',
    title: 'Remove Duplicate Order IDs',
    excelFormula: 'Data → Remove Duplicates (Col A)',
    description: 'Deduplicates repeated Order ID rows to prevent double-counted revenue.',
    issueType: 'Duplicate ID',
  },
];

export function CleaningView({
  rawRows,
  rules,
  onChangeRules,
  allIssues,
  auditLog,
  removedDuplicates,
  cleanedCount,
}: CleaningViewProps) {
  const [activeList, setActiveList] = useState<'issues' | 'log' | 'raw'>('issues');
  const [typeFilter, setTypeFilter] = useState<'all' | IssueType>('all');

  const unresolvedCount = allIssues.filter((i) => !rules[i.ruleKey]).length;
  const resolvedCount = allIssues.length - unresolvedCount;

  const issueCountsByType = allIssues.reduce<Record<string, number>>((acc, iss) => {
    acc[iss.type] = (acc[iss.type] || 0) + 1;
    return acc;
  }, {});

  const visibleIssues =
    typeFilter === 'all' ? allIssues : allIssues.filter((i) => i.type === typeFilter);

  const visibleLog =
    typeFilter === 'all' ? auditLog : auditLog.filter((l) => l.type === typeFilter);

  const allEnabled = Object.values(rules).every(Boolean);

  return (
    <div className="space-y-6">
      {/* Header & Before/After Metrics */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg px-6 py-5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div>
          <h1 className="text-xl font-semibold tracking-tight text-[#111827]">
            Data Quality & Cleaning Pipeline
          </h1>
          <p className="text-sm text-[#4B5563] mt-1">
            Toggle Excel cleaning steps below to see live Before vs. After impact across all formulas, charts, and exports.
          </p>
        </div>
        <div className="flex items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={() => onChangeRules({ ...NO_CLEANING_RULES })}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-[#374151] bg-white border border-[#D1D5DB] rounded-md hover:bg-[#F9FAFB] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Reset to Raw
          </button>
          <button
            type="button"
            onClick={() => onChangeRules({ ...DEFAULT_CLEANING_RULES })}
            disabled={allEnabled}
            className={`inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              allEnabled
                ? 'bg-[#F0FDF4] text-[#166534] border border-[#BBF7D0] cursor-default'
                : 'bg-[#166534] text-white hover:bg-[#14532D]'
            }`}
          >
            <Check className="w-3.5 h-3.5" />
            {allEnabled ? 'All Rules Applied' : 'Apply All Rules'}
          </button>
        </div>
      </div>

      {/* Before / After Summary Strip */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg grid grid-cols-2 lg:grid-cols-5 divide-y lg:divide-y-0 lg:divide-x divide-[#E5E7EB]">
        <StatBox label="Raw Source Rows" value={String(rawRows.length)} sub="Includes duplicates" />
        <StatBox label="Active Clean Rows" value={String(cleanedCount)} sub={`${removedDuplicates} duplicate(s) removed`} />
        <StatBox label="Defects Detected" value={String(allIssues.length)} sub="Across 6 rule checks" />
        <StatBox
          label="Defects Repaired"
          value={String(resolvedCount)}
          sub={allIssues.length ? `${Math.round((resolvedCount / allIssues.length) * 100)}% resolved` : 'Clean dataset'}
          tone="positive"
        />
        <StatBox
          label="Remaining Open"
          value={String(unresolvedCount)}
          sub={unresolvedCount === 0 ? 'Ready for Pivot & Export' : 'Enable rules to fix'}
          tone={unresolvedCount > 0 ? 'warn' : 'positive'}
        />
      </div>

      {/* Interactive Cleaning Rules Grid */}
      <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
        {RULE_META.map((rule) => {
          const enabled = rules[rule.key];
          const count = issueCountsByType[rule.issueType] || 0;
          return (
            <button
              key={rule.key}
              type="button"
              onClick={() => onChangeRules({ ...rules, [rule.key]: !enabled })}
              className={`text-left p-4 rounded-lg border transition-colors cursor-pointer ${
                enabled
                  ? 'bg-[#F0FDF4]/60 border-[#86EFAC]'
                  : 'bg-white border-[#E5E7EB] hover:border-[#D1D5DB]'
              }`}
            >
              <div className="flex items-start justify-between gap-3">
                <div className="min-w-0">
                  <div className="flex items-center gap-2">
                    <span
                      className={`inline-flex items-center justify-center w-4 h-4 rounded-[4px] border shrink-0 ${
                        enabled
                          ? 'bg-[#166534] border-[#166534] text-white'
                          : 'bg-white border-[#9CA3AF]'
                      }`}
                    >
                      {enabled && <Check className="w-3 h-3" strokeWidth={2.5} />}
                    </span>
                    <span className="text-sm font-semibold text-[#111827] truncate">{rule.title}</span>
                  </div>
                  <p className="text-xs text-[#4B5563] mt-1.5 leading-relaxed">{rule.description}</p>
                </div>
                <span className="text-xs font-mono tabular-nums text-[#374151] whitespace-nowrap shrink-0">
                  {count} {count === 1 ? 'hit' : 'hits'}
                </span>
              </div>
              <div className="mt-3 pt-2.5 border-t border-[#E5E7EB]/80 flex items-center justify-between gap-2 text-xs">
                <code className="font-mono text-[#166534] truncate">{rule.excelFormula}</code>
                <span className={`font-medium shrink-0 ${enabled ? 'text-[#166534]' : 'text-[#6B7280]'}`}>
                  {enabled ? 'Applied' : 'Skipped'}
                </span>
              </div>
            </button>
          );
        })}
      </div>

      {/* Audit & Inspection Tabs */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg overflow-hidden">
        <div className="px-5 py-3 border-b border-[#E5E7EB] flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div className="flex items-center gap-1 bg-[#F3F4F6] p-1 rounded-md w-fit">
            {(
              [
                { id: 'issues', label: `Detected Issues (${allIssues.length})` },
                { id: 'log', label: `Cleaning Audit Log (${auditLog.length})` },
                { id: 'raw', label: `Raw Preview (${rawRows.length})` },
              ] as const
            ).map((t) => (
              <button
                key={t.id}
                type="button"
                onClick={() => setActiveList(t.id)}
                className={`px-3 py-1.5 text-xs font-medium rounded-[4px] transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  activeList === t.id
                    ? 'bg-white text-[#111827] shadow-xs'
                    : 'text-[#4B5563] hover:text-[#111827]'
                }`}
              >
                {t.label}
              </button>
            ))}
          </div>

          {activeList !== 'raw' && (
            <select
              value={typeFilter}
              onChange={(e) => setTypeFilter(e.target.value as 'all' | IssueType)}
              aria-label="Filter defect type"
              className="text-xs border border-[#D1D5DB] rounded-md px-2.5 py-1.5 bg-white text-[#374151] focus:outline-none focus:border-[#166534]"
            >
              <option value="all">All defect types</option>
              <option value="Whitespace">Whitespace ({issueCountsByType['Whitespace'] || 0})</option>
              <option value="Case Mismatch">Case Mismatch ({issueCountsByType['Case Mismatch'] || 0})</option>
              <option value="Date Format">Date Format ({issueCountsByType['Date Format'] || 0})</option>
              <option value="Numeric Text">Numeric Text ({issueCountsByType['Numeric Text'] || 0})</option>
              <option value="Missing Value">Missing Value ({issueCountsByType['Missing Value'] || 0})</option>
              <option value="Duplicate ID">Duplicate ID ({issueCountsByType['Duplicate ID'] || 0})</option>
            </select>
          )}
        </div>

        <div className="overflow-x-auto max-h-[400px] grid-scroll">
          {activeList === 'issues' && (
            <table className="w-full text-xs border-collapse">
              <thead className="bg-[#F9FAFB] sticky top-0 border-b border-[#E5E7EB] text-[#4B5563]">
                <tr>
                  <th className="text-left px-4 py-2.5 font-medium">Row</th>
                  <th className="text-left px-4 py-2.5 font-medium">Order ID</th>
                  <th className="text-left px-4 py-2.5 font-medium">Column</th>
                  <th className="text-left px-4 py-2.5 font-medium">Issue Type</th>
                  <th className="text-left px-4 py-2.5 font-medium">Raw Value</th>
                  <th className="text-left px-4 py-2.5 font-medium">Cleaned Output</th>
                  <th className="text-left px-4 py-2.5 font-medium">Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F3F4F6]">
                {visibleIssues.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-4 py-10 text-center text-[#6B7280]">
                      No issues found for the selected filter.
                    </td>
                  </tr>
                ) : (
                  visibleIssues.map((iss) => {
                    const fixed = rules[iss.ruleKey];
                    return (
                      <tr key={iss.id} className="hover:bg-[#F9FAFB] h-9">
                        <td className="px-4 py-2 font-mono tabular-nums text-[#6B7280]">#{iss.rowNum}</td>
                        <td className="px-4 py-2 font-mono text-[#111827] whitespace-nowrap">{iss.orderId}</td>
                        <td className="px-4 py-2 text-[#374151] whitespace-nowrap">{iss.label}</td>
                        <td className="px-4 py-2 text-[#374151] whitespace-nowrap">{iss.type}</td>
                        <td className="px-4 py-2 font-mono text-[#B91C1C] bg-[#FEF2F2]/60 whitespace-nowrap">{iss.rawValue}</td>
                        <td className="px-4 py-2 font-mono text-[#166534] bg-[#F0FDF4]/60 whitespace-nowrap">{iss.suggestedValue}</td>
                        <td className="px-4 py-2 whitespace-nowrap font-medium">
                          <span className={fixed ? 'text-[#166534]' : 'text-[#B45309]'}>
                            {fixed ? 'Repaired' : 'Unresolved'}
                          </span>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          )}

          {activeList === 'log' && (
            <table className="w-full text-xs border-collapse">
              <thead className="bg-[#F9FAFB] sticky top-0 border-b border-[#E5E7EB] text-[#4B5563]">
                <tr>
                  <th className="text-left px-4 py-2.5 font-medium">Row</th>
                  <th className="text-left px-4 py-2.5 font-medium">Order ID</th>
                  <th className="text-left px-4 py-2.5 font-medium">Field</th>
                  <th className="text-left px-4 py-2.5 font-medium">Transformation</th>
                  <th className="text-left px-4 py-2.5 font-medium">Before</th>
                  <th className="text-left px-4 py-2.5 font-medium">After</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F3F4F6]">
                {visibleLog.length === 0 ? (
                  <tr>
                    <td colSpan={6} className="px-4 py-10 text-center text-[#6B7280]">
                      Enable one or more cleaning rules above to generate transformation logs.
                    </td>
                  </tr>
                ) : (
                  visibleLog.map((entry, idx) => (
                    <tr key={`${entry.rowNum}-${entry.field}-${idx}`} className="hover:bg-[#F9FAFB] h-9">
                      <td className="px-4 py-2 font-mono tabular-nums text-[#6B7280]">#{entry.rowNum}</td>
                      <td className="px-4 py-2 font-mono text-[#111827] whitespace-nowrap">{entry.orderId}</td>
                      <td className="px-4 py-2 text-[#374151] whitespace-nowrap">{entry.field}</td>
                      <td className="px-4 py-2 text-[#4B5563] whitespace-nowrap">{entry.type}</td>
                      <td className="px-4 py-2 font-mono text-[#B91C1C] line-through decoration-[#FCA5A5] whitespace-nowrap">
                        {entry.before}
                      </td>
                      <td className="px-4 py-2 font-mono text-[#166534] font-medium whitespace-nowrap">
                        {entry.after}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          )}

          {activeList === 'raw' && (
            <table className="w-full text-xs border-collapse">
              <thead className="bg-[#F9FAFB] sticky top-0 border-b border-[#E5E7EB] text-[#4B5563]">
                <tr>
                  <th className="text-left px-3 py-2.5 font-medium">Row</th>
                  <th className="text-left px-3 py-2.5 font-medium">Order ID</th>
                  <th className="text-left px-3 py-2.5 font-medium">Order Date</th>
                  <th className="text-left px-3 py-2.5 font-medium">Customer</th>
                  <th className="text-left px-3 py-2.5 font-medium">Region</th>
                  <th className="text-left px-3 py-2.5 font-medium">Category</th>
                  <th className="text-left px-3 py-2.5 font-medium">Sales Rep</th>
                  <th className="text-right px-3 py-2.5 font-medium">Qty</th>
                  <th className="text-right px-3 py-2.5 font-medium">Unit Price</th>
                  <th className="text-right px-3 py-2.5 font-medium">Discount</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F3F4F6]">
                {rawRows.slice(0, 60).map((r, i) => {
                  const rowIssues = allIssues.filter((iss) => iss.rowNum === r.rowNum);
                  const badField = (f: keyof RawRecord) => rowIssues.some((iss) => iss.field === f);
                  return (
                    <tr key={`${r.orderId}-${i}`} className="hover:bg-[#F9FAFB] h-9">
                      <td className="px-3 py-2 font-mono tabular-nums text-[#6B7280]">{r.rowNum}</td>
                      <td className={`px-3 py-2 font-mono whitespace-nowrap ${badField('orderId') ? 'bg-[#FEF3C7] text-[#92400E] font-medium' : 'text-[#111827]'}`}>
                        {r.orderId}
                      </td>
                      <td className={`px-3 py-2 font-mono whitespace-nowrap ${badField('orderDate') ? 'bg-[#FEF2F2] text-[#991B1B]' : 'text-[#374151]'}`}>
                        {r.orderDate}
                      </td>
                      <td className={`px-3 py-2 whitespace-nowrap ${badField('customerName') ? 'bg-[#FEF2F2] text-[#991B1B]' : 'text-[#374151]'}`}>
                        {r.customerName}
                      </td>
                      <td className={`px-3 py-2 whitespace-nowrap ${badField('region') ? 'bg-[#FEF2F2] text-[#991B1B]' : 'text-[#374151]'}`}>
                        {r.region || '(blank)'}
                      </td>
                      <td className={`px-3 py-2 whitespace-nowrap ${badField('category') ? 'bg-[#FEF2F2] text-[#991B1B]' : 'text-[#374151]'}`}>
                        {r.category}
                      </td>
                      <td className={`px-3 py-2 whitespace-nowrap ${badField('salesRep') ? 'bg-[#FEF2F2] text-[#991B1B]' : 'text-[#374151]'}`}>
                        {r.salesRep || '(blank)'}
                      </td>
                      <td className="px-3 py-2 text-right font-mono tabular-nums text-[#374151]">{r.quantity}</td>
                      <td className={`px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap ${badField('unitPrice') ? 'bg-[#FEF2F2] text-[#991B1B]' : 'text-[#374151]'}`}>
                        {r.unitPrice}
                      </td>
                      <td className={`px-3 py-2 text-right font-mono tabular-nums whitespace-nowrap ${badField('discount') ? 'bg-[#FEF2F2] text-[#991B1B]' : 'text-[#374151]'}`}>
                        {r.discount || '(blank)'}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>
        {activeList === 'raw' && rawRows.length > 60 && (
          <div className="px-4 py-2.5 bg-[#F9FAFB] border-t border-[#E5E7EB] text-xs text-[#6B7280]">
            Showing first 60 of {rawRows.length} raw records. Export Excel workbook (.xlsx) to inspect all raw rows on Sheet <span className="font-mono">01_Raw_Data</span>.
          </div>
        )}
      </div>
    </div>
  );
}

function StatBox({
  label,
  value,
  sub,
  tone = 'neutral',
}: {
  label: string;
  value: string;
  sub: string;
  tone?: 'neutral' | 'positive' | 'warn';
}) {
  const cls =
    tone === 'positive'
      ? 'text-[#166534]'
      : tone === 'warn'
        ? 'text-[#B45309]'
        : 'text-[#111827]';
  return (
    <div className="px-5 py-4">
      <div className="text-xs font-medium text-[#6B7280]">{label}</div>
      <div className={`text-xl font-semibold font-mono tabular-nums mt-1 ${cls}`}>{value}</div>
      <div className="text-xs text-[#6B7280] mt-0.5">{sub}</div>
    </div>
  );
}
