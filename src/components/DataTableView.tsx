import { useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, ArrowUpDown, Download, Search } from 'lucide-react';
import type { CleanedRow } from '../types/workbook';
import { formatCurrency, formatPercent } from '../utils/analyticsEngine';

interface DataTableViewProps {
  rows: CleanedRow[];
  onExportCsv: () => void;
}

type SortKey =
  | 'orderId'
  | 'orderDate'
  | 'customerName'
  | 'region'
  | 'category'
  | 'salesRep'
  | 'quantity'
  | 'unitPrice'
  | 'discount'
  | 'netRevenue'
  | 'grossProfit'
  | 'profitMargin'
  | 'shipDays';

interface ColumnDef {
  key: keyof CleanedRow;
  label: string;
  excelCol: string;
  align: 'left' | 'right';
  sortable?: SortKey;
  group: 'core' | 'formula';
  formulaTemplate?: (r: number) => string;
}

const COLUMNS: ColumnDef[] = [
  { key: 'orderId', label: 'Order ID', excelCol: 'A', align: 'left', sortable: 'orderId', group: 'core' },
  { key: 'orderDate', label: 'Order Date', excelCol: 'B', align: 'left', sortable: 'orderDate', group: 'core' },
  { key: 'customerName', label: 'Customer', excelCol: 'D', align: 'left', sortable: 'customerName', group: 'core', formulaTemplate: (r) => `=PROPER(TRIM(D${r}))` },
  { key: 'region', label: 'Region', excelCol: 'F', align: 'left', sortable: 'region', group: 'core' },
  { key: 'channel', label: 'Channel', excelCol: 'G', align: 'left', group: 'core' },
  { key: 'category', label: 'Category', excelCol: 'H', align: 'left', sortable: 'category', group: 'core' },
  { key: 'salesRep', label: 'Sales Rep', excelCol: 'K', align: 'left', sortable: 'salesRep', group: 'core' },
  { key: 'quantity', label: 'Qty', excelCol: 'L', align: 'right', sortable: 'quantity', group: 'core' },
  { key: 'unitPrice', label: 'Unit Price', excelCol: 'M', align: 'right', sortable: 'unitPrice', group: 'core' },
  { key: 'discount', label: 'Discount', excelCol: 'O', align: 'right', sortable: 'discount', group: 'core' },
  { key: 'netRevenue', label: 'Net Revenue', excelCol: 'S', align: 'right', sortable: 'netRevenue', group: 'core', formulaTemplate: (r) => `=(L${r}*M${r})*(1-O${r})` },
  { key: 'grossProfit', label: 'Gross Profit', excelCol: 'U', align: 'right', sortable: 'grossProfit', group: 'core', formulaTemplate: (r) => `=S${r}-(L${r}*N${r})` },
  { key: 'profitMargin', label: 'Margin %', excelCol: 'V', align: 'right', sortable: 'profitMargin', group: 'core', formulaTemplate: (r) => `=IF(S${r}=0,0,U${r}/S${r})` },
  { key: 'orderTier', label: 'Order Tier', excelCol: 'W', align: 'left', group: 'formula', formulaTemplate: (r) => `=IFS(S${r}>=4000,"Enterprise",S${r}>=1200,"Mid-Market",TRUE,"SMB")` },
  { key: 'marginStatus', label: 'Margin Health', excelCol: 'X', align: 'left', group: 'formula', formulaTemplate: (r) => `=IFS(V${r}>=0.3,"Strong",V${r}>=0.16,"Healthy",TRUE,"At Risk")` },
  { key: 'discountRisk', label: 'Disc. Flag', excelCol: 'Y', align: 'left', group: 'formula', formulaTemplate: (r) => `=IF(O${r}>=0.18,"High Discount",IF(O${r}>=0.1,"Moderate","Standard"))` },
  { key: 'shipDays', label: 'Ship Days', excelCol: 'Z', align: 'right', sortable: 'shipDays', group: 'formula', formulaTemplate: (r) => `=DAYS(C${r},B${r})` },
  { key: 'quarter', label: 'Quarter', excelCol: 'AE', align: 'left', group: 'formula', formulaTemplate: (r) => `="Q"&ROUNDUP(MONTH(B${r})/3,0)` },
  { key: 'orderCode', label: 'Order Code', excelCol: 'AF', align: 'left', group: 'formula', formulaTemplate: (r) => `=LEFT(A${r},3)&"-"&UPPER(LEFT(F${r},2))&"-"&YEAR(B${r})` },
  { key: 'yearMonth', label: 'Year-Month', excelCol: 'AD', align: 'left', group: 'formula', formulaTemplate: (r) => `=TEXT(B${r},"yyyy-mm")` },
];

export function DataTableView({ rows, onExportCsv }: DataTableViewProps) {
  const [search, setSearch] = useState('');
  const [regionFilter, setRegionFilter] = useState('All');
  const [categoryFilter, setCategoryFilter] = useState('All');
  const [tierFilter, setTierFilter] = useState('All');
  const [quarterFilter, setQuarterFilter] = useState('All');
  const [sortKey, setSortKey] = useState<SortKey>('orderDate');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [showFormulaCols, setShowFormulaCols] = useState(true);

  // Conditional formatting toggles
  const [cfDataBars, setCfDataBars] = useState(true);
  const [cfMarginAlert, setCfMarginAlert] = useState(true);
  const [cfHighDiscount, setCfHighDiscount] = useState(true);
  const [cfTopTen, setCfTopTen] = useState(false);

  // Active cell for Excel-style formula bar
  const [selectedCell, setSelectedCell] = useState<{ rowIdx: number; col: ColumnDef }>(() => ({
    rowIdx: 0,
    col: COLUMNS[10], // Net Revenue
  }));

  const [page, setPage] = useState(0);
  const pageSize = 25;

  const regions = useMemo(() => ['All', ...Array.from(new Set(rows.map((r) => r.region))).sort()], [rows]);
  const categories = useMemo(() => ['All', ...Array.from(new Set(rows.map((r) => r.category))).sort()], [rows]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const out = rows.filter((r) => {
      if (regionFilter !== 'All' && r.region !== regionFilter) return false;
      if (categoryFilter !== 'All' && r.category !== categoryFilter) return false;
      if (tierFilter !== 'All' && r.orderTier !== tierFilter) return false;
      if (quarterFilter !== 'All' && r.quarter !== quarterFilter) return false;
      if (q) {
        const hay = `${r.orderId} ${r.customerName} ${r.productName} ${r.salesRep} ${r.region} ${r.category} ${r.orderCode}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    out.sort((a, b) => {
      const av = a[sortKey];
      const bv = b[sortKey];
      if (typeof av === 'number' && typeof bv === 'number') {
        return sortDir === 'asc' ? av - bv : bv - av;
      }
      return sortDir === 'asc'
        ? String(av).localeCompare(String(bv))
        : String(bv).localeCompare(String(av));
    });
    return out;
  }, [rows, search, regionFilter, categoryFilter, tierFilter, quarterFilter, sortKey, sortDir]);

  const maxRev = useMemo(
    () => filtered.reduce((m, r) => (r.netRevenue > m ? r.netRevenue : m), 1),
    [filtered]
  );

  const topTenThreshold = useMemo(() => {
    if (!filtered.length) return Infinity;
    const sorted = filtered.map((r) => r.netRevenue).sort((a, b) => b - a);
    return sorted[Math.max(0, Math.floor(sorted.length * 0.1) - 1)];
  }, [filtered]);

  const totals = useMemo(() => {
    let qty = 0;
    let rev = 0;
    let prof = 0;
    let discSum = 0;
    for (const r of filtered) {
      qty += r.quantity;
      rev += r.netRevenue;
      prof += r.grossProfit;
      discSum += r.discount;
    }
    return {
      qty,
      rev,
      prof,
      margin: rev > 0 ? prof / rev : 0,
      avgDisc: filtered.length > 0 ? discSum / filtered.length : 0,
    };
  }, [filtered]);

  const visibleColumns = showFormulaCols ? COLUMNS : COLUMNS.filter((c) => c.group === 'core');
  const totalPages = Math.max(1, Math.ceil(filtered.length / pageSize));
  const safePage = Math.min(page, totalPages - 1);
  const pageRows = filtered.slice(safePage * pageSize, (safePage + 1) * pageSize);

  const toggleSort = (key: SortKey) => {
    if (sortKey === key) setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setSortKey(key);
      setSortDir('desc');
    }
    setPage(0);
  };

  const resetFilters = () => {
    setSearch('');
    setRegionFilter('All');
    setCategoryFilter('All');
    setTierFilter('All');
    setQuarterFilter('All');
    setPage(0);
  };

  const activeRow = filtered[selectedCell.rowIdx] || filtered[0];
  const activeExcelRowNum = activeRow ? activeRow.rowNum : 2;
  const formulaBarText = selectedCell.col.formulaTemplate
    ? selectedCell.col.formulaTemplate(activeExcelRowNum)
    : activeRow
      ? String(activeRow[selectedCell.col.key])
      : '';

  return (
    <div className="space-y-4">
      {/* Header + Controls */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg px-5 py-4 space-y-3">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div>
            <h1 className="text-lg font-semibold text-[#111827]">
              Structured Table, Formulas & Conditional Formatting
            </h1>
            <p className="text-xs text-[#6B7280] mt-0.5 tabular-nums">
              Showing {filtered.length} of {rows.length} rows · Click any column header to sort · Click any cell to inspect its live Excel formula
            </p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setShowFormulaCols((v) => !v)}
              className={`px-3 py-1.5 text-xs font-medium rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                showFormulaCols
                  ? 'bg-[#F0FDF4] text-[#166534] border-[#BBF7D0]'
                  : 'bg-white text-[#374151] border-[#D1D5DB]'
              }`}
            >
              {showFormulaCols ? 'Hide Derived Formula Cols' : 'Show Derived Formula Cols'}
            </button>
            <button
              type="button"
              onClick={onExportCsv}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#374151] bg-white border border-[#D1D5DB] rounded-md hover:bg-[#F9FAFB] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              Export CSV
            </button>
          </div>
        </div>

        {/* Search & Multi-Filters */}
        <div className="flex flex-wrap items-center gap-2.5 pt-2 border-t border-[#F3F4F6]">
          <div className="relative flex-1 min-w-[200px] max-w-xs">
            <Search className="w-3.5 h-3.5 text-[#9CA3AF] absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => {
                setSearch(e.target.value);
                setPage(0);
              }}
              placeholder="Search order ID, customer, rep..."
              className="w-full pl-8 pr-3 py-1.5 text-xs border border-[#D1D5DB] rounded-md bg-white text-[#111827] placeholder-[#9CA3AF] focus:outline-none focus:border-[#166534]"
            />
          </div>
          <select
            value={regionFilter}
            onChange={(e) => { setRegionFilter(e.target.value); setPage(0); }}
            aria-label="Filter by region"
            className="text-xs border border-[#D1D5DB] rounded-md px-2.5 py-1.5 bg-white text-[#374151]"
          >
            {regions.map((r) => <option key={r} value={r}>{r === 'All' ? 'All Regions' : r}</option>)}
          </select>
          <select
            value={categoryFilter}
            onChange={(e) => { setCategoryFilter(e.target.value); setPage(0); }}
            aria-label="Filter by category"
            className="text-xs border border-[#D1D5DB] rounded-md px-2.5 py-1.5 bg-white text-[#374151]"
          >
            {categories.map((c) => <option key={c} value={c}>{c === 'All' ? 'All Categories' : c}</option>)}
          </select>
          <select
            value={tierFilter}
            onChange={(e) => { setTierFilter(e.target.value); setPage(0); }}
            aria-label="Filter by order tier"
            className="text-xs border border-[#D1D5DB] rounded-md px-2.5 py-1.5 bg-white text-[#374151]"
          >
            <option value="All">All Tiers</option>
            <option value="Enterprise">Enterprise (&gt;=$4K)</option>
            <option value="Mid-Market">Mid-Market ($1.2K–$4K)</option>
            <option value="SMB">SMB (&lt;$1.2K)</option>
          </select>
          <select
            value={quarterFilter}
            onChange={(e) => { setQuarterFilter(e.target.value); setPage(0); }}
            aria-label="Filter by quarter"
            className="text-xs border border-[#D1D5DB] rounded-md px-2.5 py-1.5 bg-white text-[#374151]"
          >
            <option value="All">All Quarters</option>
            <option value="Q1">Q1</option>
            <option value="Q2">Q2</option>
            <option value="Q3">Q3</option>
            <option value="Q4">Q4</option>
          </select>
          {(search || regionFilter !== 'All' || categoryFilter !== 'All' || tierFilter !== 'All' || quarterFilter !== 'All') && (
            <button
              type="button"
              onClick={resetFilters}
              className="text-xs font-medium text-[#166534] hover:underline px-1 cursor-pointer"
            >
              Clear filters
            </button>
          )}
        </div>

        {/* Conditional Formatting Toolbar */}
        <div className="flex flex-wrap items-center gap-x-5 gap-y-2 pt-2 border-t border-[#F3F4F6] text-xs">
          <span className="font-medium text-[#4B5563]">Conditional Formatting:</span>
          <CfToggle checked={cfDataBars} onChange={setCfDataBars} label="Revenue Data Bars" />
          <CfToggle checked={cfMarginAlert} onChange={setCfMarginAlert} label="Margin Health Rules (<16% At Risk)" />
          <CfToggle checked={cfHighDiscount} onChange={setCfHighDiscount} label="Flag High Discounts (>=18%)" />
          <CfToggle checked={cfTopTen} onChange={setCfTopTen} label="Highlight Top 10% Orders" />
        </div>
      </div>

      {/* Live Excel Formula Bar */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg flex items-center overflow-hidden text-xs">
        <div className="px-3 py-2 bg-[#F9FAFB] border-r border-[#E5E7EB] font-mono font-semibold text-[#374151] min-w-[68px] text-center">
          {selectedCell.col.excelCol}{activeExcelRowNum}
        </div>
        <div className="px-2.5 py-2 bg-[#F9FAFB] border-r border-[#E5E7EB] font-mono italic text-[#6B7280]">
          fx
        </div>
        <div className="px-3 py-2 font-mono text-[#166534] truncate flex-1">
          {formulaBarText}
        </div>
        <div className="px-3 py-2 text-[#6B7280] border-l border-[#E5E7EB] hidden md:block whitespace-nowrap shrink-0">
          {selectedCell.col.label} · Sheet <span className="font-mono">02_Cleaned_Data</span>
        </div>
      </div>

      {/* High-Density Data Grid */}
      <div className="bg-white border border-[#E5E7EB] rounded-lg overflow-hidden">
        <div className="overflow-x-auto grid-scroll">
          <table className="w-full text-xs border-collapse">
            <thead className="bg-[#F9FAFB] border-b border-[#E5E7EB] text-[#374151]">
              <tr>
                <th className="px-2.5 py-2 text-center font-mono text-[#9CA3AF] border-r border-[#E5E7EB] w-10">#</th>
                {visibleColumns.map((col) => {
                  const isSorted = col.sortable && sortKey === col.sortable;
                  return (
                    <th
                      key={col.key}
                      className={`px-3 py-2 font-medium border-r border-[#F3F4F6] last:border-r-0 whitespace-nowrap ${
                        col.align === 'right' ? 'text-right' : 'text-left'
                      } ${col.group === 'formula' ? 'bg-[#F0FDF4]/60 text-[#14532D]' : ''}`}
                    >
                      {col.sortable ? (
                        <button
                          type="button"
                          onClick={() => toggleSort(col.sortable!)}
                          className={`inline-flex items-center gap-1 cursor-pointer hover:text-[#111827] ${
                            col.align === 'right' ? 'flex-row-reverse' : ''
                          }`}
                        >
                          <span>{col.label}</span>
                          {isSorted ? (
                            sortDir === 'asc' ? <ArrowUp className="w-3 h-3 text-[#166534]" /> : <ArrowDown className="w-3 h-3 text-[#166534]" />
                          ) : (
                            <ArrowUpDown className="w-3 h-3 text-[#9CA3AF]" />
                          )}
                        </button>
                      ) : (
                        <span>{col.label}</span>
                      )}
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody className="divide-y divide-[#F3F4F6]">
              {pageRows.length === 0 ? (
                <tr>
                  <td colSpan={visibleColumns.length + 1} className="px-4 py-12 text-center text-[#6B7280]">
                    No rows match the active filters.
                  </td>
                </tr>
              ) : (
                pageRows.map((row, pIdx) => {
                  const globalIdx = safePage * pageSize + pIdx;
                  const isTopOrder = cfTopTen && row.netRevenue >= topTenThreshold;
                  return (
                    <tr
                      key={`${row.orderId}-${row.rowNum}`}
                      className={`h-[38px] transition-colors ${
                        isTopOrder ? 'bg-[#F0FDF4]/70 hover:bg-[#DCFCE7]/50' : 'hover:bg-[#F9FAFB]'
                      }`}
                    >
                      <td className="px-2.5 py-1.5 text-center font-mono tabular-nums text-[#9CA3AF] bg-[#F9FAFB]/60 border-r border-[#E5E7EB]">
                        {row.rowNum}
                      </td>
                      {visibleColumns.map((col) => {
                        const isSelected =
                          selectedCell.rowIdx === globalIdx && selectedCell.col.key === col.key;
                        return (
                          <td
                            key={col.key}
                            onClick={() => setSelectedCell({ rowIdx: globalIdx, col })}
                            className={`px-3 py-1.5 border-r border-[#F3F4F6] last:border-r-0 whitespace-nowrap cursor-pointer ${
                              col.align === 'right' ? 'text-right font-mono tabular-nums' : 'text-left'
                            } ${isSelected ? 'outline-2 -outline-offset-2 outline-[#166534] bg-[#F0FDF4]' : ''} ${
                              getCellToneClass(row, col.key, cfMarginAlert, cfHighDiscount)
                            }`}
                          >
                            {renderCellContent(row, col.key, cfDataBars, maxRev)}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })
              )}
            </tbody>
            {/* Excel Table Totals Row (SUBTOTAL(9,...)) */}
            <tfoot className="bg-[#F9FAFB] border-t-2 border-[#D1D5DB] font-semibold text-[#111827]">
              <tr className="h-10">
                <td className="px-2.5 py-2 text-center font-mono text-[#6B7280] border-r border-[#E5E7EB]">Σ</td>
                {visibleColumns.map((col, idx) => {
                  let text = '';
                  if (idx === 0) text = `SUBTOTAL (${filtered.length})`;
                  else if (col.key === 'quantity') text = totals.qty.toLocaleString('en-US');
                  else if (col.key === 'discount') text = formatPercent(totals.avgDisc);
                  else if (col.key === 'netRevenue') text = formatCurrency(totals.rev, 0);
                  else if (col.key === 'grossProfit') text = formatCurrency(totals.prof, 0);
                  else if (col.key === 'profitMargin') text = formatPercent(totals.margin);
                  return (
                    <td
                      key={col.key}
                      className={`px-3 py-2 whitespace-nowrap border-r border-[#F3F4F6] last:border-r-0 ${
                        col.align === 'right' ? 'text-right font-mono tabular-nums' : 'text-left'
                      }`}
                    >
                      {text}
                    </td>
                  );
                })}
              </tr>
            </tfoot>
          </table>
        </div>

        {/* Pagination */}
        <div className="px-4 py-2.5 bg-[#F9FAFB] border-t border-[#E5E7EB] flex items-center justify-between text-xs text-[#4B5563]">
          <span className="tabular-nums">
            Rows {filtered.length === 0 ? 0 : safePage * pageSize + 1}–{Math.min((safePage + 1) * pageSize, filtered.length)} of {filtered.length}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={safePage === 0}
              onClick={() => setPage((p) => Math.max(0, p - 1))}
              className="px-2.5 py-1 border border-[#D1D5DB] rounded bg-white disabled:opacity-40 hover:bg-[#F3F4F6] cursor-pointer"
            >
              Previous
            </button>
            <span className="font-mono tabular-nums">
              {safePage + 1} / {totalPages}
            </span>
            <button
              type="button"
              disabled={safePage >= totalPages - 1}
              onClick={() => setPage((p) => Math.min(totalPages - 1, p + 1))}
              className="px-2.5 py-1 border border-[#D1D5DB] rounded bg-white disabled:opacity-40 hover:bg-[#F3F4F6] cursor-pointer"
            >
              Next
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

function CfToggle({
  checked,
  onChange,
  label,
}: {
  checked: boolean;
  onChange: (v: boolean) => void;
  label: string;
}) {
  return (
    <label className="inline-flex items-center gap-1.5 text-[#374151] cursor-pointer select-none">
      <input
        type="checkbox"
        checked={checked}
        onChange={(e) => onChange(e.target.checked)}
        className="accent-[#166534] w-3.5 h-3.5 rounded cursor-pointer"
      />
      <span>{label}</span>
    </label>
  );
}

function getCellToneClass(
  row: CleanedRow,
  key: keyof CleanedRow,
  cfMarginAlert: boolean,
  cfHighDiscount: boolean
): string {
  if (cfHighDiscount && key === 'discount' && row.discount >= 0.18) {
    return 'bg-[#FEF3C7] text-[#92400E] font-semibold';
  }
  if (cfHighDiscount && key === 'discountRisk' && row.discountRisk === 'High Discount') {
    return 'text-[#92400E] font-medium';
  }
  if (cfMarginAlert && (key === 'profitMargin' || key === 'marginStatus')) {
    if (row.marginStatus === 'At Risk') return 'bg-[#FEF2F2] text-[#991B1B] font-semibold';
    if (row.marginStatus === 'Strong') return 'bg-[#F0FDF4] text-[#166534] font-medium';
  }
  return 'text-[#1F2937]';
}

function renderCellContent(
  row: CleanedRow,
  key: keyof CleanedRow,
  cfDataBars: boolean,
  maxRev: number
) {
  if (key === 'netRevenue') {
    const pct = Math.min(100, Math.max(4, (row.netRevenue / maxRev) * 100));
    if (!cfDataBars) return formatCurrency(row.netRevenue, 2);
    return (
      <div className="relative min-w-[96px]">
        <div
          className="absolute inset-y-0 left-0 bg-[#DCFCE7] rounded-[2px] -z-0"
          style={{ width: `${pct}%` }}
        />
        <span className="relative z-10">{formatCurrency(row.netRevenue, 2)}</span>
      </div>
    );
  }
  if (key === 'unitPrice' || key === 'grossProfit') {
    return formatCurrency(Number(row[key]), 2);
  }
  if (key === 'discount' || key === 'profitMargin') {
    return formatPercent(Number(row[key]));
  }
  if (key === 'orderId' || key === 'orderCode' || key === 'yearMonth' || key === 'orderDate') {
    return <span className="font-mono">{String(row[key])}</span>;
  }
  if (key === 'quantity' || key === 'shipDays') {
    return String(row[key]);
  }
  return String(row[key]);
}
