import { useEffect, useMemo, useRef, useState } from 'react';
import {
  BarChart3,
  Download,
  FileSpreadsheet,
  FunctionSquare,
  LayoutDashboard,
  Lightbulb,
  Menu,
  SlidersHorizontal,
  Table2,
  Upload,
  X,
} from 'lucide-react';
import type {
  CleaningRules,
  CustomNote,
  DatasetId,
  DatasetMeta,
  NavTab,
  RawRecord,
} from './types/workbook';
import {
  DATASET_CATALOG,
  INITIAL_DATASETS,
  parseUploadedSpreadsheet,
} from './data/datasets';
import {
  DEFAULT_CLEANING_RULES,
  runCleaningPipeline,
} from './utils/cleaningEngine';
import {
  computeSummaryMetrics,
  generateBusinessInsights,
} from './utils/analyticsEngine';
import { exportCleanedCsv, exportExcelWorkbook } from './utils/excelExporter';
import { SummaryView } from './components/SummaryView';
import { CleaningView } from './components/CleaningView';
import { DataTableView } from './components/DataTableView';
import { FormulaLabView } from './components/FormulaLabView';
import { PivotView } from './components/PivotView';
import { InsightsView } from './components/InsightsView';

const NAV_ITEMS: Array<{
  id: NavTab;
  label: string;
  sheet: string;
  icon: typeof LayoutDashboard;
}> = [
  { id: 'summary', label: 'Summary Report', sheet: 'Overview', icon: LayoutDashboard },
  { id: 'cleaning', label: 'Raw & Cleaning', sheet: '01 → 02', icon: SlidersHorizontal },
  { id: 'table', label: 'Table & Formulas', sheet: '02_Cleaned', icon: Table2 },
  { id: 'formulas', label: 'Formula Lab', sheet: '03_Summary', icon: FunctionSquare },
  { id: 'pivot', label: 'Pivot & Charts', sheet: '04_Pivot', icon: BarChart3 },
  { id: 'insights', label: 'Business Insights', sheet: '05_Insights', icon: Lightbulb },
];

const NOTES_STORAGE_KEY = 'ledgersheet_custom_notes_v1';

export default function App() {
  const [activeTab, setActiveTab] = useState<NavTab>('summary');
  const [datasetId, setDatasetId] = useState<DatasetId>('northwind');
  const [customRaw, setCustomRaw] = useState<RawRecord[]>([]);
  const [customMeta, setCustomMeta] = useState<DatasetMeta | null>(null);
  const [rules, setRules] = useState<CleaningRules>({ ...DEFAULT_CLEANING_RULES });
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [toast, setToast] = useState<{ msg: string; kind: 'ok' | 'err' } | null>(null);
  const [customNotes, setCustomNotes] = useState<CustomNote[]>(() => {
    try {
      const saved = localStorage.getItem(NOTES_STORAGE_KEY);
      if (saved) return JSON.parse(saved);
    } catch {
      // ignore storage errors
    }
    return [];
  });

  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    try {
      localStorage.setItem(NOTES_STORAGE_KEY, JSON.stringify(customNotes));
    } catch {
      // ignore storage errors
    }
  }, [customNotes]);

  const showToast = (msg: string, kind: 'ok' | 'err' = 'ok') => {
    setToast({ msg, kind });
    window.setTimeout(() => setToast(null), 3200);
  };

  const activeMeta: DatasetMeta = useMemo(() => {
    if (datasetId === 'custom' && customMeta) return customMeta;
    return DATASET_CATALOG[datasetId === 'horizon' ? 'horizon' : 'northwind'];
  }, [datasetId, customMeta]);

  const rawRows: RawRecord[] = useMemo(() => {
    if (datasetId === 'custom' && customRaw.length) return customRaw;
    return INITIAL_DATASETS[datasetId === 'horizon' ? 'horizon' : 'northwind'];
  }, [datasetId, customRaw]);

  const pipeline = useMemo(
    () => runCleaningPipeline(rawRows, rules),
    [rawRows, rules]
  );

  const metrics = useMemo(
    () => computeSummaryMetrics(pipeline.cleanedRows),
    [pipeline.cleanedRows]
  );

  const insights = useMemo(
    () =>
      generateBusinessInsights(
        pipeline.cleanedRows,
        metrics,
        pipeline.allIssues.length,
        pipeline.removedDuplicates
      ),
    [pipeline.cleanedRows, metrics, pipeline.allIssues.length, pipeline.removedDuplicates]
  );

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = await parseUploadedSpreadsheet(file);
      setCustomRaw(parsed.records);
      setCustomMeta(parsed.meta);
      setDatasetId('custom');
      setRules({ ...DEFAULT_CLEANING_RULES });
      setActiveTab('cleaning');
      showToast(`Imported ${parsed.records.length} rows from ${file.name}`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Unable to parse spreadsheet file.', 'err');
    } finally {
      e.target.value = '';
    }
  };

  const handleExportWorkbook = () => {
    try {
      exportExcelWorkbook({
        meta: activeMeta,
        rawRows,
        cleanedRows: pipeline.cleanedRows,
        insights,
        customNotes,
        removedDuplicates: pipeline.removedDuplicates,
        totalIssues: pipeline.allIssues.length,
      });
      showToast(`Exported 5-sheet workbook with live Excel formulas (.xlsx)`);
    } catch {
      showToast('Export failed. Please try again.', 'err');
    }
  };

  const handleExportCsv = () => {
    exportCleanedCsv(activeMeta, pipeline.cleanedRows);
    showToast('Exported cleaned table as CSV');
  };

  const handleAddNote = (note: Omit<CustomNote, 'id' | 'createdAt'>) => {
    const entry: CustomNote = {
      ...note,
      id: `note-${Date.now()}`,
      createdAt: new Date().toISOString().slice(0, 10),
    };
    setCustomNotes((prev) => [entry, ...prev]);
    showToast('Note saved to Executive Insights');
  };

  const handleDeleteNote = (id: string) => {
    setCustomNotes((prev) => prev.filter((n) => n.id !== id));
  };

  const activeNavLabel = NAV_ITEMS.find((n) => n.id === activeTab)?.label || 'Summary Report';

  const selectTab = (tab: NavTab) => {
    setActiveTab(tab);
    setMobileMenuOpen(false);
  };

  return (
    <div className="min-h-screen flex bg-[#F6F7F9] text-[#111827]">
      {/* Hidden File Input for CSV / XLSX Upload */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={handleFileUpload}
      />

      {/* Mobile Sidebar Overlay */}
      {mobileMenuOpen && (
        <div
          className="fixed inset-0 bg-black/30 z-40 lg:hidden"
          onClick={() => setMobileMenuOpen(false)}
        />
      )}

      {/* Left Persistent Sidebar */}
      <aside
        className={`fixed lg:sticky top-0 left-0 z-50 lg:z-20 h-screen w-[256px] bg-white border-r border-[#E5E7EB] flex flex-col shrink-0 transition-transform duration-200 ${
          mobileMenuOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'
        }`}
      >
        {/* Brand */}
        <div className="h-14 px-5 border-b border-[#E5E7EB] flex items-center justify-between gap-2 shrink-0">
          <div className="flex items-center gap-2 min-w-0">
            <FileSpreadsheet className="w-5 h-5 text-[#166534] shrink-0" strokeWidth={2} />
            <span className="font-display text-base font-bold tracking-tight text-[#111827] whitespace-nowrap">
              LedgerSheet
            </span>
          </div>
          <button
            type="button"
            onClick={() => setMobileMenuOpen(false)}
            className="lg:hidden p-1 text-[#6B7280] hover:text-[#111827]"
            aria-label="Close navigation"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Dataset Switcher */}
        <div className="px-4 py-4 border-b border-[#E5E7EB] space-y-2.5">
          <label htmlFor="dataset-select" className="block text-xs font-medium text-[#6B7280]">
            Active Dataset
          </label>
          <select
            id="dataset-select"
            value={datasetId}
            onChange={(e) => {
              const next = e.target.value as DatasetId;
              setDatasetId(next);
              setRules({ ...DEFAULT_CLEANING_RULES });
            }}
            className="w-full text-xs font-medium border border-[#D1D5DB] rounded-md px-2.5 py-2 bg-white text-[#111827] focus:outline-none focus:border-[#166534]"
          >
            <option value="northwind">Northwind Retail Sales (184)</option>
            <option value="horizon">Horizon SaaS Renewals (122)</option>
            {customMeta && (
              <option value="custom">{customMeta.shortName} ({customRaw.length})</option>
            )}
          </select>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#374151] bg-[#F9FAFB] border border-[#D1D5DB] rounded-md hover:bg-[#F3F4F6] transition-colors cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5" />
            Import CSV or Excel
          </button>
        </div>

        {/* Workbook Sheet Navigation */}
        <nav className="flex-1 overflow-y-auto px-3 py-4 space-y-1">
          <div className="px-2 pb-1.5 text-xs font-medium text-[#6B7280]">
            Workbook Sheets
          </div>
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const active = activeTab === item.id;
            const showOpenDefects = item.id === 'cleaning' && pipeline.unresolvedIssues > 0;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => selectTab(item.id)}
                className={`w-full flex items-center justify-between gap-2 px-3 py-2 rounded-md text-xs font-medium transition-colors cursor-pointer ${
                  active
                    ? 'bg-[#F0FDF4] text-[#166534]'
                    : 'text-[#374151] hover:bg-[#F3F4F6] hover:text-[#111827]'
                }`}
              >
                <span className="flex items-center gap-2.5 min-w-0">
                  <Icon className={`w-4 h-4 shrink-0 ${active ? 'text-[#166534]' : 'text-[#6B7280]'}`} />
                  <span className="truncate whitespace-nowrap">{item.label}</span>
                </span>
                <span
                  className={`font-mono text-[11px] shrink-0 tabular-nums ${
                    showOpenDefects ? 'text-[#B45309] font-semibold' : active ? 'text-[#166534]' : 'text-[#9CA3AF]'
                  }`}
                >
                  {showOpenDefects ? `${pipeline.unresolvedIssues}!` : item.sheet}
                </span>
              </button>
            );
          })}
        </nav>

        {/* Export Guide Footer */}
        <div className="p-4 border-t border-[#E5E7EB] bg-[#F9FAFB] space-y-1.5 text-xs">
          <div className="font-semibold text-[#111827]">5-Sheet Excel Export</div>
          <p className="text-[#6B7280] leading-relaxed">
            Includes live <span className="font-mono text-[#374151]">IF</span>, <span className="font-mono text-[#374151]">SUMIFS</span>, <span className="font-mono text-[#374151]">COUNTIFS</span>, <span className="font-mono text-[#374151]">TEXT</span>, and date formulas.
          </p>
        </div>
      </aside>

      {/* Main Content Area */}
      <div className="flex-1 flex flex-col min-w-0">
        {/* Clean Contextual Top Bar */}
        <header className="sticky top-0 z-10 h-14 bg-white border-b border-[#E5E7EB] px-4 lg:px-6 flex items-center justify-between gap-4 no-print">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="lg:hidden p-1.5 -ml-1.5 text-[#374151] hover:bg-[#F3F4F6] rounded-md"
              aria-label="Open navigation"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="flex items-center gap-2 text-xs sm:text-sm min-w-0 truncate">
              <span className="text-[#6B7280] whitespace-nowrap shrink-0 hidden sm:inline">
                {activeMeta.shortName}
              </span>
              <span className="text-[#D1D5DB] hidden sm:inline" aria-hidden="true">/</span>
              <span className="font-semibold text-[#111827] truncate whitespace-nowrap">
                {activeNavLabel}
              </span>
            </div>
          </div>

          <button
            type="button"
            onClick={handleExportWorkbook}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#166534] rounded-md hover:bg-[#14532D] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            Export Excel (.xlsx)
          </button>
        </header>

        {/* Workspace Viewport */}
        <main className="flex-1 p-4 lg:p-6 max-w-[1440px] w-full mx-auto">
          {activeTab === 'summary' && (
            <SummaryView
              meta={activeMeta}
              rawCount={rawRows.length}
              cleanedRows={pipeline.cleanedRows}
              totalIssues={pipeline.allIssues.length}
              unresolvedIssues={pipeline.unresolvedIssues}
              removedDuplicates={pipeline.removedDuplicates}
              onNavigate={selectTab}
            />
          )}

          {activeTab === 'cleaning' && (
            <CleaningView
              rawRows={rawRows}
              rules={rules}
              onChangeRules={setRules}
              allIssues={pipeline.allIssues}
              auditLog={pipeline.auditLog}
              removedDuplicates={pipeline.removedDuplicates}
              cleanedCount={pipeline.cleanedRows.length}
            />
          )}

          {activeTab === 'table' && (
            <DataTableView
              rows={pipeline.cleanedRows}
              onExportCsv={handleExportCsv}
            />
          )}

          {activeTab === 'formulas' && (
            <FormulaLabView rows={pipeline.cleanedRows} />
          )}

          {activeTab === 'pivot' && (
            <PivotView rows={pipeline.cleanedRows} />
          )}

          {activeTab === 'insights' && (
            <InsightsView
              meta={activeMeta}
              insights={insights}
              customNotes={customNotes}
              onAddNote={handleAddNote}
              onDeleteNote={handleDeleteNote}
              onNavigate={selectTab}
              unresolvedIssues={pipeline.unresolvedIssues}
            />
          )}
        </main>
      </div>

      {/* Subtle Feedback Toast */}
      {toast && (
        <div
          role="status"
          className={`fixed bottom-5 right-5 z-50 px-4 py-2.5 rounded-md border text-xs font-medium shadow-md no-print ${
            toast.kind === 'err'
              ? 'bg-[#FEF2F2] border-[#FECACA] text-[#991B1B]'
              : 'bg-[#111827] border-[#1F2937] text-white'
          }`}
        >
          {toast.msg}
        </div>
      )}
    </div>
  );
}
