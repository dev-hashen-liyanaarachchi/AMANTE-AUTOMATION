import React, { useState, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import {
  FileSpreadsheet,
  Upload,
  Play,
  Download,
  Copy,
  Check,
  CheckCircle2,
  AlertTriangle,
  Search,
  Filter,
  Layers,
  ChevronLeft,
  ChevronRight,
  RotateCcw,
  Sparkles,
  ArrowRight,
  TrendingUp,
  AlertCircle,
  Truck,
  Package,
  Boxes,
  ClipboardList,
  Eye,
  FileDown,
  Info,
  Tag,
  CheckSquare,
  Square,
  Hash,
  Plus,
} from 'lucide-react';
import {
  GdnReconConfig,
  InvRecord,
  IfsRecord,
  GdnReconRow,
  GdnReconResult,
  parseInventoryReport,
  parseIfsTransactions,
  executeGdnReconciliation,
  exportGdnReconciliationWorkbook,
  copyGdnReconSummary,
  cleanPoNumber,
} from '../lib/gdnReconciliationEngine';

interface RanjanasGdnReconciliationViewProps {
  isDark: boolean;
}

export const RanjanasGdnReconciliationView: React.FC<RanjanasGdnReconciliationViewProps> = ({ isDark }) => {
  // --------------------------------------------------------------------------
  // State: Uploaded Files & Raw Data
  // --------------------------------------------------------------------------
  const [invFile, setInvFile] = useState<File | null>(null);
  const [ifsFile, setIfsFile] = useState<File | null>(null);

  const [allInvRecords, setAllInvRecords] = useState<InvRecord[]>([]);
  const [allIfsRecords, setAllIfsRecords] = useState<IfsRecord[]>([]);

  const [availablePos, setAvailablePos] = useState<{ po: string; cleanPo: string; rowCount: number; totalQty: number }[]>([]);
  const [availableTasks, setAvailableTasks] = useState<{ task: string; rawNote: string; rowCount: number; totalQty: number }[]>([]);

  // --------------------------------------------------------------------------
  // State: Filter Inputs & Multi-Select Helpers
  // --------------------------------------------------------------------------
  const [poInput, setPoInput] = useState<string>('');
  const [taskInput, setTaskInput] = useState<string>('');

  // Selected POs array derived from poInput
  const selectedPosList = useMemo(() => {
    return poInput
      .split(/[\s,;\n]+/)
      .map(p => cleanPoNumber(p))
      .filter(p => p.length > 0);
  }, [poInput]);

  // Selected Tasks array derived from taskInput
  const selectedTasksList = useMemo(() => {
    return taskInput
      .split(/[\s,;\n]+/)
      .map(t => t.trim())
      .filter(t => t.length > 0);
  }, [taskInput]);

  // Toggle PO in poInput
  const togglePo = (cleanPo: string) => {
    const list = [...selectedPosList];
    const idx = list.indexOf(cleanPo);
    if (idx !== -1) {
      list.splice(idx, 1);
    } else {
      list.push(cleanPo);
    }
    setPoInput(list.join(', '));
  };

  // Toggle Task in taskInput
  const toggleTask = (taskId: string) => {
    const list = [...selectedTasksList];
    const idx = list.indexOf(taskId);
    if (idx !== -1) {
      list.splice(idx, 1);
    } else {
      list.push(taskId);
    }
    setTaskInput(list.join(', '));
  };

  // --------------------------------------------------------------------------
  // State: Reconciliation Processing & Output
  // --------------------------------------------------------------------------
  const [isProcessing, setIsProcessing] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [copiedSummary, setCopiedSummary] = useState<boolean>(false);
  const [reconResult, setReconResult] = useState<GdnReconResult | null>(null);

  // Table view & pagination
  const [activeTab, setActiveTab] = useState<'ALL' | 'MATCHED' | 'ISSUES'>('ALL');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [page, setPage] = useState<number>(1);
  const [pageSize, setPageSize] = useState<number>(50);

  // Notification Toast
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'error' | 'info' } | null>(null);

  const invInputRef = useRef<HTMLInputElement>(null);
  const ifsInputRef = useRef<HTMLInputElement>(null);

  const notify = (type: 'success' | 'error' | 'info', message: string) => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 4000);
  };

  // Helper to parse uploaded Excel / CSV files to 2D array
  const parseFileToRows = async (file: File): Promise<any[][]> => {
    const data = await file.arrayBuffer();
    const wb = XLSX.read(data, { type: 'array', cellDates: true });
    const firstSheet = wb.Sheets[wb.SheetNames[0]];
    return XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
  };

  // --------------------------------------------------------------------------
  // File Upload Handlers
  // --------------------------------------------------------------------------

  // 1. Inventory Report Upload
  const handleInvUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    setInvFile(file);

    try {
      const rows = await parseFileToRows(file);
      const { records, availablePos: pos } = parseInventoryReport(rows);
      setAllInvRecords(records);
      setAvailablePos(pos);

      // Auto-populate PO input if top PO has significant volume and input is empty
      if (!poInput && pos.length > 0) {
        setPoInput(pos[0].cleanPo);
      }

      notify('success', `Loaded Inventory Report (${records.length.toLocaleString()} items, ${pos.length} unique POs).`);
    } catch (err: any) {
      notify('error', `Failed reading Inventory Report: ${err.message}`);
    }
  };

  // 2. IFS Transactions History Upload
  const handleIfsUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    setIfsFile(file);

    try {
      const rows = await parseFileToRows(file);
      const { records, availableTasks: tasks } = parseIfsTransactions(rows);
      setAllIfsRecords(records);
      setAvailableTasks(tasks);

      // Auto-populate Transport Task input if top task is present and input is empty
      if (!taskInput && tasks.length > 0) {
        setTaskInput(tasks[0].task);
      }

      notify('success', `Loaded IFS Transactions (${records.length.toLocaleString()} rows, ${tasks.length} transport tasks).`);
    } catch (err: any) {
      notify('error', `Failed reading IFS Transactions: ${err.message}`);
    }
  };

  // --------------------------------------------------------------------------
  // Reconciliation Execution
  // --------------------------------------------------------------------------

  const handleRunReconciliation = () => {
    if (allInvRecords.length === 0) {
      notify('error', 'Please upload Current Inventory Report first.');
      return;
    }
    if (allIfsRecords.length === 0) {
      notify('error', 'Please upload IFS Transaction History first.');
      return;
    }

    setIsProcessing(true);

    setTimeout(() => {
      try {
        // Parse multiple POs if separated by comma, space, or newline
        const parsedPos = poInput
          .split(/[\s,;\n]+/)
          .map(p => cleanPoNumber(p))
          .filter(p => p.length > 0);

        // Parse multiple Task IDs if separated by comma, space, or newline
        const parsedTasks = taskInput
          .split(/[\s,;\n]+/)
          .map(t => t.trim())
          .filter(t => t.length > 0);

        const config: GdnReconConfig = {
          poNumbers: parsedPos,
          transportTasks: parsedTasks,
        };

        const result = executeGdnReconciliation(allInvRecords, allIfsRecords, config);
        setReconResult(result);
        setPage(1);
        setActiveTab('ALL');

        if (result.summary.issueSkusCount === 0) {
          notify('success', `Reconciliation Complete: All ${result.summary.totalUniqueSkus} SKUs matched with 100% precision!`);
        } else {
          notify('info', `Reconciliation Complete: ${result.summary.matchedSkusCount} matched, ${result.summary.issueSkusCount} discrepancies found.`);
        }
      } catch (err: any) {
        console.error('Reconciliation error:', err);
        notify('error', `Reconciliation failed: ${err.message}`);
      } finally {
        setIsProcessing(false);
      }
    }, 80);
  };

  // Reset All
  const handleReset = () => {
    if (window.confirm('Reset all uploaded files and reconciliation results?')) {
      setInvFile(null);
      setIfsFile(null);
      setAllInvRecords([]);
      setAllIfsRecords([]);
      setAvailablePos([]);
      setAvailableTasks([]);
      setPoInput('');
      setTaskInput('');
      setReconResult(null);
      setPage(1);
      setSearchQuery('');
      if (invInputRef.current) invInputRef.current.value = '';
      if (ifsInputRef.current) ifsInputRef.current.value = '';
      notify('info', 'GDN Reconciliation workspace reset.');
    }
  };

  // --------------------------------------------------------------------------
  // Export & Copy Actions
  // --------------------------------------------------------------------------

  const handleExportExcel = async () => {
    if (!reconResult) return;
    setIsExporting(true);
    try {
      const blob = await exportGdnReconciliationWorkbook(reconResult);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const poTag = reconResult.summary.selectedPos.length > 0 ? reconResult.summary.selectedPos[0] : 'ALL';
      const taskTag = reconResult.summary.selectedTasks.length > 0 ? reconResult.summary.selectedTasks[0] : 'ALL';
      a.download = `GDN_RECONCILIATION_${poTag}_TT_${taskTag}_${new Date().toISOString().slice(0, 10)}.xlsx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      notify('success', 'Detailed GDN Reconciliation Excel report exported successfully!');
    } catch (err: any) {
      notify('error', `Export failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleCopySummary = () => {
    if (!reconResult) return;
    const text = copyGdnReconSummary(reconResult);
    navigator.clipboard.writeText(text);
    setCopiedSummary(true);
    notify('success', 'Summary copied to clipboard (ready for Email / WhatsApp)!');
    setTimeout(() => setCopiedSummary(false), 2500);
  };

  // --------------------------------------------------------------------------
  // Table Filtering & Pagination
  // --------------------------------------------------------------------------

  const filteredRows = useMemo(() => {
    if (!reconResult) return [];

    let rows = reconResult.rows;

    // Tab filter
    if (activeTab === 'MATCHED') {
      rows = rows.filter(r => r.status === 'MATCHED');
    } else if (activeTab === 'ISSUES') {
      rows = rows.filter(r => r.status !== 'MATCHED');
    }

    // Search query
    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase().trim();
      rows = rows.filter(
        r =>
          r.color.toLowerCase().includes(q) ||
          r.style.toLowerCase().includes(q) ||
          r.size.toLowerCase().includes(q) ||
          r.description.toLowerCase().includes(q) ||
          r.statusLabel.toLowerCase().includes(q) ||
          r.matchingPoNumbers.some(p => p.toLowerCase().includes(q))
      );
    }

    return rows;
  }, [reconResult, activeTab, searchQuery]);

  const totalPages = Math.ceil(filteredRows.length / pageSize) || 1;
  const pagedRows = useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, page, pageSize]);

  return (
    <div className="space-y-6">
      {/* Toast Notification */}
      {toast && (
        <div
          className={`fixed bottom-5 right-5 z-50 px-4 py-3 rounded-2xl shadow-2xl border text-sm font-semibold flex items-center gap-2 animate-in fade-in slide-in-from-bottom-2 ${
            toast.type === 'success'
              ? 'bg-emerald-950/90 border-emerald-500/40 text-emerald-200'
              : toast.type === 'error'
              ? 'bg-rose-950/90 border-rose-500/40 text-rose-200'
              : 'bg-indigo-950/90 border-indigo-500/40 text-indigo-200'
          }`}
        >
          {toast.type === 'success' ? (
            <CheckCircle2 className="w-4 h-4 text-emerald-400" />
          ) : toast.type === 'error' ? (
            <AlertCircle className="w-4 h-4 text-rose-400" />
          ) : (
            <Info className="w-4 h-4 text-indigo-400" />
          )}
          <span>{toast.message}</span>
        </div>
      )}

      {/* -------------------------------------------------------------------- */}
      {/* Header & Title */}
      {/* -------------------------------------------------------------------- */}
      <div
        className={`p-6 rounded-3xl border transition-all ${
          isDark
            ? 'bg-gradient-to-r from-slate-900/90 via-indigo-950/30 to-slate-900/90 border-slate-800'
            : 'bg-gradient-to-r from-white via-indigo-50/40 to-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div>
            <div className="flex items-center gap-2 mb-1">
              <span className="text-[11px] font-black tracking-wider uppercase px-2.5 py-0.5 rounded-full bg-indigo-500/10 text-indigo-400 border border-indigo-500/20">
                Outbound GDN Reconciliation
              </span>
              <span className="text-[11px] font-black tracking-wider uppercase px-2.5 py-0.5 rounded-full bg-emerald-500/10 text-emerald-400 border border-emerald-500/20">
                Color & Qty SUMIF
              </span>
            </div>
            <h1 className={`text-xl sm:text-2xl font-black tracking-tight ${isDark ? 'text-white' : 'text-slate-900'}`}>
              Ranjanas GDN Reconciliation
            </h1>
            <p className={`text-xs mt-1 max-w-2xl leading-relaxed ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
              Cross-reconciles <strong className="text-indigo-400">Current Inventory Report</strong> (Col T Color, Col I Actual Qty, Col AN PO No) against{' '}
              <strong className="text-cyan-400">IFS Transaction History</strong> (Col E Part No, Col K Quantity, Col AL Transport Task) with duplicate-safe SUMIF aggregation.
            </p>
          </div>

          <div className="flex items-center gap-2">
            <button
              onClick={handleReset}
              className={`p-2.5 rounded-2xl border transition-all ${
                isDark
                  ? 'border-slate-800 text-slate-400 hover:text-rose-400 hover:border-rose-900/40 hover:bg-rose-950/20'
                  : 'border-slate-200 text-slate-500 hover:text-rose-600 hover:border-rose-200 hover:bg-rose-50'
              }`}
              title="Reset All Files and Results"
            >
              <RotateCcw className="w-4 h-4" />
            </button>
          </div>
        </div>
      </div>

      {/* -------------------------------------------------------------------- */}
      {/* File Upload Grid (2 Source Boxes) */}
      {/* -------------------------------------------------------------------- */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {/* Box 1: Current Inventory Report */}
        <div
          className={`p-5 rounded-3xl border flex flex-col justify-between transition-all ${
            allInvRecords.length > 0
              ? isDark
                ? 'bg-slate-900/90 border-indigo-500/40'
                : 'bg-indigo-50/30 border-indigo-300'
              : isDark
              ? 'bg-slate-900/60 border-slate-800 hover:border-slate-700'
              : 'bg-white border-slate-200/90 shadow-sm hover:border-slate-300'
          }`}
        >
          <div>
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2">
                <div className="p-2 rounded-2xl bg-indigo-500/10 text-indigo-400">
                  <FileSpreadsheet className="w-5 h-5" />
                </div>
                <div>
                  <h3 className={`text-sm font-black tracking-wide ${isDark ? 'text-white' : 'text-slate-900'}`}>
                    1. Current Inventory Report
                  </h3>
                  <p className="text-[11px] text-slate-400">Inventory_Report.xlsx (Col T Color, Col I Actual Qty, Col AN PO)</p>
                </div>
              </div>
              <span className="text-[10px] font-bold uppercase px-2 py-0.5 rounded-md bg-indigo-500/10 text-indigo-400 border border-indigo-500/20">
                Required
              </span>
            </div>

            {allInvRecords.length > 0 ? (
              <div className="mt-3 p-3.5 rounded-2xl bg-slate-950/40 border border-slate-800 space-y-2">
                <div className="flex items-center justify-between text-xs font-mono">
                  <span className="text-slate-400 font-bold truncate max-w-[200px]">{invFile?.name}</span>
                  <span className="text-emerald-400 font-bold">{allInvRecords.length.toLocaleString()} rows</span>
                </div>
                <div className="flex items-center justify-between text-[11px] text-slate-400">
                  <span>Unique POs: <strong className="text-indigo-400">{availablePos.length}</strong></span>
                  <span>Total Qty: <strong className="text-slate-300">{allInvRecords.reduce((acc, r) => acc + r.actualQty, 0).toLocaleString()} pcs</strong></span>
                </div>
              </div>
            ) : (
              <p className={`text-xs mt-2 ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                Upload the export from warehouse WMS inventory report. Col AN will be used for PO filtering.
              </p>
            )}
          </div>

          <div className="mt-4 pt-3 border-t border-slate-800/40">
            <input
              type="file"
              ref={invInputRef}
              onChange={handleInvUpload}
              accept=".xlsx,.xls,.csv"
              className="hidden"
            />
            <button
              onClick={() => invInputRef.current?.click()}
              className={`w-full py-2.5 rounded-2xl text-xs font-bold border flex items-center justify-center gap-2 transition-all ${
                allInvRecords.length > 0
                  ? isDark
                    ? 'border-slate-700 bg-slate-800/60 hover:bg-slate-800 text-slate-300'
                    : 'border-slate-300 bg-white hover:bg-slate-50 text-slate-700 shadow-sm'
                  : 'bg-indigo-600 hover:bg-indigo-500 text-white border-transparent shadow-lg shadow-indigo-600/20'
              }`}
            >
              <Upload className="w-3.5 h-3.5" />
              {allInvRecords.length > 0 ? 'Change Inventory File' : 'Upload Inventory Report (.xlsx / .csv)'}
            </button>
          </div>
        </div>

        {/* Box 2: IFS Transactions History */}
        <div
          className={`p-5 rounded-3xl border flex flex-col justify-between transition-all ${
            allIfsRecords.length > 0
              ? isDark
                ? 'bg-slate-900/90 border-cyan-500/40'
                : 'bg-cyan-50/30 border-cyan-300'
              : isDark
              ? 'bg-slate-900/60 border-slate-800 hover:border-slate-700'
              : 'bg-white border-slate-200/90 shadow-sm hover:border-slate-300'
          }`}
        >
          <div>
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2">
                <div className="p-2 rounded-2xl bg-cyan-500/10 text-cyan-400">
                  <Truck className="w-5 h-5" />
                </div>
                <div>
                  <h3 className={`text-sm font-black tracking-wide ${isDark ? 'text-white' : 'text-slate-900'}`}>
                    2. IFS Transactions History
                  </h3>
                  <p className="text-[11px] text-slate-400">InventoryTransactionsHistory.csv (Col E Part No, Col K Qty, Col AL Note)</p>
                </div>
              </div>
              <span className="text-[10px] font-bold uppercase px-2 py-0.5 rounded-md bg-cyan-500/10 text-cyan-400 border border-cyan-500/20">
                Required
              </span>
            </div>

            {allIfsRecords.length > 0 ? (
              <div className="mt-3 p-3.5 rounded-2xl bg-slate-950/40 border border-slate-800 space-y-2">
                <div className="flex items-center justify-between text-xs font-mono">
                  <span className="text-slate-400 font-bold truncate max-w-[200px]">{ifsFile?.name}</span>
                  <span className="text-cyan-400 font-bold">{allIfsRecords.length.toLocaleString()} rows</span>
                </div>
                <div className="flex items-center justify-between text-[11px] text-slate-400">
                  <span>Transport Tasks: <strong className="text-cyan-400">{availableTasks.length}</strong></span>
                  <span>Total Qty: <strong className="text-slate-300">{allIfsRecords.reduce((acc, r) => acc + r.quantity, 0).toLocaleString()} pcs</strong></span>
                </div>
              </div>
            ) : (
              <p className={`text-xs mt-2 ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                Upload the IFS Transaction History report containing Inter-Site Transfers and Transport Task notes.
              </p>
            )}
          </div>

          <div className="mt-4 pt-3 border-t border-slate-800/40">
            <input
              type="file"
              ref={ifsInputRef}
              onChange={handleIfsUpload}
              accept=".csv,.xlsx,.xls"
              className="hidden"
            />
            <button
              onClick={() => ifsInputRef.current?.click()}
              className={`w-full py-2.5 rounded-2xl text-xs font-bold border flex items-center justify-center gap-2 transition-all ${
                allIfsRecords.length > 0
                  ? isDark
                    ? 'border-slate-700 bg-slate-800/60 hover:bg-slate-800 text-slate-300'
                    : 'border-slate-300 bg-white hover:bg-slate-50 text-slate-700 shadow-sm'
                  : 'bg-cyan-600 hover:bg-cyan-500 text-white border-transparent shadow-lg shadow-cyan-600/20'
              }`}
            >
              <Upload className="w-3.5 h-3.5" />
              {allIfsRecords.length > 0 ? 'Change IFS File' : 'Upload IFS Transactions (.csv / .xlsx)'}
            </button>
          </div>
        </div>
      </div>

      {/* -------------------------------------------------------------------- */}
      {/* Filter Parameters & Execution Bar */}
      {/* -------------------------------------------------------------------- */}
      <div
        className={`p-5 rounded-3xl border transition-all ${
          isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex items-center gap-2 mb-3">
          <Filter className="w-4 h-4 text-indigo-400" />
          <h2 className={`text-xs font-black tracking-wider uppercase ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
            Reconciliation Filter Parameters (PO & Transport Task)
          </h2>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-5 gap-4">
          {/* PO Number Input (Takes 2 cols) */}
          <div className="lg:col-span-2 space-y-1.5">
            <div className="flex items-center justify-between">
              <label className="text-[11px] font-bold text-slate-400">
                Inventory PO Number(s) (Col AN)
              </label>
              <div className="flex items-center gap-2">
                {poInput && (
                  <button
                    onClick={() => setPoInput('')}
                    className="text-[10px] text-slate-400 hover:text-rose-400 font-mono transition-colors"
                  >
                    Clear
                  </button>
                )}
                <span className="text-[10px] text-indigo-400 font-mono">auto-strips AMANTE-</span>
              </div>
            </div>
            <input
              type="text"
              value={poInput}
              onChange={e => setPoInput(e.target.value.toUpperCase())}
              placeholder="e.g. M52438, M42377 (comma / space separated)"
              className={`w-full px-3.5 py-2.5 rounded-xl text-xs font-mono font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-indigo-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-indigo-600'
              }`}
            />
            {/* Quick PO Chips (Multi-Select / Toggle) */}
            {availablePos.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5 pt-1">
                <span className="text-[10px] text-slate-500 font-bold uppercase">Quick Pick:</span>
                {availablePos.slice(0, 8).map(p => {
                  const isSelected = selectedPosList.includes(p.cleanPo);
                  return (
                    <button
                      key={p.cleanPo}
                      onClick={() => togglePo(p.cleanPo)}
                      className={`text-[10px] font-mono px-2 py-0.5 rounded-lg border transition-all flex items-center gap-1 ${
                        isSelected
                          ? 'bg-indigo-600 text-white border-indigo-500 shadow-sm'
                          : isDark
                          ? 'bg-slate-800 hover:bg-slate-700 text-slate-300 border-slate-700'
                          : 'bg-slate-100 hover:bg-slate-200 text-slate-700 border-slate-200'
                      }`}
                      title={`${p.rowCount} rows, ${p.totalQty.toLocaleString()} pcs. Click to toggle selection.`}
                    >
                      {isSelected ? <Check className="w-3 h-3 text-emerald-300" /> : <Plus className="w-3 h-3 opacity-60" />}
                      <span>{p.cleanPo}</span>
                      <span className="opacity-60 text-[9px]">({p.totalQty})</span>
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          {/* Transport Task Input (Takes 2 cols) */}
          <div className="lg:col-span-2 space-y-1.5">
            <div className="flex items-center justify-between">
              <label className="text-[11px] font-bold text-slate-400">
                IFS Transport Task ID(s) (Col AL Note)
              </label>
              <div className="flex items-center gap-2">
                {taskInput && (
                  <button
                    onClick={() => setTaskInput('')}
                    className="text-[10px] text-slate-400 hover:text-rose-400 font-mono transition-colors"
                  >
                    Clear
                  </button>
                )}
                <span className="text-[10px] text-cyan-400 font-mono">multi-task supported</span>
              </div>
            </div>
            <input
              type="text"
              value={taskInput}
              onChange={e => setTaskInput(e.target.value)}
              placeholder="e.g. 13449, 13448 (comma / space separated)"
              className={`w-full px-3.5 py-2.5 rounded-xl text-xs font-mono font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-cyan-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-cyan-600'
              }`}
            />
            {/* Quick Task Chips (Multi-Select / Toggle) */}
            {availableTasks.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5 pt-1">
                <span className="text-[10px] text-slate-500 font-bold uppercase">Quick Pick:</span>
                {availableTasks.slice(0, 8).map(t => {
                  const isSelected = selectedTasksList.includes(t.task);
                  return (
                    <button
                      key={t.task}
                      onClick={() => toggleTask(t.task)}
                      className={`text-[10px] font-mono px-2 py-0.5 rounded-lg border transition-all flex items-center gap-1 ${
                        isSelected
                          ? 'bg-cyan-600 text-white border-cyan-500 shadow-sm'
                          : isDark
                          ? 'bg-slate-800 hover:bg-slate-700 text-slate-300 border-slate-700'
                          : 'bg-slate-100 hover:bg-slate-200 text-slate-700 border-slate-200'
                      }`}
                      title={`${t.rowCount} rows, ${t.totalQty.toLocaleString()} pcs. Click to toggle selection.`}
                    >
                      {isSelected ? <Check className="w-3 h-3 text-cyan-200" /> : <Plus className="w-3 h-3 opacity-60" />}
                      <span>Task {t.task}</span>
                      <span className="opacity-60 text-[9px]">({t.totalQty})</span>
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          {/* Action Button (Takes 1 col) */}
          <div className="flex flex-col justify-end">
            <button
              onClick={handleRunReconciliation}
              disabled={isProcessing || allInvRecords.length === 0 || allIfsRecords.length === 0}
              className={`w-full py-2.5 rounded-xl text-xs font-bold transition-all shadow-lg flex items-center justify-center gap-2 ${
                isProcessing || allInvRecords.length === 0 || allIfsRecords.length === 0
                  ? 'opacity-50 cursor-not-allowed bg-slate-800 text-slate-500'
                  : 'bg-gradient-to-r from-indigo-600 to-cyan-600 hover:from-indigo-500 hover:to-cyan-500 text-white shadow-indigo-600/25 active:scale-95'
              }`}
            >
              {isProcessing ? (
                <>
                  <div className="w-4 h-4 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                  <span>Reconciling...</span>
                </>
              ) : (
                <>
                  <Play className="w-4 h-4 fill-white" />
                  <span>Run Reconciliation</span>
                </>
              )}
            </button>
          </div>
        </div>
      </div>

      {/* -------------------------------------------------------------------- */}
      {/* KPI Cards & Match Rate Breakdown (When Reconciled) */}
      {/* -------------------------------------------------------------------- */}
      {reconResult && (
        <div className="space-y-4">
          {/* Status Banner */}
          <div
            className={`p-4 rounded-3xl border flex items-center justify-between gap-3 ${
              reconResult.summary.issueSkusCount === 0
                ? 'bg-emerald-950/40 border-emerald-500/40 text-emerald-300'
                : 'bg-rose-950/30 border-rose-500/40 text-rose-300'
            }`}
          >
            <div className="flex items-center gap-3">
              <div
                className={`p-2.5 rounded-2xl ${
                  reconResult.summary.issueSkusCount === 0 ? 'bg-emerald-500/20 text-emerald-400' : 'bg-rose-500/20 text-rose-400'
                }`}
              >
                {reconResult.summary.issueSkusCount === 0 ? (
                  <CheckCircle2 className="w-6 h-6" />
                ) : (
                  <AlertTriangle className="w-6 h-6" />
                )}
              </div>
              <div>
                <h3 className="text-sm font-black tracking-wide">
                  {reconResult.summary.issueSkusCount === 0
                    ? '100% PERFECT RECONCILIATION MATCH'
                    : `DISCREPANCIES DETECTED IN ${reconResult.summary.issueSkusCount} SKUS`}
                </h3>
                <p className="text-xs opacity-90">
                  Target PO: <strong className="font-mono">{reconResult.summary.selectedPos.join(', ') || 'ALL'}</strong> | Transport Task: <strong className="font-mono">{reconResult.summary.selectedTasks.join(', ') || 'ALL'}</strong>
                </p>
              </div>
            </div>

            <div className="flex items-center gap-2">
              <button
                onClick={handleCopySummary}
                className="px-3.5 py-2 rounded-xl text-xs font-bold bg-slate-800/80 hover:bg-slate-800 text-white border border-slate-700 flex items-center gap-1.5 transition-all shadow-sm"
              >
                {copiedSummary ? <Check className="w-4 h-4 text-emerald-400" /> : <Copy className="w-4 h-4" />}
                <span>{copiedSummary ? 'Copied!' : 'Copy Summary'}</span>
              </button>

              <button
                onClick={handleExportExcel}
                disabled={isExporting}
                className="px-4 py-2 rounded-xl text-xs font-bold bg-emerald-600 hover:bg-emerald-500 text-white shadow-md shadow-emerald-600/20 flex items-center gap-1.5 transition-all"
              >
                {isExporting ? (
                  <div className="w-3.5 h-3.5 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                ) : (
                  <Download className="w-3.5 h-3.5" />
                )}
                <span>Export Report (.xlsx)</span>
              </button>
            </div>
          </div>

          {/* Metric KPI Cards */}
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
            {/* Total Unique SKUs */}
            <div className={`p-4 rounded-2xl border ${isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200 shadow-sm'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Total SKUs / Colors</span>
              <span className="text-2xl font-black text-indigo-400 mt-1 block font-mono">
                {reconResult.summary.totalUniqueSkus.toLocaleString()}
              </span>
            </div>

            {/* Inventory Qty */}
            <div className={`p-4 rounded-2xl border ${isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200 shadow-sm'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Inventory Qty</span>
              <span className="text-2xl font-black text-cyan-400 mt-1 block font-mono">
                {reconResult.summary.totalInvQty.toLocaleString()}
              </span>
            </div>

            {/* IFS Qty */}
            <div className={`p-4 rounded-2xl border ${isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200 shadow-sm'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">IFS Trans Qty</span>
              <span className="text-2xl font-black text-purple-400 mt-1 block font-mono">
                {reconResult.summary.totalIfsQty.toLocaleString()}
              </span>
            </div>

            {/* Net Variance */}
            <div className={`p-4 rounded-2xl border ${isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200 shadow-sm'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Net Variance</span>
              <span
                className={`text-2xl font-black mt-1 block font-mono ${
                  reconResult.summary.totalVariance === 0
                    ? 'text-emerald-400'
                    : reconResult.summary.totalVariance < 0
                    ? 'text-rose-400'
                    : 'text-amber-400'
                }`}
              >
                {reconResult.summary.totalVariance > 0 ? `+${reconResult.summary.totalVariance}` : reconResult.summary.totalVariance}
              </span>
            </div>

            {/* Matched SKUs */}
            <div className={`p-4 rounded-2xl border ${isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200 shadow-sm'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Matched SKUs (0 Var)</span>
              <span className="text-2xl font-black text-emerald-400 mt-1 block font-mono">
                {reconResult.summary.matchedSkusCount.toLocaleString()}
              </span>
            </div>

            {/* Issue SKUs */}
            <div className={`p-4 rounded-2xl border ${isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200 shadow-sm'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Issue SKUs (!= 0)</span>
              <span
                className={`text-2xl font-black mt-1 block font-mono ${
                  reconResult.summary.issueSkusCount === 0 ? 'text-emerald-400' : 'text-rose-400'
                }`}
              >
                {reconResult.summary.issueSkusCount.toLocaleString()}
              </span>
            </div>
          </div>
        </div>
      )}

      {/* -------------------------------------------------------------------- */}
      {/* Results Table Section */}
      {/* -------------------------------------------------------------------- */}
      {reconResult && (
        <div
          className={`rounded-3xl border overflow-hidden transition-all ${
            isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200 shadow-sm'
          }`}
        >
          {/* Table Controls Bar */}
          <div
            className={`p-4 border-b flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${
              isDark ? 'bg-slate-950/60 border-slate-800' : 'bg-slate-50 border-slate-200'
            }`}
          >
            {/* Tabs */}
            <div className="flex items-center gap-1.5">
              <button
                onClick={() => { setActiveTab('ALL'); setPage(1); }}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold transition-all ${
                  activeTab === 'ALL'
                    ? 'bg-indigo-600 text-white shadow-md'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                All SKUs ({reconResult.summary.totalUniqueSkus})
              </button>

              <button
                onClick={() => { setActiveTab('MATCHED'); setPage(1); }}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold transition-all flex items-center gap-1.5 ${
                  activeTab === 'MATCHED'
                    ? 'bg-emerald-600 text-white shadow-md'
                    : isDark
                    ? 'text-slate-400 hover:text-emerald-300'
                    : 'text-slate-600 hover:text-emerald-700'
                }`}
              >
                <span>Matched</span>
                <span className="text-[10px] px-1.5 py-0.2 rounded-md bg-white/20">
                  {reconResult.summary.matchedSkusCount}
                </span>
              </button>

              <button
                onClick={() => { setActiveTab('ISSUES'); setPage(1); }}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold transition-all flex items-center gap-1.5 ${
                  activeTab === 'ISSUES'
                    ? 'bg-rose-600 text-white shadow-md'
                    : isDark
                    ? 'text-slate-400 hover:text-rose-300'
                    : 'text-slate-600 hover:text-rose-700'
                }`}
              >
                <span>Discrepancies</span>
                <span className="text-[10px] px-1.5 py-0.2 rounded-md bg-white/20">
                  {reconResult.summary.issueSkusCount}
                </span>
              </button>
            </div>

            {/* Search Input */}
            <div className="relative">
              <Search className="w-3.5 h-3.5 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={searchQuery}
                onChange={e => { setSearchQuery(e.target.value); setPage(1); }}
                placeholder="Search Color, Style, Size, Description..."
                className={`pl-8 pr-3 py-1.5 rounded-xl text-xs border transition-colors outline-none w-full sm:w-64 ${
                  isDark
                    ? 'bg-slate-900 border-slate-700 text-white placeholder-slate-500 focus:border-indigo-500'
                    : 'bg-white border-slate-300 text-slate-900 placeholder-slate-400 focus:border-indigo-600'
                }`}
              />
            </div>
          </div>

          {/* Table Container */}
          <div className="overflow-x-auto max-h-[550px] overflow-y-auto">
            <table className="w-full text-xs text-left border-collapse">
              <thead
                className={`sticky top-0 z-10 uppercase tracking-wider text-[10px] font-bold ${
                  isDark ? 'bg-slate-950 text-slate-400 border-b border-slate-800' : 'bg-slate-100 text-slate-600 border-b border-slate-200'
                }`}
              >
                <tr>
                  <th className="py-2.5 px-3 text-center">#</th>
                  <th className="py-2.5 px-3">Color / Part No</th>
                  <th className="py-2.5 px-3">Style</th>
                  <th className="py-2.5 px-3 text-center">Size</th>
                  <th className="py-2.5 px-3">Description</th>
                  <th className="py-2.5 px-3 text-right">Inv Qty</th>
                  <th className="py-2.5 px-3 text-right">IFS Qty</th>
                  <th className="py-2.5 px-3 text-right">Variance</th>
                  <th className="py-2.5 px-3 text-center">Status</th>
                  <th className="py-2.5 px-3">PO Number</th>
                  <th className="py-2.5 px-3">Transport Task</th>
                </tr>
              </thead>
              <tbody className={`divide-y ${isDark ? 'divide-slate-800/60' : 'divide-slate-200'}`}>
                {pagedRows.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="py-8 text-center text-slate-400 italic">
                      No matching reconciliation records found.
                    </td>
                  </tr>
                ) : (
                  pagedRows.map((row, idx) => {
                    const rowNum = (page - 1) * pageSize + idx + 1;
                    const isMatched = row.variance === 0;
                    return (
                      <tr
                        key={row.color}
                        className={`transition-colors ${
                          !isMatched
                            ? isDark
                              ? 'bg-rose-950/15 hover:bg-rose-950/25'
                              : 'bg-rose-50/50 hover:bg-rose-50'
                            : isDark
                            ? 'hover:bg-slate-800/40'
                            : 'hover:bg-slate-50'
                        }`}
                      >
                        <td className="py-2 px-3 text-center text-slate-400 font-mono text-[11px]">{rowNum}</td>
                        <td className="py-2 px-3 font-mono font-bold text-indigo-400">{row.color}</td>
                        <td className="py-2 px-3 font-mono text-slate-300">{row.style || '-'}</td>
                        <td className="py-2 px-3 text-center font-bold text-slate-300">{row.size || '-'}</td>
                        <td className="py-2 px-3 max-w-[280px] truncate text-slate-300" title={row.description}>
                          {row.description || '-'}
                        </td>
                        <td className="py-2 px-3 text-right font-mono font-bold text-cyan-400">
                          {row.invQty.toLocaleString()}
                        </td>
                        <td className="py-2 px-3 text-right font-mono font-bold text-purple-400">
                          {row.ifsQty.toLocaleString()}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-mono font-black ${
                            isMatched
                              ? 'text-emerald-400'
                              : row.variance < 0
                              ? 'text-rose-400'
                              : 'text-amber-400'
                          }`}
                        >
                          {row.variance > 0 ? `+${row.variance}` : row.variance}
                        </td>
                        <td className="py-2 px-3 text-center">
                          <span
                            className={`inline-block px-2 py-0.5 rounded-md text-[10px] font-black uppercase tracking-wider ${
                              isMatched
                                ? 'bg-emerald-500/10 text-emerald-400 border border-emerald-500/20'
                                : 'bg-rose-500/10 text-rose-400 border border-rose-500/20'
                            }`}
                          >
                            {isMatched ? 'MATCHED' : row.statusLabel}
                          </span>
                        </td>
                        <td className="py-2 px-3 font-mono text-[11px] text-slate-400 truncate max-w-[120px]">
                          {row.matchingPoNumbers.join(', ') || '-'}
                        </td>
                        <td className="py-2 px-3 font-mono text-[11px] text-slate-400 truncate max-w-[140px]">
                          {row.matchingTransportTasks.join(', ') || '-'}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {/* Pagination Controls */}
          <div
            className={`p-3 border-t flex flex-col sm:flex-row items-center justify-between gap-3 text-xs ${
              isDark ? 'bg-slate-950/60 border-slate-800 text-slate-400' : 'bg-slate-50 border-slate-200 text-slate-600'
            }`}
          >
            <div>
              Showing {filteredRows.length === 0 ? 0 : (page - 1) * pageSize + 1} -{' '}
              {Math.min(page * pageSize, filteredRows.length)} of {filteredRows.length.toLocaleString()} SKUs
            </div>

            <div className="flex items-center gap-2">
              <span className="text-[11px] text-slate-500">Rows per page:</span>
              <select
                value={pageSize}
                onChange={e => { setPageSize(Number(e.target.value)); setPage(1); }}
                className={`px-2 py-1 rounded-lg border text-xs font-bold outline-none ${
                  isDark ? 'bg-slate-900 border-slate-700 text-slate-300' : 'bg-white border-slate-300 text-slate-700'
                }`}
              >
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
                <option value={250}>250</option>
              </select>

              <div className="flex items-center gap-1 ml-2">
                <button
                  onClick={() => setPage(p => Math.max(1, p - 1))}
                  disabled={page <= 1}
                  className="p-1 rounded-lg border disabled:opacity-40 transition-colors hover:bg-slate-800"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <span className="px-2 font-bold font-mono">
                  {page} / {totalPages}
                </span>
                <button
                  onClick={() => setPage(p => Math.min(totalPages, p + 1))}
                  disabled={page >= totalPages}
                  className="p-1 rounded-lg border disabled:opacity-40 transition-colors hover:bg-slate-800"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
