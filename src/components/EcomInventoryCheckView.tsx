import React, { useState, useMemo } from 'react';
import {
  FileSpreadsheet,
  Play,
  Download,
  Copy,
  CheckCircle2,
  AlertTriangle,
  XCircle,
  UploadCloud,
  Trash2,
  Search,
  Filter,
  Layers,
  FileText,
  Boxes,
  Database,
  RefreshCw,
} from 'lucide-react';
import {
  EcomProcessingResult,
  EcomLoadLog,
  parseCustomerOrders,
  parseSalesOrders,
  processInventoryReport,
  runEcomInventoryMatching,
  exportEcomInventoryExcel,
  copyEcomSummaryForEmail,
  buildSkuLookupMap,
} from '../lib/ecomInventoryEngine';

interface EcomInventoryCheckViewProps {
  isDark: boolean;
  selectedCustomer: string;
  masterSkuRows?: string[][];
  notify: (type: 'success' | 'error' | 'info', message: string) => void;
}

export const EcomInventoryCheckView: React.FC<EcomInventoryCheckViewProps> = ({
  isDark,
  selectedCustomer,
  masterSkuRows,
  notify,
}) => {
  // Uploaded files
  const [cusFiles, setCusFiles] = useState<{ file: File; buffer: ArrayBuffer }[]>([]);
  const [salesFiles, setSalesFiles] = useState<{ file: File; buffer: ArrayBuffer }[]>([]);
  const [invFile, setInvFile] = useState<{ file: File; buffer: ArrayBuffer } | null>(null);

  // Processing state
  const [isProcessing, setIsProcessing] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [result, setResult] = useState<EcomProcessingResult | null>(null);

  // Active view tab
  const [activeTab, setActiveTab] = useState<'sales' | 'unmatched' | 'inventory' | 'logs'>('sales');

  // Table filtering & search
  const [searchTerm, setSearchTerm] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | 'sufficient' | 'partial' | 'no_stock'>('all');
  const [copySuccess, setCopySuccess] = useState(false);

  // File Upload Handlers
  const handleCusFilesUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const fileList = Array.from(e.target.files);
    const loaded: { file: File; buffer: ArrayBuffer }[] = [];

    for (const f of fileList) {
      const buffer = await f.arrayBuffer();
      loaded.push({ file: f, buffer });
    }
    setCusFiles((prev) => [...prev, ...loaded]);
    notify('info', `Added ${loaded.length} Customer Order file(s).`);
    e.target.value = '';
  };

  const handleSalesFilesUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const fileList = Array.from(e.target.files);
    const loaded: { file: File; buffer: ArrayBuffer }[] = [];

    for (const f of fileList) {
      const buffer = await f.arrayBuffer();
      loaded.push({ file: f, buffer });
    }
    setSalesFiles((prev) => [...prev, ...loaded]);
    notify('info', `Added ${loaded.length} Sales Order file(s).`);
    e.target.value = '';
  };

  const handleInvFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    const buffer = await file.arrayBuffer();
    setInvFile({ file, buffer });
    notify('info', `Loaded HJ Inventory file: ${file.name}`);
    e.target.value = '';
  };

  // Run Master Process (1-Click)
  const handleRunAllProcesses = async () => {
    if (cusFiles.length === 0) {
      notify('error', 'Please upload at least one Customer Order file.');
      return;
    }
    if (salesFiles.length === 0) {
      notify('error', 'Please upload at least one Sales Order file.');
      return;
    }
    if (!invFile) {
      notify('error', 'Please upload the HJ Inventory Report file.');
      return;
    }

    setIsProcessing(true);
    setTimeout(() => {
      try {
        // Build high-speed SKU cross-reference maps from Master SKU Database
        const skuLookup = buildSkuLookupMap(masterSkuRows);

        // Step 1: Parse Customer Orders
        const cusResult = parseCustomerOrders(
          cusFiles.map((c) => ({ name: c.file.name, buffer: c.buffer }))
        );

        // Step 2: Parse Sales Orders
        const salesResult = parseSalesOrders(
          salesFiles.map((s) => ({ name: s.file.name, buffer: s.buffer }))
        );

        // Step 3: Process & Clean Inventory (Pick Id == 0) with full SKU & Barcode resolution
        const invResult = processInventoryReport(
          {
            name: invFile.file.name,
            buffer: invFile.buffer,
          },
          skuLookup
        );

        // Step 4: Run Matching & Sequential Inventory Allocation
        const combinedLogs: EcomLoadLog[] = [
          ...cusResult.logs,
          ...salesResult.logs,
          ...invResult.logs,
        ];

        const res = runEcomInventoryMatching(
          cusResult.orderNumbers,
          salesResult.rows,
          salesResult.headers,
          salesResult.amColIdx,
          invResult.invDict,
          invResult.keptCount,
          invResult.deleteCount,
          invResult.bgColLetter,
          invResult.cleanedRows,
          invResult.headers,
          combinedLogs,
          skuLookup,
          invResult.totalWarehouseStock
        );

        setResult(res);
        notify('success', 'ECOM Inventory Check completed successfully!');

        if (res.summary.unmatchedCusOrdersCount > 0) {
          notify(
            'info',
            `⚠️ Warning: ${res.summary.unmatchedCusOrdersCount} Customer Orders not found in Sales Orders!`
          );
        }
      } catch (err: any) {
        console.error(err);
        notify('error', `Process execution failed: ${err?.message || err}`);
      } finally {
        setIsProcessing(false);
      }
    }, 60);
  };

  // Download Excel
  const handleDownloadExcel = async () => {
    if (!result || isExporting) return;
    setIsExporting(true);
    try {
      notify('info', 'Generating Excel report with styled colors...');
      await exportEcomInventoryExcel(result);
      notify('success', 'Excel report downloaded successfully!');
    } catch (err: any) {
      notify('error', `Failed to export Excel: ${err?.message || err}`);
    } finally {
      setIsExporting(false);
    }
  };

  // Copy Email Report
  const handleCopyEmail = async () => {
    if (!result) return;
    try {
      await copyEcomSummaryForEmail(result);
      setCopySuccess(true);
      notify('success', 'Summary table copied! Paste directly into Gmail, Outlook, or Excel.');
      setTimeout(() => setCopySuccess(false), 3000);
    } catch (err: any) {
      notify('error', `Failed to copy: ${err?.message || err}`);
    }
  };

  // Clear all
  const handleClear = () => {
    setCusFiles([]);
    setSalesFiles([]);
    setInvFile(null);
    setResult(null);
    setSearchTerm('');
    notify('info', 'All files and results cleared.');
  };

  // Filtered rows for Sales Order tab
  const filteredSalesOrders = useMemo(() => {
    if (!result) return [];
    return result.salesOrders.filter((row) => {
      const matchesSearch =
        !searchTerm ||
        row.orderNo.toLowerCase().includes(searchTerm.toLowerCase()) ||
        row.extractedSku.toLowerCase().includes(searchTerm.toLowerCase()) ||
        row.itemSkuCode.toLowerCase().includes(searchTerm.toLowerCase());

      const matchesStatus =
        statusFilter === 'all' || row.status === statusFilter;

      return matchesSearch && matchesStatus;
    });
  }, [result, searchTerm, statusFilter]);

  return (
    <div className="space-y-6">
      {/* =====================================================================
          HEADER SECTION
          ===================================================================== */}
      <div
        className={`border-2 rounded-3xl p-6 transition-all ${
          isDark
            ? 'bg-slate-900/80 border-slate-800'
            : 'bg-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-start gap-4">
            <div className="p-3.5 rounded-2xl bg-gradient-to-tr from-cyan-600 to-blue-500 text-white shadow-lg shadow-cyan-500/20">
              <Boxes className="w-8 h-8" />
            </div>
            <div>
              <div className="flex items-center gap-2.5 flex-wrap">
                <h1 className={`text-xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  ECOM Inventory Check
                </h1>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-cyan-100 text-cyan-800 border border-cyan-300 dark:bg-cyan-950/60 dark:text-cyan-300 dark:border-cyan-800">
                  {selectedCustomer} Warehouse
                </span>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-emerald-100 text-emerald-800 border border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800">
                  100% DB Synced
                </span>
              </div>
              <p
                className={`text-xs mt-1 font-medium max-w-2xl leading-relaxed ${
                  isDark ? 'text-slate-400' : 'text-slate-500'
                }`}
              >
                Customer Orders &amp; Sales Orders XLOOKUP match, base SKU extraction (strips suffix after &lsquo;_&rsquo;), Pick Id = 0 inventory filtering, and sequential stock allocation with color coding.
              </p>
            </div>
          </div>

          {/* Master Action Buttons */}
          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={handleRunAllProcesses}
              disabled={isProcessing || isExporting || cusFiles.length === 0 || salesFiles.length === 0 || !invFile}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-xl font-black text-xs text-white shadow-md transition-all ${
                isProcessing || isExporting || cusFiles.length === 0 || salesFiles.length === 0 || !invFile
                  ? 'bg-slate-400 cursor-not-allowed opacity-60 pointer-events-none'
                  : 'bg-gradient-to-r from-cyan-600 to-blue-600 hover:from-cyan-500 hover:to-blue-500 active:scale-95 shadow-cyan-500/25 cursor-pointer'
              }`}
            >
              {isProcessing ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin text-white" />
                  Processing...
                </>
              ) : (
                <>
                  <Play className="w-4 h-4 fill-white" />
                  Run All Processes
                </>
              )}
            </button>

            {result && (
              <>
                <button
                  onClick={handleDownloadExcel}
                  disabled={isExporting || isProcessing}
                  className={`flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black text-white shadow-md transition-all shadow-emerald-600/20 ${
                    isExporting || isProcessing
                      ? 'bg-emerald-800/60 cursor-not-allowed opacity-60 pointer-events-none'
                      : 'bg-emerald-600 hover:bg-emerald-500 active:scale-95 cursor-pointer'
                  }`}
                >
                  {isExporting ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Download className="w-4 h-4" />}
                  <span>{isExporting ? 'Exporting...' : 'Export Excel (.xlsx)'}</span>
                </button>

                <button
                  onClick={handleCopyEmail}
                  disabled={isExporting || isProcessing}
                  className="flex items-center gap-2 px-4 py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 active:scale-95 text-xs font-black text-white shadow-md transition-all cursor-pointer shadow-indigo-600/20"
                >
                  <Copy className="w-4 h-4" />
                  {copySuccess ? 'Copied HTML!' : 'Copy for Email'}
                </button>
              </>
            )}

            {(cusFiles.length > 0 || salesFiles.length > 0 || invFile) && (
              <button
                onClick={handleClear}
                className={`p-2.5 rounded-xl border transition-all cursor-pointer ${
                  isDark
                    ? 'border-slate-800 hover:bg-slate-800 text-slate-400 hover:text-rose-400'
                    : 'border-slate-200 hover:bg-rose-50 text-slate-500 hover:text-rose-600'
                }`}
                title="Clear All Inputs & Results"
              >
                <Trash2 className="w-4 h-4" />
              </button>
            )}
          </div>
        </div>

        {/* =====================================================================
            3 FILE UPLOAD CARDS
            ===================================================================== */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mt-6">
          {/* Card 1: Customer Orders */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all relative ${
              cusFiles.length > 0
                ? isDark
                  ? 'bg-cyan-950/20 border-cyan-800/80'
                  : 'bg-cyan-50/50 border-cyan-300'
                : isDark
                ? 'bg-slate-900/50 border-slate-800 hover:border-slate-700'
                : 'bg-slate-50/70 border-slate-200 hover:border-slate-300'
            }`}
          >
            <div className="flex items-center justify-between mb-2">
              <span className="text-[11px] font-black uppercase tracking-wider text-cyan-600 dark:text-cyan-400 flex items-center gap-1.5">
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Customer Orders (CUSORDER)
              </span>
              <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-cyan-100 text-cyan-800 dark:bg-cyan-950 dark:text-cyan-300">
                {cusFiles.length} file(s)
              </span>
            </div>
            <p className="text-[11px] text-slate-500 dark:text-slate-400 mb-3">
              Multi-file upload. Col A = Order No.
            </p>

            <label className="flex items-center justify-center gap-2 px-3 py-2 rounded-xl border border-dashed border-cyan-400 dark:border-cyan-700 bg-white/50 dark:bg-slate-900/60 hover:bg-cyan-50/80 dark:hover:bg-cyan-950/40 text-xs font-bold text-cyan-700 dark:text-cyan-300 cursor-pointer transition-all">
              <UploadCloud className="w-4 h-4" />
              Add CUSORDER File(s)
              <input
                type="file"
                multiple
                accept=".xlsx,.xls,.xlsm,.csv,.txt"
                onChange={handleCusFilesUpload}
                className="hidden"
              />
            </label>

            {cusFiles.length > 0 && (
              <div className="mt-2 space-y-1 max-h-24 overflow-y-auto pr-1">
                {cusFiles.map((cf, idx) => (
                  <div
                    key={idx}
                    className="flex items-center justify-between text-[11px] py-1 px-2 rounded bg-white/70 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300"
                  >
                    <span className="truncate max-w-[180px] font-medium">{cf.file.name}</span>
                    <button
                      onClick={() => setCusFiles((prev) => prev.filter((_, i) => i !== idx))}
                      className="text-slate-400 hover:text-rose-500 cursor-pointer"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Card 2: Sales Orders */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all relative ${
              salesFiles.length > 0
                ? isDark
                  ? 'bg-blue-950/20 border-blue-800/80'
                  : 'bg-blue-50/50 border-blue-300'
                : isDark
                ? 'bg-slate-900/50 border-slate-800 hover:border-slate-700'
                : 'bg-slate-50/70 border-slate-200 hover:border-slate-300'
            }`}
          >
            <div className="flex items-center justify-between mb-2">
              <span className="text-[11px] font-black uppercase tracking-wider text-blue-600 dark:text-blue-400 flex items-center gap-1.5">
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Sales Orders (SALESORDER)
              </span>
              <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-blue-100 text-blue-800 dark:bg-blue-950 dark:text-blue-300">
                {salesFiles.length} file(s)
              </span>
            </div>
            <p className="text-[11px] text-slate-500 dark:text-slate-400 mb-3">
              Multi-file upload. Col B = Order No, Col AM = Item SKU Code.
            </p>

            <label className="flex items-center justify-center gap-2 px-3 py-2 rounded-xl border border-dashed border-blue-400 dark:border-blue-700 bg-white/50 dark:bg-slate-900/60 hover:bg-blue-50/80 dark:hover:bg-blue-950/40 text-xs font-bold text-blue-700 dark:text-blue-300 cursor-pointer transition-all">
              <UploadCloud className="w-4 h-4" />
              Add SALESORDER File(s)
              <input
                type="file"
                multiple
                accept=".xlsx,.xls,.xlsm,.csv,.txt"
                onChange={handleSalesFilesUpload}
                className="hidden"
              />
            </label>

            {salesFiles.length > 0 && (
              <div className="mt-2 space-y-1 max-h-24 overflow-y-auto pr-1">
                {salesFiles.map((sf, idx) => (
                  <div
                    key={idx}
                    className="flex items-center justify-between text-[11px] py-1 px-2 rounded bg-white/70 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300"
                  >
                    <span className="truncate max-w-[180px] font-medium">{sf.file.name}</span>
                    <button
                      onClick={() => setSalesFiles((prev) => prev.filter((_, i) => i !== idx))}
                      className="text-slate-400 hover:text-rose-500 cursor-pointer"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Card 3: HJ Inventory Report */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all relative ${
              invFile
                ? isDark
                  ? 'bg-emerald-950/20 border-emerald-800/80'
                  : 'bg-emerald-50/50 border-emerald-300'
                : isDark
                ? 'bg-slate-900/50 border-slate-800 hover:border-slate-700'
                : 'bg-slate-50/70 border-slate-200 hover:border-slate-300'
            }`}
          >
            <div className="flex items-center justify-between mb-2">
              <span className="text-[11px] font-black uppercase tracking-wider text-emerald-600 dark:text-emerald-400 flex items-center gap-1.5">
                <Database className="w-3.5 h-3.5" />
                HJ Inventory Report
              </span>
              <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300">
                {invFile ? 'Loaded' : 'Required'}
              </span>
            </div>
            <p className="text-[11px] text-slate-500 dark:text-slate-400 mb-3">
              Filters Pick Id = 0 or blank. Col T = SKU, Col I = Qty.
            </p>

            <label className="flex items-center justify-center gap-2 px-3 py-2 rounded-xl border border-dashed border-emerald-400 dark:border-emerald-700 bg-white/50 dark:bg-slate-900/60 hover:bg-emerald-50/80 dark:hover:bg-emerald-950/40 text-xs font-bold text-emerald-700 dark:text-emerald-300 cursor-pointer transition-all">
              <UploadCloud className="w-4 h-4" />
              {invFile ? 'Replace Inventory File' : 'Select Inventory File'}
              <input
                type="file"
                accept=".xlsx,.xls,.xlsm,.csv,.txt"
                onChange={handleInvFileUpload}
                className="hidden"
              />
            </label>

            {invFile && (
              <div className="mt-2 flex items-center justify-between text-[11px] py-1 px-2 rounded bg-white/70 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300">
                <span className="truncate max-w-[200px] font-medium">{invFile.file.name}</span>
                <button
                  onClick={() => setInvFile(null)}
                  className="text-slate-400 hover:text-rose-500 cursor-pointer"
                >
                  <Trash2 className="w-3 h-3" />
                </button>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* =====================================================================
          UNMATCHED ORDERS WARNING BANNER (VBA STEP 11 MSGPOPUP)
          ===================================================================== */}
      {result && result.summary.unmatchedCusOrdersCount > 0 && (
        <div className="border-2 border-rose-300 dark:border-rose-900 bg-rose-50 dark:bg-rose-950/30 rounded-2xl p-4 transition-all">
          <div className="flex items-start gap-3">
            <AlertTriangle className="w-5 h-5 text-rose-600 dark:text-rose-400 shrink-0 mt-0.5" />
            <div className="flex-1">
              <h4 className="text-xs font-black text-rose-900 dark:text-rose-200 uppercase tracking-wide">
                WARNING: {result.summary.unmatchedCusOrdersCount} Customer Orders not found in Sales Orders!
              </h4>
              <p className="text-[11px] text-rose-700 dark:text-rose-300 mt-1 leading-relaxed">
                These order numbers exist in the Customer Orders sheet but DO NOT appear anywhere in the Sales Orders sheet.
              </p>
              <div className="mt-2 p-2 rounded-lg bg-white/80 dark:bg-slate-900/80 border border-rose-200 dark:border-rose-900/60 max-h-20 overflow-y-auto">
                <span className="text-[11px] font-mono text-rose-800 dark:text-rose-300 font-bold">
                  {result.summary.unmatchedCusOrdersList.join(', ')}
                </span>
              </div>
            </div>
          </div>
        </div>
      )}

      {result && result.summary.unmatchedCusOrdersCount === 0 && (
        <div className="border-2 border-emerald-300 dark:border-emerald-900 bg-emerald-50 dark:bg-emerald-950/30 rounded-2xl p-4 flex items-center gap-3">
          <CheckCircle2 className="w-5 h-5 text-emerald-600 dark:text-emerald-400 shrink-0" />
          <span className="text-xs font-bold text-emerald-900 dark:text-emerald-200">
            All {result.summary.totalCusOrders} Customer Orders matched successfully with Sales Orders!
          </span>
        </div>
      )}

      {/* =====================================================================
          4 KPI SUMMARY CARDS
          ===================================================================== */}
      {result && (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          {/* Card 1: Total Sales Orders */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-slate-400">
              Matched Orders
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-slate-900 dark:text-white">
                {result.summary.matchedCount}
              </span>
              <span className="text-xs font-bold text-emerald-600 dark:text-emerald-400">
                {result.summary.matchPercentage.toFixed(1)}%
              </span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              {result.summary.deletedCount} unmatched deleted from sales
            </p>
          </div>

          {/* Card 2: Sufficient Stock (Green) */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-emerald-600 dark:text-emerald-400">
              Sufficient Stock (Green)
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-emerald-600 dark:text-emerald-400">
                {result.summary.sufficientStockCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Orders</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              Full inventory available &amp; allocated
            </p>
          </div>

          {/* Card 3: Partial Stock (Purple) */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-purple-600 dark:text-purple-400">
              Partial Shortage (Purple)
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-purple-600 dark:text-purple-400">
                {result.summary.partialStockCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Orders</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              SKU stock exhausted before this order
            </p>
          </div>

          {/* Card 4: No Stock (Red) */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-rose-600 dark:text-rose-400">
              Out of Stock (Red)
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-rose-600 dark:text-rose-400">
                {result.summary.noStockCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Orders</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              0 quantity available in warehouse
            </p>
          </div>
        </div>
      )}

      {/* =====================================================================
          TAB NAVIGATION & DATA TABLES
          ===================================================================== */}
      {result && (
        <div
          className={`border-2 rounded-3xl overflow-hidden transition-all ${
            isDark
              ? 'bg-slate-900/80 border-slate-800'
              : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          {/* Tab Header */}
          <div className="p-4 border-b border-slate-200 dark:border-slate-800 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="flex items-center gap-2 overflow-x-auto pb-1 md:pb-0">
              <button
                onClick={() => setActiveTab('sales')}
                className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition-all cursor-pointer ${
                  activeTab === 'sales'
                    ? 'bg-cyan-600 text-white shadow-md'
                    : isDark
                    ? 'text-slate-400 hover:bg-slate-800'
                    : 'text-slate-600 hover:bg-slate-100'
                }`}
              >
                <Layers className="w-3.5 h-3.5" />
                Allocated Sales Orders ({result.salesOrders.length})
              </button>

              <button
                onClick={() => setActiveTab('unmatched')}
                className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition-all cursor-pointer ${
                  activeTab === 'unmatched'
                    ? 'bg-rose-600 text-white shadow-md'
                    : isDark
                    ? 'text-slate-400 hover:bg-slate-800'
                    : 'text-slate-600 hover:bg-slate-100'
                }`}
              >
                <AlertTriangle className="w-3.5 h-3.5" />
                Unmatched CUSORDER ({result.summary.unmatchedCusOrdersCount})
              </button>

              <button
                onClick={() => setActiveTab('inventory')}
                className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition-all cursor-pointer ${
                  activeTab === 'inventory'
                    ? 'bg-emerald-600 text-white shadow-md'
                    : isDark
                    ? 'text-slate-400 hover:bg-slate-800'
                    : 'text-slate-600 hover:bg-slate-100'
                }`}
              >
                <Database className="w-3.5 h-3.5" />
                Cleaned Inventory ({result.cleanedInventory.length} rows kept)
              </button>

              <button
                onClick={() => setActiveTab('logs')}
                className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition-all cursor-pointer ${
                  activeTab === 'logs'
                    ? 'bg-slate-700 text-white shadow-md'
                    : isDark
                    ? 'text-slate-400 hover:bg-slate-800'
                    : 'text-slate-600 hover:bg-slate-100'
                }`}
              >
                <FileText className="w-3.5 h-3.5" />
                Load Log ({result.logs.length})
              </button>
            </div>

            {/* Search & Filter Bar (Only for sales tab) */}
            {activeTab === 'sales' && (
              <div className="flex items-center gap-2 flex-wrap">
                <div className="relative">
                  <Search className="w-3.5 h-3.5 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                  <input
                    type="text"
                    placeholder="Search Order No / SKU..."
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    className="pl-8 pr-3 py-1.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-medium focus:outline-none focus:ring-2 focus:ring-cyan-500 w-48 text-slate-900 dark:text-white"
                  />
                </div>

                <div className="flex items-center gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl">
                  <button
                    onClick={() => setStatusFilter('all')}
                    className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                      statusFilter === 'all'
                        ? 'bg-white dark:bg-slate-700 shadow-xs text-slate-900 dark:text-white'
                        : 'text-slate-500'
                    }`}
                  >
                    All
                  </button>
                  <button
                    onClick={() => setStatusFilter('sufficient')}
                    className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                      statusFilter === 'sufficient'
                        ? 'bg-emerald-500 text-white shadow-xs'
                        : 'text-emerald-600 dark:text-emerald-400'
                    }`}
                  >
                    Green ({result.summary.sufficientStockCount})
                  </button>
                  <button
                    onClick={() => setStatusFilter('partial')}
                    className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                      statusFilter === 'partial'
                        ? 'bg-purple-600 text-white shadow-xs'
                        : 'text-purple-600 dark:text-purple-400'
                    }`}
                  >
                    Purple ({result.summary.partialStockCount})
                  </button>
                  <button
                    onClick={() => setStatusFilter('no_stock')}
                    className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                      statusFilter === 'no_stock'
                        ? 'bg-rose-500 text-white shadow-xs'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    Red ({result.summary.noStockCount})
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* =================================================================
              TAB 1 CONTENT: ALLOCATED SALES ORDERS TABLE
              ================================================================= */}
          {activeTab === 'sales' && (
            <div className="overflow-x-auto max-h-[600px] overflow-y-auto">
              <table className="w-full text-left text-xs border-collapse">
                <thead className="sticky top-0 bg-slate-100 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 z-10">
                  <tr className="text-[11px] font-black text-slate-700 dark:text-slate-300">
                    <th className="p-3">#</th>
                    <th className="p-3">Sales Order No</th>
                    <th className="p-3">Extracted SKU</th>
                    <th className="p-3">Item SKU Code (AM)</th>
                    <th className="p-3">Matched Customer Order</th>
                    <th className="p-3 text-center">Allocated Qty</th>
                    <th className="p-3 text-center">Available Stock</th>
                    <th className="p-3 text-center">Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-medium">
                  {filteredSalesOrders.slice(0, 300).map((row, idx) => {
                    const isSufficient = row.status === 'sufficient';
                    const isPartial = row.status === 'partial';

                    return (
                      <tr
                        key={idx}
                        className={`transition-colors ${
                          isSufficient
                            ? 'bg-emerald-50/70 hover:bg-emerald-100/70 dark:bg-emerald-950/20 dark:hover:bg-emerald-950/40 text-emerald-900 dark:text-emerald-200'
                            : isPartial
                            ? 'bg-purple-50/70 hover:bg-purple-100/70 dark:bg-purple-950/20 dark:hover:bg-purple-950/40 text-purple-900 dark:text-purple-200'
                            : 'bg-rose-50/70 hover:bg-rose-100/70 dark:bg-rose-950/20 dark:hover:bg-rose-950/40 text-rose-900 dark:text-rose-200'
                        }`}
                      >
                        <td className="p-3 text-slate-400 text-[10px]">{idx + 1}</td>
                        <td className="p-3 font-bold font-mono">{row.orderNo}</td>
                        <td className="p-3 font-black text-cyan-700 dark:text-cyan-300">
                          {row.extractedSku}
                        </td>
                        <td className="p-3 text-slate-600 dark:text-slate-400 font-mono text-[11px]">
                          {row.itemSkuCode}
                        </td>
                        <td className="p-3 font-mono font-medium">
                          {row.matchedCustomerOrderNo}
                        </td>
                        <td className="p-3 text-center">
                          <span
                            className={`inline-block px-2.5 py-0.5 rounded-full text-xs font-black ${
                              row.inventoryQty > 0
                                ? 'bg-emerald-200 text-emerald-900 dark:bg-emerald-900 dark:text-emerald-200'
                                : 'bg-slate-200 text-slate-700 dark:bg-slate-800 dark:text-slate-400'
                            }`}
                          >
                            {row.inventoryQty}
                          </span>
                        </td>
                        <td className="p-3 text-center font-bold">
                          {row.availableInventory}
                        </td>
                        <td className="p-3 text-center">
                          <span
                            className={`inline-block px-2.5 py-0.5 rounded-full text-[10px] font-black uppercase tracking-wider ${
                              isSufficient
                                ? 'bg-emerald-500 text-white'
                                : isPartial
                                ? 'bg-purple-600 text-white'
                                : 'bg-rose-500 text-white'
                            }`}
                          >
                            {isSufficient
                              ? 'Sufficient (Green)'
                              : isPartial
                              ? 'Partial (Purple)'
                              : 'No Stock (Red)'}
                          </span>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
              {filteredSalesOrders.length > 300 && (
                <div className="p-3 text-center text-xs font-bold text-slate-500 bg-slate-50 dark:bg-slate-800/50">
                  Showing first 300 of {filteredSalesOrders.length} orders. Export Excel to view complete dataset.
                </div>
              )}
            </div>
          )}

          {/* =================================================================
              TAB 2 CONTENT: UNMATCHED CUSORDER
              ================================================================= */}
          {activeTab === 'unmatched' && (
            <div className="p-6">
              {result.summary.unmatchedCusOrdersCount === 0 ? (
                <div className="text-center py-12">
                  <CheckCircle2 className="w-12 h-12 text-emerald-500 mx-auto mb-3" />
                  <h3 className="text-base font-black text-slate-800 dark:text-slate-200">
                    All Customer Orders Matched!
                  </h3>
                  <p className="text-xs text-slate-500 mt-1">
                    Every single order present in the CUSORDER file exists in SALESORDER.
                  </p>
                </div>
              ) : (
                <div className="space-y-4">
                  <div className="p-4 rounded-2xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-900 flex items-center justify-between">
                    <div>
                      <h4 className="text-sm font-black text-rose-900 dark:text-rose-200">
                        {result.summary.unmatchedCusOrdersCount} Orders in CUSORDER are Missing from SALESORDER
                      </h4>
                      <p className="text-xs text-rose-700 dark:text-rose-300 mt-0.5">
                        These customer orders were not found during the XLOOKUP matching process.
                      </p>
                    </div>
                  </div>

                  <div className="overflow-x-auto border rounded-2xl border-slate-200 dark:border-slate-800">
                    <table className="w-full text-left text-xs">
                      <thead className="bg-slate-50 dark:bg-slate-800 text-[11px] font-black text-slate-700 dark:text-slate-300">
                        <tr>
                          <th className="p-3">#</th>
                          <th className="p-3">Customer Order No</th>
                          <th className="p-3">Status</th>
                          <th className="p-3">Action Required</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-medium">
                        {result.summary.unmatchedCusOrdersList.map((ord, idx) => (
                          <tr key={idx} className="hover:bg-slate-50/50 dark:hover:bg-slate-800/40">
                            <td className="p-3 text-slate-400">{idx + 1}</td>
                            <td className="p-3 font-mono font-bold text-rose-600 dark:text-rose-400">
                              {ord}
                            </td>
                            <td className="p-3 text-slate-600 dark:text-slate-400">
                              Missing in Sales Orders
                            </td>
                            <td className="p-3 text-slate-500">
                              Verify order dispatch or cancellation status
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* =================================================================
              TAB 3 CONTENT: CLEANED INVENTORY (PICK ID == 0)
              ================================================================= */}
          {activeTab === 'inventory' && (
            <div className="p-6">
              <div className="mb-4 flex items-center justify-between p-4 rounded-2xl bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-900">
                <div>
                  <h4 className="text-xs font-black text-emerald-900 dark:text-emerald-200 uppercase tracking-wide">
                    Cleaned Inventory Stock ({result.summary.inventoryRowsKept} Rows Kept)
                  </h4>
                  <p className="text-[11px] text-emerald-700 dark:text-emerald-300 mt-0.5">
                    Kept rows where {result.summary.bgColLetter} = 0 or blank. Removed {result.summary.inventoryRowsDeleted} rows where {result.summary.bgColLetter} &ne; 0.
                  </p>
                </div>
                <div className="text-right">
                  <span className="text-xs font-bold text-slate-500">Total Warehouse Stock:</span>
                  <div className="text-lg font-black text-emerald-700 dark:text-emerald-300">
                    {result.summary.totalWarehouseStock} units
                  </div>
                </div>
              </div>

              <div className="overflow-x-auto max-h-[500px] overflow-y-auto border rounded-2xl border-slate-200 dark:border-slate-800">
                <table className="w-full text-left text-xs border-collapse">
                  <thead className="sticky top-0 bg-slate-100 dark:bg-slate-800 text-[11px] font-black text-slate-700 dark:text-slate-300">
                    <tr>
                      <th className="p-3">#</th>
                      {result.cleanedInventoryHeaders.slice(0, 40).map((h, i) => (
                        <th key={i} className="p-3 whitespace-nowrap">
                          {h || `Col ${i + 1}`}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-medium">
                    {result.cleanedInventory.slice(0, 200).map((row, idx) => (
                      <tr key={idx} className="hover:bg-slate-50 dark:hover:bg-slate-800/50">
                        <td className="p-3 text-slate-400 text-[10px]">{idx + 1}</td>
                        {row.slice(0, 40).map((cell: any, cIdx: number) => (
                          <td key={cIdx} className="p-3 whitespace-nowrap text-slate-700 dark:text-slate-300">
                            {String(cell ?? '')}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* =================================================================
              TAB 4 CONTENT: LOAD LOG
              ================================================================= */}
          {activeTab === 'logs' && (
            <div className="p-6">
              <div className="overflow-x-auto border rounded-2xl border-slate-200 dark:border-slate-800">
                <table className="w-full text-left text-xs border-collapse">
                  <thead className="bg-slate-100 dark:bg-slate-800 text-[11px] font-black text-slate-700 dark:text-slate-300">
                    <tr>
                      <th className="p-3">File Name</th>
                      <th className="p-3">File Path</th>
                      <th className="p-3">Load Date &amp; Time</th>
                      <th className="p-3">Status</th>
                      <th className="p-3 text-center">Row Count</th>
                      <th className="p-3">Category</th>
                      <th className="p-3">Details</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-medium">
                    {result.logs.map((log, idx) => (
                      <tr key={idx} className="hover:bg-slate-50 dark:hover:bg-slate-800/50">
                        <td className="p-3 font-bold text-slate-800 dark:text-slate-200">
                          {log.fileName}
                        </td>
                        <td className="p-3 text-slate-500 truncate max-w-xs">{log.filePath}</td>
                        <td className="p-3 font-mono text-[11px] text-slate-600 dark:text-slate-400">
                          {log.loadDateTime}
                        </td>
                        <td className="p-3">
                          <span
                            className={`inline-block px-2.5 py-0.5 rounded-full text-[10px] font-black uppercase tracking-wider ${
                              log.isSuccess
                                ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300'
                                : 'bg-rose-100 text-rose-800 dark:bg-rose-950 dark:text-rose-300'
                            }`}
                          >
                            {log.status}
                          </span>
                        </td>
                        <td className="p-3 text-center font-bold">{log.rowCount}</td>
                        <td className="p-3 text-slate-600 dark:text-slate-400">{log.category}</td>
                        <td className="p-3 text-slate-500 text-[11px]">{log.errorDetails}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
