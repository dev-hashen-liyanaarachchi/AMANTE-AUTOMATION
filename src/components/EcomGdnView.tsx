import React, { useState, useMemo, useRef } from 'react';
import {
  FileSpreadsheet,
  Upload,
  Play,
  Download,
  FolderArchive,
  RefreshCw,
  Trash2,
  CheckCircle2,
  AlertTriangle,
  Search,
  Copy,
  Layers,
  ChevronLeft,
  ChevronRight,
  Filter,
  Check,
  FileText,
  Truck,
  ArrowRightLeft,
  PackageCheck,
  Mail,
} from 'lucide-react';
import {
  OutboundOrderMapping,
  ReconRow,
  UniwareUploadRow,
  SummaryRow,
  EcomGdnProcessResult,
  parseFileTo2DArray,
  combine2DArrays,
  parseOutboundOrdersInput,
  parseSummarySheetInput,
  executeImportAndReconcile,
  exportEcomGdnExcel,
  exportUniwareUploadCsv,
  exportEcomGdnZip,
  copyReconTableForEmail,
  copySummaryTableForEmail,
  formatDateTime,
} from '../lib/ecomGdnEngine';

interface EcomGdnViewProps {
  isDark: boolean;
  selectedCustomer: string;
  notify: (type: 'success' | 'error' | 'info', message: string) => void;
}

type TabType =
  | 'recon'
  | 'uniware'
  | 'summary'
  | 'cleaned_sales'
  | 'cleaned_load'
  | 'target_orders';

export const EcomGdnView: React.FC<EcomGdnViewProps> = ({
  isDark,
  selectedCustomer,
  notify,
}) => {
  // --------------------------------------------------------------------------
  // File & Raw Data States
  // --------------------------------------------------------------------------
  const [salesFiles, setSalesFiles] = useState<File[]>([]);
  const [salesOrderRows, setSalesOrderRows] = useState<any[][]>([]);

  const [loadFiles, setLoadFiles] = useState<File[]>([]);
  const [loadRows, setLoadRows] = useState<any[][]>([]);

  const [outboundFile, setOutboundFile] = useState<File | null>(null);
  const [outboundOrdersText, setOutboundOrdersText] = useState<string>('');
  const [showTextPaste, setShowTextPaste] = useState<boolean>(false);
  const [outboundMappings, setOutboundMappings] = useState<OutboundOrderMapping[]>([]);

  const [summaryFile, setSummaryFile] = useState<File | null>(null);
  const [summaryTemplate, setSummaryTemplate] = useState<
    { pickId: string; reqPCS: number; reqOrders: number }[]
  >([]);

  // Processing & Exporting State
  const [isProcessing, setIsProcessing] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [showGdnEmailModal, setShowGdnEmailModal] = useState<boolean>(false);
  const [processedResult, setProcessedResult] = useState<EcomGdnProcessResult | null>(null);

  // Tabs & Filters
  const [activeTab, setActiveTab] = useState<TabType>('recon');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [onlyIssuesFilter, setOnlyIssuesFilter] = useState<boolean>(false);

  // Pagination for Recon Report Table
  const [reconPage, setReconPage] = useState<number>(1);
  const pageSize = 25;

  // Copy status
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  // File Input Refs
  const salesInputRef = useRef<HTMLInputElement>(null);
  const loadInputRef = useRef<HTMLInputElement>(null);
  const outboundInputRef = useRef<HTMLInputElement>(null);
  const summaryInputRef = useRef<HTMLInputElement>(null);

  // --------------------------------------------------------------------------
  // Handlers for File Uploads
  // --------------------------------------------------------------------------
  // 1. Sales Order Files Upload (Single or Multi)
  const handleSalesFilesUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const files = Array.from(e.target.files);
    setSalesFiles(files);

    try {
      const parsedArrays: any[][][] = [];
      for (const f of files) {
        const arr = await parseFileTo2DArray(f);
        if (arr.length > 0) parsedArrays.push(arr);
      }
      const combined = combine2DArrays(parsedArrays);
      if (combined.length < 2) {
        notify('error', 'Sales Order file(s) had no valid rows.');
        return;
      }
      setSalesOrderRows(combined);
      notify(
        'success',
        `Loaded ${files.length} Sales Order file(s) with ${(combined.length - 1).toLocaleString()} rows.`
      );
    } catch (err: any) {
      notify('error', `Failed reading Sales Order files: ${err.message}`);
    }
  };

  // 2. Load / Outbound Reports Upload (Multiple Files)
  const handleLoadFilesUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const files = Array.from(e.target.files);
    setLoadFiles(files);

    try {
      const parsedArrays: any[][][] = [];
      for (const f of files) {
        const arr = await parseFileTo2DArray(f);
        if (arr.length > 0) parsedArrays.push(arr);
      }
      const combined = combine2DArrays(parsedArrays);
      if (combined.length < 2) {
        notify('error', 'Outbound Load report(s) had no valid rows.');
        return;
      }
      setLoadRows(combined);
      notify(
        'success',
        `Loaded ${files.length} Outbound Load file(s) with ${(combined.length - 1).toLocaleString()} rows.`
      );
    } catch (err: any) {
      notify('error', `Failed reading Load report files: ${err.message}`);
    }
  };

  // 3. Outbound Orders Upload (File)
  const handleOutboundFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    setOutboundFile(file);

    try {
      const arr = await parseFileTo2DArray(file);
      const mappings = parseOutboundOrdersInput(arr);
      if (mappings.length === 0) {
        notify('error', 'No valid Order Numbers found in Outbound Orders file.');
        return;
      }
      setOutboundMappings(mappings);
      notify(
        'success',
        `Loaded ${mappings.length.toLocaleString()} Target Outbound Orders from ${file.name}.`
      );
    } catch (err: any) {
      notify('error', `Failed reading Outbound Orders file: ${err.message}`);
    }
  };

  // 3b. Outbound Orders Text Paste
  const handleApplyTextOutbound = () => {
    const mappings = parseOutboundOrdersInput(undefined, outboundOrdersText);
    if (mappings.length === 0) {
      notify('error', 'Please enter at least one valid Order Number in the text box.');
      return;
    }
    setOutboundMappings(mappings);
    setOutboundFile(null);
    notify(
      'success',
      `Parsed ${mappings.length.toLocaleString()} Target Outbound Orders from text paste.`
    );
  };

  // 4. Summary Sheet Upload (Optional)
  const handleSummaryFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    setSummaryFile(file);

    try {
      const arr = await parseFileTo2DArray(file);
      const template = parseSummarySheetInput(arr);
      setSummaryTemplate(template);
      notify(
        'success',
        `Loaded Summary sheet template with ${template.length} Pick ID targets.`
      );
    } catch (err: any) {
      notify('error', `Failed reading Summary file: ${err.message}`);
    }
  };

  // --------------------------------------------------------------------------
  // RUN RECONCILIATION & PROCESS
  // --------------------------------------------------------------------------
  const handleRunReconciliation = () => {
    if (salesOrderRows.length < 2) {
      notify('error', 'Please load Uniware Sales Order file(s) first.');
      return;
    }
    if (loadRows.length < 2) {
      notify('error', 'Please load Outbound Load report file(s) first.');
      return;
    }
    if (outboundMappings.length === 0) {
      notify('error', 'Please provide Target Outbound Orders (via file or text paste).');
      return;
    }

    setIsProcessing(true);

    // Timeout ensures immediate DOM repaint of spinner & disabled button
    setTimeout(() => {
      try {
        const result = executeImportAndReconcile(
          salesOrderRows,
          loadRows,
          outboundMappings,
          summaryTemplate.length > 0 ? summaryTemplate : undefined
        );

        setProcessedResult(result);
        setReconPage(1);

        notify(
          'success',
          `Reconciliation completed! ${result.reconRows.length.toLocaleString()} items analyzed. OK: ${result.kpis.reconOkCount}, Issues: ${result.kpis.reconIssueCount}. Uniware Upload: ${result.uniwareRows.length} packages.`
        );
      } catch (err: any) {
        notify('error', `Reconciliation error: ${err.message}`);
      } finally {
        setIsProcessing(false);
      }
    }, 60);
  };

  // Reset All
  const handleResetAll = () => {
    setSalesFiles([]);
    setSalesOrderRows([]);
    setLoadFiles([]);
    setLoadRows([]);
    setOutboundFile(null);
    setOutboundOrdersText('');
    setOutboundMappings([]);
    setSummaryFile(null);
    setSummaryTemplate([]);
    setProcessedResult(null);
    setSearchQuery('');
    setOnlyIssuesFilter(false);
    setReconPage(1);
    notify('info', 'All ECOM GDN sheets and data cleared.');
  };

  // --------------------------------------------------------------------------
  // EXPORT HANDLERS
  // --------------------------------------------------------------------------
  // 1. Export Excel
  const handleExportExcel = async () => {
    if (!processedResult) return;
    setIsExporting(true);

    try {
      const blob = await exportEcomGdnExcel(processedResult);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const dt = formatDateTime().replace(/:/g, '-');
      a.download = `ECOM RECONCILATION ${dt}.xlsx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      notify('success', 'ECOM Reconciliation Excel workbook exported successfully!');
    } catch (err: any) {
      notify('error', `Excel export failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  // 2. Export Uniware Upload CSV
  const handleExportUniwareCsv = () => {
    if (!processedResult) return;
    setIsExporting(true);

    try {
      const blob = exportUniwareUploadCsv(processedResult);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const dt = formatDateTime().replace(/:/g, '-');
      a.download = `UNIWARE UPLOAD ${dt}.csv`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      notify('success', 'UNIWARE Upload CSV exported successfully!');
    } catch (err: any) {
      notify('error', `CSV export failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  // 3. Export ZIP Package
  const handleExportZip = async () => {
    if (!processedResult) return;
    setIsExporting(true);

    try {
      const blob = await exportEcomGdnZip(processedResult);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const dt = formatDateTime().replace(/:/g, '-');
      a.download = `ECOM_GDN_PACKAGE_${dt}.zip`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      notify('success', 'ECOM GDN Complete ZIP Package exported successfully!');
    } catch (err: any) {
      notify('error', `ZIP export failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  // 4. Copy Recon Table for Email
  const handleCopyRecon = async () => {
    if (!processedResult || processedResult.reconRows.length === 0) return;
    try {
      await copyReconTableForEmail(filteredReconRows);
      setCopiedKey('recon');
      setTimeout(() => setCopiedKey(null), 3000);
      notify(
        'success',
        'Reconciliation Table copied with full colors and borders! Ready to paste into Email or Excel.'
      );
    } catch (err: any) {
      notify('error', `Copy failed: ${err.message}`);
    }
  };

  // 5. Copy Summary Table for Email
  const handleCopySummary = async () => {
    if (!processedResult || processedResult.summaryRows.length === 0) return;
    try {
      await copySummaryTableForEmail(processedResult.summaryRows);
      setCopiedKey('summary');
      setTimeout(() => setCopiedKey(null), 3000);
      notify(
        'success',
        'Summary Table copied with full formatting! Ready to paste into Email or Excel.'
      );
    } catch (err: any) {
      notify('error', `Copy failed: ${err.message}`);
    }
  };

  // --------------------------------------------------------------------------
  // FILTERED DATA
  // --------------------------------------------------------------------------
  const filteredReconRows = useMemo(() => {
    if (!processedResult) return [];
    let rows = processedResult.reconRows;

    if (onlyIssuesFilter) {
      rows = rows.filter((r) => r.status === 'Issue');
    }

    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase().trim();
      rows = rows.filter(
        (r) =>
          r.orderNo.toLowerCase().includes(q) ||
          r.sku.toLowerCase().includes(q) ||
          r.loadId.toLowerCase().includes(q) ||
          r.courier.toLowerCase().includes(q) ||
          r.invoiceCode.toLowerCase().includes(q) ||
          r.packageCode.toLowerCase().includes(q)
      );
    }

    return rows;
  }, [processedResult, onlyIssuesFilter, searchQuery]);

  // Paginated rows for Recon Report
  const totalReconPages = Math.max(1, Math.ceil(filteredReconRows.length / pageSize));
  const paginatedReconRows = useMemo(() => {
    const start = (reconPage - 1) * pageSize;
    return filteredReconRows.slice(start, start + pageSize);
  }, [filteredReconRows, reconPage, pageSize]);

  return (
    <div className="space-y-6">
      {/* ===================================================================
          ROW 1: 4 KPI METRIC CARDS
          =================================================================== */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        {/* Metric 1: Target Orders */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span
              className={`text-[11px] font-black uppercase tracking-wider ${
                isDark ? 'text-slate-400' : 'text-slate-500'
              }`}
            >
              Target Outbound Orders
            </span>
            <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center text-blue-500">
              <PackageCheck className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3 flex items-baseline justify-between">
            <div className={`text-2xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
              {outboundMappings.length.toLocaleString()}
            </div>
            <span
              className={`text-xs font-bold px-2 py-0.5 rounded-full ${
                outboundMappings.length > 0
                  ? 'bg-blue-500/10 text-blue-500 border border-blue-500/20'
                  : 'bg-slate-500/10 text-slate-400'
              }`}
            >
              {outboundMappings.length > 0 ? 'Loaded' : 'Pending'}
            </span>
          </div>
          <p className={`text-xs mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
            Outbound Orders Sheet Filter List
          </p>
        </div>

        {/* Metric 2: Sales Order Match */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span
              className={`text-[11px] font-black uppercase tracking-wider ${
                isDark ? 'text-slate-400' : 'text-slate-500'
              }`}
            >
              Sales Orders Matched
            </span>
            <div className="w-8 h-8 rounded-lg bg-indigo-500/10 flex items-center justify-center text-indigo-500">
              <FileSpreadsheet className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3 flex items-baseline justify-between">
            <div className={`text-2xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
              {processedResult
                ? processedResult.kpis.matchedSalesOrders.toLocaleString()
                : salesOrderRows.length > 1
                ? `${(salesOrderRows.length - 1).toLocaleString()} rows`
                : '0'}
            </div>
            <span
              className={`text-xs font-bold px-2 py-0.5 rounded-full ${
                processedResult
                  ? 'bg-emerald-500/10 text-emerald-500 border border-emerald-500/20'
                  : salesOrderRows.length > 1
                  ? 'bg-indigo-500/10 text-indigo-500'
                  : 'bg-slate-500/10 text-slate-400'
              }`}
            >
              {processedResult
                ? `${processedResult.kpis.matchedSalesUnits} Pcs`
                : salesFiles.length > 0
                ? `${salesFiles.length} file(s)`
                : 'Pending'}
            </span>
          </div>
          <p className={`text-xs mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
            Cleaned with +Qty column
          </p>
        </div>

        {/* Metric 3: Scanned Outbound Load */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span
              className={`text-[11px] font-black uppercase tracking-wider ${
                isDark ? 'text-slate-400' : 'text-slate-500'
              }`}
            >
              Scanned Outbound Load
            </span>
            <div className="w-8 h-8 rounded-lg bg-teal-500/10 flex items-center justify-center text-teal-500">
              <Truck className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3 flex items-baseline justify-between">
            <div className={`text-2xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
              {processedResult
                ? `${processedResult.kpis.dispatchedUnits.toLocaleString()} Pcs`
                : loadRows.length > 1
                ? `${(loadRows.length - 1).toLocaleString()} rows`
                : '0'}
            </div>
            <span
              className={`text-xs font-bold px-2 py-0.5 rounded-full ${
                processedResult
                  ? 'bg-teal-500/10 text-teal-500 border border-teal-500/20'
                  : loadFiles.length > 0
                  ? 'bg-teal-500/10 text-teal-500'
                  : 'bg-slate-500/10 text-slate-400'
              }`}
            >
              {processedResult
                ? `${processedResult.kpis.matchedLoadRecords} Records`
                : loadFiles.length > 0
                ? `${loadFiles.length} file(s)`
                : 'Pending'}
            </span>
          </div>
          <p className={`text-xs mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
            Cleaned & AMANTE- stripped
          </p>
        </div>

        {/* Metric 4: Reconciliation Status */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span
              className={`text-[11px] font-black uppercase tracking-wider ${
                isDark ? 'text-slate-400' : 'text-slate-500'
              }`}
            >
              Reconciliation Status
            </span>
            <div
              className={`w-8 h-8 rounded-lg flex items-center justify-center ${
                processedResult && processedResult.kpis.reconIssueCount > 0
                  ? 'bg-rose-500/10 text-rose-500'
                  : 'bg-emerald-500/10 text-emerald-500'
              }`}
            >
              <ArrowRightLeft className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3 flex items-baseline justify-between">
            <div
              className={`text-2xl font-black ${
                processedResult && processedResult.kpis.reconIssueCount > 0
                  ? 'text-rose-500'
                  : isDark
                  ? 'text-white'
                  : 'text-slate-900'
              }`}
            >
              {processedResult
                ? processedResult.kpis.reconIssueCount === 0
                  ? 'ALL OK'
                  : `${processedResult.kpis.reconIssueCount} Issues`
                : 'Not Run'}
            </div>
            <span
              className={`text-xs font-bold px-2 py-0.5 rounded-full ${
                processedResult
                  ? processedResult.kpis.reconIssueCount === 0
                    ? 'bg-emerald-500/10 text-emerald-500 border border-emerald-500/20'
                    : 'bg-rose-500/10 text-rose-500 border border-rose-500/20'
                  : 'bg-slate-500/10 text-slate-400'
              }`}
            >
              {processedResult
                ? `${processedResult.reconRows.length} Items`
                : 'Ready'}
            </span>
          </div>
          <p className={`text-xs mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
            {processedResult
              ? `Net Variance: ${processedResult.kpis.totalVariance} units`
              : 'Matches Sales Qty vs Scanned Load Qty'}
          </p>
        </div>
      </div>

      {/* ===================================================================
          ROW 2: FILE UPLOAD CARDS & PIPELINE CONTROLS
          =================================================================== */}
      <div
        className={`p-5 rounded-2xl border-2 space-y-4 ${
          isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          {/* File Upload Buttons */}
          <div className="flex flex-wrap items-center gap-2.5">
            {/* Step 1: Uniware Sales Report (Single or Multi) */}
            <input
              ref={salesInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={handleSalesFilesUpload}
            />
            <button
              onClick={() => salesInputRef.current?.click()}
              className={`px-3.5 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-2 transition-all cursor-pointer active:scale-95 ${
                salesOrderRows.length > 1
                  ? isDark
                    ? 'bg-indigo-950/40 border-indigo-600/60 text-indigo-400'
                    : 'bg-indigo-50 border-indigo-300 text-indigo-700'
                  : isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-300 hover:border-slate-600'
                  : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 shadow-sm'
              }`}
            >
              <Upload className="w-4 h-4" />
              <span>
                {salesOrderRows.length > 1
                  ? `1. Sales Orders: ${(salesOrderRows.length - 1).toLocaleString()} rows (${
                      salesFiles.length
                    } files)`
                  : '1. Load Sales Order Report'}
              </span>
            </button>

            {/* Step 2: Outbound Report / Load (Multi-files) */}
            <input
              ref={loadInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={handleLoadFilesUpload}
            />
            <button
              onClick={() => loadInputRef.current?.click()}
              className={`px-3.5 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-2 transition-all cursor-pointer active:scale-95 ${
                loadRows.length > 1
                  ? isDark
                    ? 'bg-teal-950/40 border-teal-600/60 text-teal-400'
                    : 'bg-teal-50 border-teal-300 text-teal-700'
                  : isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-300 hover:border-slate-600'
                  : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 shadow-sm'
              }`}
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>
                {loadRows.length > 1
                  ? `2. Load Reports: ${(loadRows.length - 1).toLocaleString()} rows (${
                      loadFiles.length
                    } files)`
                  : '2. Load Outbound Reports (Multi)'}
              </span>
            </button>

            {/* Step 3: Outbound Orders List (File or Paste) */}
            <input
              ref={outboundInputRef}
              type="file"
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={handleOutboundFileUpload}
            />
            <div className="flex items-center space-x-1">
              <button
                onClick={() => outboundInputRef.current?.click()}
                className={`px-3.5 py-2 rounded-l-xl border-2 text-xs font-bold flex items-center space-x-2 transition-all cursor-pointer active:scale-95 ${
                  outboundMappings.length > 0
                    ? isDark
                      ? 'bg-blue-950/40 border-blue-600/60 text-blue-400'
                      : 'bg-blue-50 border-blue-300 text-blue-700'
                    : isDark
                    ? 'bg-slate-800 border-slate-700 text-slate-300 hover:border-slate-600'
                    : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 shadow-sm'
                }`}
              >
                <PackageCheck className="w-4 h-4" />
                <span>
                  {outboundMappings.length > 0
                    ? `3. Target Orders: ${outboundMappings.length.toLocaleString()}`
                    : '3. Load Outbound Orders'}
                </span>
              </button>
              <button
                onClick={() => setShowTextPaste(!showTextPaste)}
                className={`px-2.5 py-2 rounded-r-xl border-2 border-l-0 text-xs font-bold transition-all cursor-pointer ${
                  showTextPaste
                    ? 'bg-blue-600 border-blue-500 text-white'
                    : isDark
                    ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-white'
                    : 'bg-slate-100 border-slate-200 text-slate-600'
                }`}
                title="Paste Order Numbers directly"
              >
                Paste
              </button>
            </div>

            {/* Step 4: Summary Sheet (Optional) */}
            <input
              ref={summaryInputRef}
              type="file"
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={handleSummaryFileUpload}
            />
            <button
              onClick={() => summaryInputRef.current?.click()}
              className={`px-3 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                summaryTemplate.length > 0
                  ? isDark
                    ? 'bg-purple-950/40 border-purple-600/60 text-purple-400'
                    : 'bg-purple-50 border-purple-300 text-purple-700'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700/80 text-slate-400 hover:border-slate-600'
                  : 'bg-slate-50 border-slate-200 text-slate-500 hover:bg-slate-100'
              }`}
              title="Optional: Load existing Summary Sheet template with Pick ID targets"
            >
              <FileText className="w-3.5 h-3.5" />
              <span>
                {summaryTemplate.length > 0
                  ? `Summary: ${summaryTemplate.length} Targets`
                  : '4. Summary Sheet (Optional)'}
              </span>
            </button>
          </div>

          {/* Action Execution Buttons */}
          <div className="flex items-center space-x-2.5 shrink-0">
            <button
              onClick={handleResetAll}
              className={`px-3.5 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-rose-400 hover:border-rose-500/40'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:text-rose-600 hover:border-rose-300'
              }`}
            >
              <Trash2 className="w-4 h-4" />
              <span>Clear</span>
            </button>

            {/* Run Reconciliation Button (with loading spinner & pointer-events-none) */}
            <button
              onClick={handleRunReconciliation}
              disabled={isProcessing}
              className={`px-5 py-2 rounded-xl text-xs font-black text-white flex items-center space-x-2 transition-all shadow-lg border-2 ${
                isProcessing
                  ? 'bg-blue-700 border-blue-500 opacity-60 cursor-not-allowed pointer-events-none'
                  : 'bg-blue-600 hover:bg-blue-500 border-blue-400 shadow-blue-600/30 cursor-pointer active:scale-95'
              }`}
            >
              {isProcessing ? (
                <RefreshCw className="w-4 h-4 animate-spin" />
              ) : (
                <Play className="w-4 h-4 fill-white" />
              )}
              <span>
                {isProcessing
                  ? 'Reconciling Sales & Load Scans...'
                  : 'Run Reconciliation & GDN'}
              </span>
            </button>

            {/* Outlook Email Draft (.eml) - ALWAYS VISIBLE */}
            <button
              onClick={() => {
                if (!processedResult) {
                  notify('error', 'Please load Sales & Load files and run reconciliation first before creating email draft.');
                  return;
                }
                setShowGdnEmailModal(true);
              }}
              className={`px-4 py-2 rounded-xl text-xs font-black text-white flex items-center space-x-2 transition-all shadow-md border-2 cursor-pointer active:scale-95 ${
                processedResult
                  ? 'bg-gradient-to-r from-sky-600 via-blue-600 to-indigo-600 hover:from-sky-500 hover:to-indigo-500 border-sky-400 shadow-sky-600/30'
                  : 'bg-slate-700/80 hover:bg-slate-700 border-slate-600 text-slate-300'
              }`}
              title="Create RFC-822 Outlook Draft Email (.eml) with Reconciled Excel & Uniware CSV attached"
            >
              <Mail className="w-4 h-4" />
              <span>Outlook Email (.eml)</span>
              {processedResult && (
                <span className="w-2 h-2 rounded-full bg-emerald-400 animate-pulse" />
              )}
            </button>
          </div>
        </div>

        {/* Optional Text Paste Drawer for Target Orders */}
        {showTextPaste && (
          <div
            className={`p-4 rounded-xl border-2 space-y-3 ${
              isDark ? 'bg-slate-800/60 border-slate-700' : 'bg-slate-50 border-slate-200'
            }`}
          >
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold">
                Paste Target Order Numbers & Tracking Numbers (One per line or Tab/Comma separated)
              </span>
              <button
                onClick={() => setShowTextPaste(false)}
                className="text-xs text-slate-400 hover:text-slate-200"
              >
                Close
              </button>
            </div>
            <textarea
              rows={4}
              placeholder="e.g.:&#10;1054321&#9;TRK123456789&#10;1054322&#9;TRK123456790"
              value={outboundOrdersText}
              onChange={(e) => setOutboundOrdersText(e.target.value)}
              className={`w-full p-2.5 rounded-lg text-xs font-mono border ${
                isDark
                  ? 'bg-slate-900 border-slate-700 text-slate-200'
                  : 'bg-white border-slate-300 text-slate-800'
              }`}
            />
            <div className="flex justify-end">
              <button
                onClick={handleApplyTextOutbound}
                className="px-4 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white text-xs font-bold cursor-pointer"
              >
                Apply Pasted Orders
              </button>
            </div>
          </div>
        )}

        {/* Step 5: Export Buttons (Enabled when processedResult is available) */}
        {processedResult && (
          <div className="pt-3 border-t border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center space-x-2 text-xs font-bold text-emerald-500">
              <CheckCircle2 className="w-4 h-4" />
              <span>
                Processed {processedResult.reconRows.length.toLocaleString()} Items across{' '}
                {processedResult.kpis.matchedSalesOrders} Orders. Uniware Upload:{' '}
                {processedResult.uniwareRows.length} Packages.
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {/* Copy Recon Table */}
              <button
                onClick={handleCopyRecon}
                className={`px-3 py-1.5 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                  copiedKey === 'recon'
                    ? 'bg-emerald-600 border-emerald-500 text-white'
                    : isDark
                    ? 'bg-slate-800 border-slate-700 text-slate-300 hover:text-white'
                    : 'bg-slate-100 border-slate-200 text-slate-700 hover:bg-slate-200'
                }`}
                title="Copy Reconciliation Table with Colors & Borders for Email"
              >
                {copiedKey === 'recon' ? (
                  <Check className="w-3.5 h-3.5" />
                ) : (
                  <Copy className="w-3.5 h-3.5" />
                )}
                <span>{copiedKey === 'recon' ? 'Recon Copied!' : 'Copy Recon'}</span>
              </button>

              {/* Copy Summary Table */}
              <button
                onClick={handleCopySummary}
                className={`px-3 py-1.5 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                  copiedKey === 'summary'
                    ? 'bg-emerald-600 border-emerald-500 text-white'
                    : isDark
                    ? 'bg-slate-800 border-slate-700 text-slate-300 hover:text-white'
                    : 'bg-slate-100 border-slate-200 text-slate-700 hover:bg-slate-200'
                }`}
                title="Copy Summary Table with full formatting for Email"
              >
                {copiedKey === 'summary' ? (
                  <Check className="w-3.5 h-3.5" />
                ) : (
                  <Copy className="w-3.5 h-3.5" />
                )}
                <span>{copiedKey === 'summary' ? 'Summary Copied!' : 'Copy Summary'}</span>
              </button>

              {/* Export Uniware Upload CSV */}
              <button
                onClick={handleExportUniwareCsv}
                disabled={isExporting}
                className={`px-4 py-2 rounded-xl border-2 text-xs font-black text-white bg-teal-600 hover:bg-teal-500 border-teal-400 shadow-md shadow-teal-600/20 flex items-center space-x-2 transition-all ${
                  isExporting
                    ? 'opacity-60 cursor-not-allowed pointer-events-none'
                    : 'cursor-pointer active:scale-95'
                }`}
              >
                {isExporting ? (
                  <RefreshCw className="w-4 h-4 animate-spin" />
                ) : (
                  <Download className="w-4 h-4" />
                )}
                <span>{isExporting ? 'Exporting...' : 'Export Uniware CSV'}</span>
              </button>

              {/* Export Full Reconciled Excel Workbook */}
              <button
                onClick={handleExportExcel}
                disabled={isExporting}
                className={`px-4 py-2 rounded-xl border-2 text-xs font-black text-white bg-blue-600 hover:bg-blue-500 border-blue-400 shadow-md shadow-blue-600/20 flex items-center space-x-2 transition-all ${
                  isExporting
                    ? 'opacity-60 cursor-not-allowed pointer-events-none'
                    : 'cursor-pointer active:scale-95'
                }`}
              >
                {isExporting ? (
                  <RefreshCw className="w-4 h-4 animate-spin" />
                ) : (
                  <FileSpreadsheet className="w-4 h-4" />
                )}
                <span>{isExporting ? 'Exporting...' : 'Export Reconciled Excel (.xlsx)'}</span>
              </button>

              {/* Export ZIP Package */}
              <button
                onClick={handleExportZip}
                disabled={isExporting}
                className={`px-4 py-2 rounded-xl border-2 text-xs font-black text-white bg-indigo-600 hover:bg-indigo-500 border-indigo-400 shadow-md shadow-indigo-600/20 flex items-center space-x-2 transition-all ${
                  isExporting
                    ? 'opacity-60 cursor-not-allowed pointer-events-none'
                    : 'cursor-pointer active:scale-95'
                }`}
              >
                {isExporting ? (
                  <RefreshCw className="w-4 h-4 animate-spin" />
                ) : (
                  <FolderArchive className="w-4 h-4" />
                )}
                <span>{isExporting ? 'Packaging...' : 'Download ZIP'}</span>
              </button>
            </div>
          </div>
        )}
      </div>

      {/* ===================================================================
          ROW 3: TAB NAVIGATION & SEARCH / FILTER BAR
          =================================================================== */}
      <div
        className={`p-4 rounded-2xl border-2 space-y-4 ${
          isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          {/* Tabs */}
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              onClick={() => setActiveTab('recon')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'recon'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Reconciliation Report
              {processedResult && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedResult.reconRows.length}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('uniware')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'uniware'
                  ? 'bg-teal-600 text-white border-teal-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Uniware Upload
              {processedResult && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedResult.uniwareRows.length}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('summary')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'summary'
                  ? 'bg-indigo-600 text-white border-indigo-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Summary Sheet
              {processedResult && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedResult.summaryRows.length}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('cleaned_sales')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'cleaned_sales'
                  ? 'bg-purple-600 text-white border-purple-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Cleaned Sales (+Qty)
              {processedResult && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedResult.cleanedSalesRows.length - 1}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('cleaned_load')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'cleaned_load'
                  ? 'bg-emerald-600 text-white border-emerald-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Cleaned Load
              {processedResult && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedResult.cleanedLoadRows.length - 1}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('target_orders')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'target_orders'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Target Orders
              <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                {outboundMappings.length}
              </span>
            </button>
          </div>

          {/* Search & Filter Controls */}
          <div className="flex items-center space-x-2">
            {activeTab === 'recon' && (
              <button
                onClick={() => {
                  setOnlyIssuesFilter(!onlyIssuesFilter);
                  setReconPage(1);
                }}
                className={`px-3 py-1.5 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer ${
                  onlyIssuesFilter
                    ? 'bg-rose-600 border-rose-500 text-white shadow-sm'
                    : isDark
                    ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-rose-400'
                    : 'bg-slate-100 border-slate-200 text-slate-600 hover:text-rose-600'
                }`}
              >
                <Filter className="w-3.5 h-3.5" />
                <span>Only Issues</span>
              </button>
            )}

            <div className="relative">
              <Search className="w-3.5 h-3.5 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                placeholder="Search orders, SKU..."
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  setReconPage(1);
                }}
                className={`pl-8 pr-3 py-1.5 text-xs rounded-xl border font-medium focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                  isDark
                    ? 'bg-slate-800 border-slate-700 text-slate-200'
                    : 'bg-slate-50 border-slate-200 text-slate-800'
                }`}
              />
            </div>
          </div>
        </div>

        {/* ===================================================================
            TAB 1: RECONCILIATION REPORT TABLE
            =================================================================== */}
        {activeTab === 'recon' && (
          <div className="space-y-3">
            <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr
                    className={`font-black uppercase tracking-wider text-[10px] ${
                      isDark ? 'bg-slate-800/80 text-slate-400' : 'bg-slate-100 text-slate-600'
                    }`}
                  >
                    <th className="p-3">#</th>
                    <th className="p-3">Load ID</th>
                    <th className="p-3">Courier</th>
                    <th className="p-3">Order No</th>
                    <th className="p-3">SKU</th>
                    <th className="p-3">Invoice Code</th>
                    <th className="p-3">Package Code</th>
                    <th className="p-3 text-right">Load Qty</th>
                    <th className="p-3 text-right">Sales Qty</th>
                    <th className="p-3 text-right">Variance</th>
                    <th className="p-3 text-center">Status</th>
                    <th className="p-3">Timestamp</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
                  {paginatedReconRows.length === 0 ? (
                    <tr>
                      <td colSpan={12} className="p-8 text-center text-slate-400 font-medium">
                        {processedResult
                          ? 'No reconciliation records matching filter.'
                          : 'Load files and click "Run Reconciliation & GDN" to view results.'}
                      </td>
                    </tr>
                  ) : (
                    paginatedReconRows.map((r, idx) => {
                      const globalIdx = (reconPage - 1) * pageSize + idx + 1;
                      const hasIssue = r.status === 'Issue';
                      return (
                        <tr
                          key={globalIdx}
                          className={`transition-colors ${
                            hasIssue
                              ? isDark
                                ? 'bg-rose-950/20 hover:bg-rose-950/30'
                                : 'bg-rose-50/70 hover:bg-rose-50'
                              : isDark
                              ? 'hover:bg-slate-800/40'
                              : 'hover:bg-slate-50'
                          }`}
                        >
                          <td className="p-3 text-slate-400 font-mono text-[11px]">
                            {globalIdx}
                          </td>
                          <td className="p-3 font-bold font-mono">{r.loadId || '-'}</td>
                          <td className="p-3 font-semibold">{r.courier || '-'}</td>
                          <td className="p-3 font-mono font-bold text-blue-500">
                            {r.orderNo}
                          </td>
                          <td className="p-3 font-mono font-bold">{r.sku}</td>
                          <td className="p-3 font-mono text-slate-400">{r.invoiceCode || '-'}</td>
                          <td className="p-3 font-mono text-slate-400">{r.packageCode || '-'}</td>
                          <td className="p-3 text-right font-mono font-bold">{r.loadQty}</td>
                          <td className="p-3 text-right font-mono font-bold">{r.salesQty}</td>
                          <td
                            className={`p-3 text-right font-mono font-black ${
                              r.variance !== 0 ? 'text-rose-500' : 'text-slate-400'
                            }`}
                          >
                            {r.variance > 0 ? `+${r.variance}` : r.variance}
                          </td>
                          <td className="p-3 text-center">
                            <span
                              className={`px-2 py-0.5 rounded-full text-[10px] font-black uppercase ${
                                r.status === 'OK'
                                  ? 'bg-emerald-500/10 text-emerald-600 dark:text-emerald-400 border border-emerald-500/20'
                                  : 'bg-rose-500/10 text-rose-600 dark:text-rose-400 border border-rose-500/20'
                              }`}
                            >
                              {r.status}
                            </span>
                          </td>
                          <td className="p-3 text-slate-400 font-mono text-[10px]">
                            {r.timestamp}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            {/* Pagination Controls */}
            {filteredReconRows.length > pageSize && (
              <div className="flex items-center justify-between text-xs font-bold pt-2">
                <span className="text-slate-400">
                  Showing {(reconPage - 1) * pageSize + 1} to{' '}
                  {Math.min(reconPage * pageSize, filteredReconRows.length)} of{' '}
                  {filteredReconRows.length.toLocaleString()} records
                </span>

                <div className="flex items-center space-x-1.5">
                  <button
                    onClick={() => setReconPage((p) => Math.max(1, p - 1))}
                    disabled={reconPage === 1}
                    className={`p-1.5 rounded-lg border cursor-pointer ${
                      reconPage === 1
                        ? 'opacity-40 cursor-not-allowed'
                        : isDark
                        ? 'bg-slate-800 border-slate-700 text-slate-300'
                        : 'bg-slate-100 border-slate-200 text-slate-700'
                    }`}
                  >
                    <ChevronLeft className="w-4 h-4" />
                  </button>
                  <span className="px-3 py-1 rounded-lg bg-slate-500/10 font-mono">
                    Page {reconPage} of {totalReconPages}
                  </span>
                  <button
                    onClick={() => setReconPage((p) => Math.min(totalReconPages, p + 1))}
                    disabled={reconPage === totalReconPages}
                    className={`p-1.5 rounded-lg border cursor-pointer ${
                      reconPage === totalReconPages
                        ? 'opacity-40 cursor-not-allowed'
                        : isDark
                        ? 'bg-slate-800 border-slate-700 text-slate-300'
                        : 'bg-slate-100 border-slate-200 text-slate-700'
                    }`}
                  >
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              </div>
            )}
          </div>
        )}

        {/* ===================================================================
            TAB 2: UNIWARE UPLOAD TABLE
            =================================================================== */}
        {activeTab === 'uniware' && (
          <div className="space-y-3">
            <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr
                    className={`font-black uppercase tracking-wider text-[10px] ${
                      isDark ? 'bg-slate-800/80 text-slate-400' : 'bg-slate-100 text-slate-600'
                    }`}
                  >
                    <th className="p-3">#</th>
                    <th className="p-3">Package Code (Col A)</th>
                    <th className="p-3">Shipping Provider (Col B)</th>
                    <th className="p-3">Shipping Method (Col C)</th>
                    <th className="p-3">Tracking Number (Col D)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
                  {!processedResult || processedResult.uniwareRows.length === 0 ? (
                    <tr>
                      <td colSpan={5} className="p-8 text-center text-slate-400 font-medium">
                        No Uniware Upload rows generated yet. Run reconciliation to generate upload packages.
                      </td>
                    </tr>
                  ) : (
                    processedResult.uniwareRows.map((r, idx) => (
                      <tr
                        key={idx}
                        className={`transition-colors ${
                          isDark ? 'hover:bg-slate-800/40' : 'hover:bg-slate-50'
                        }`}
                      >
                        <td className="p-3 text-slate-400 font-mono text-[11px]">{idx + 1}</td>
                        <td className="p-3 font-mono font-bold text-teal-500">
                          {r.packageCode}
                        </td>
                        <td className="p-3 font-mono">{r.shippingProvider}</td>
                        <td className="p-3 font-mono">{r.shippingMethod}</td>
                        <td className="p-3 font-mono font-bold text-blue-500">
                          {r.trackingNumber}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ===================================================================
            TAB 3: SUMMARY SHEET TABLE
            =================================================================== */}
        {activeTab === 'summary' && (
          <div className="space-y-3">
            <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr
                    className={`font-black uppercase tracking-wider text-[10px] ${
                      isDark ? 'bg-slate-800/80 text-slate-400' : 'bg-slate-100 text-slate-600'
                    }`}
                  >
                    <th className="p-3">Date</th>
                    <th className="p-3">Pick ID</th>
                    <th className="p-3 text-right">Req PCS</th>
                    <th className="p-3 text-right">Req Orders</th>
                    <th className="p-3 text-right">Dispatched PCS</th>
                    <th className="p-3 text-right">Dispatched Orders</th>
                    <th className="p-3 text-center">Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
                  {!processedResult || processedResult.summaryRows.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="p-8 text-center text-slate-400 font-medium">
                        No Summary data generated. Run reconciliation to view dispatch status per Pick ID.
                      </td>
                    </tr>
                  ) : (
                    processedResult.summaryRows.map((r, idx) => (
                      <tr
                        key={idx}
                        className={`transition-colors ${
                          r.status === 'Issue'
                            ? isDark
                              ? 'bg-rose-950/20'
                              : 'bg-rose-50'
                            : isDark
                            ? 'hover:bg-slate-800/40'
                            : 'hover:bg-slate-50'
                        }`}
                      >
                        <td className="p-3 font-mono text-slate-400">{r.date}</td>
                        <td className="p-3 font-bold font-mono text-indigo-500">{r.pickId}</td>
                        <td className="p-3 text-right font-mono">{r.reqPCS.toLocaleString()}</td>
                        <td className="p-3 text-right font-mono">{r.reqOrders.toLocaleString()}</td>
                        <td className="p-3 text-right font-mono font-bold text-teal-500">
                          {r.dispPCS.toLocaleString()}
                        </td>
                        <td className="p-3 text-right font-mono font-bold text-blue-500">
                          {r.dispOrders.toLocaleString()}
                        </td>
                        <td className="p-3 text-center">
                          <span
                            className={`px-2.5 py-0.5 rounded-full text-[10px] font-black uppercase ${
                              r.status === 'No Issue'
                                ? 'bg-emerald-500/10 text-emerald-600 dark:text-emerald-400 border border-emerald-500/20'
                                : 'bg-rose-500/10 text-rose-600 dark:text-rose-400 border border-rose-500/20'
                            }`}
                          >
                            {r.status}
                          </span>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ===================================================================
            TAB 4: CLEANED SALES ORDERS TABLE
            =================================================================== */}
        {activeTab === 'cleaned_sales' && (
          <div className="space-y-3">
            <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800 max-h-[500px]">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr
                    className={`font-black uppercase tracking-wider text-[10px] sticky top-0 ${
                      isDark ? 'bg-slate-800 text-slate-300' : 'bg-slate-100 text-slate-700'
                    }`}
                  >
                    <th className="p-2.5">#</th>
                    {processedResult &&
                      processedResult.cleanedSalesRows[0]?.slice(0, 15).map((h: any, i: number) => (
                        <th key={i} className="p-2.5 whitespace-nowrap">
                          {String(h)}
                        </th>
                      ))}
                    <th className="p-2.5 font-bold text-emerald-500">Qty (Added)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 dark:divide-slate-800 font-mono text-[11px]">
                  {!processedResult || processedResult.cleanedSalesRows.length <= 1 ? (
                    <tr>
                      <td colSpan={17} className="p-8 text-center text-slate-400 font-medium">
                        No Cleaned Sales Orders available.
                      </td>
                    </tr>
                  ) : (
                    processedResult.cleanedSalesRows.slice(1, 100).map((row, idx) => (
                      <tr
                        key={idx}
                        className={isDark ? 'hover:bg-slate-800/40' : 'hover:bg-slate-50'}
                      >
                        <td className="p-2.5 text-slate-400">{idx + 1}</td>
                        {row.slice(0, 15).map((val: any, cIdx: number) => (
                          <td key={cIdx} className="p-2.5 whitespace-nowrap">
                            {String(val || '')}
                          </td>
                        ))}
                        <td className="p-2.5 font-bold text-emerald-500">1</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            {processedResult && processedResult.cleanedSalesRows.length > 101 && (
              <p className="text-xs text-slate-400 text-right">
                Showing first 100 of {(processedResult.cleanedSalesRows.length - 1).toLocaleString()}{' '}
                cleaned rows (Full rows included in exported Excel).
              </p>
            )}
          </div>
        )}

        {/* ===================================================================
            TAB 5: CLEANED LOAD TABLE
            =================================================================== */}
        {activeTab === 'cleaned_load' && (
          <div className="space-y-3">
            <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800 max-h-[500px]">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr
                    className={`font-black uppercase tracking-wider text-[10px] sticky top-0 ${
                      isDark ? 'bg-slate-800 text-slate-300' : 'bg-slate-100 text-slate-700'
                    }`}
                  >
                    <th className="p-2.5">#</th>
                    {processedResult &&
                      processedResult.cleanedLoadRows[0]?.slice(0, 16).map((h: any, i: number) => (
                        <th key={i} className="p-2.5 whitespace-nowrap">
                          {String(h)}
                        </th>
                      ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 dark:divide-slate-800 font-mono text-[11px]">
                  {!processedResult || processedResult.cleanedLoadRows.length <= 1 ? (
                    <tr>
                      <td colSpan={17} className="p-8 text-center text-slate-400 font-medium">
                        No Cleaned Load rows available.
                      </td>
                    </tr>
                  ) : (
                    processedResult.cleanedLoadRows.slice(1, 100).map((row, idx) => (
                      <tr
                        key={idx}
                        className={isDark ? 'hover:bg-slate-800/40' : 'hover:bg-slate-50'}
                      >
                        <td className="p-2.5 text-slate-400">{idx + 1}</td>
                        {row.slice(0, 16).map((val: any, cIdx: number) => (
                          <td key={cIdx} className="p-2.5 whitespace-nowrap">
                            {String(val || '')}
                          </td>
                        ))}
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            {processedResult && processedResult.cleanedLoadRows.length > 101 && (
              <p className="text-xs text-slate-400 text-right">
                Showing first 100 of {(processedResult.cleanedLoadRows.length - 1).toLocaleString()}{' '}
                cleaned rows (Full rows included in exported Excel).
              </p>
            )}
          </div>
        )}

        {/* ===================================================================
            TAB 6: TARGET OUTBOUND ORDERS TABLE
            =================================================================== */}
        {activeTab === 'target_orders' && (
          <div className="space-y-3">
            <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800 max-h-[500px]">
              <table className="w-full text-left text-xs border-collapse">
                <thead>
                  <tr
                    className={`font-black uppercase tracking-wider text-[10px] sticky top-0 ${
                      isDark ? 'bg-slate-800 text-slate-400' : 'bg-slate-100 text-slate-600'
                    }`}
                  >
                    <th className="p-3">#</th>
                    <th className="p-3">Order Number (Col A)</th>
                    <th className="p-3">Tracking Number (Col B)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
                  {outboundMappings.length === 0 ? (
                    <tr>
                      <td colSpan={3} className="p-8 text-center text-slate-400 font-medium">
                        No Target Outbound Orders loaded yet.
                      </td>
                    </tr>
                  ) : (
                    outboundMappings.slice(0, 200).map((m, idx) => (
                      <tr
                        key={idx}
                        className={isDark ? 'hover:bg-slate-800/40' : 'hover:bg-slate-50'}
                      >
                        <td className="p-3 text-slate-400 font-mono text-[11px]">{idx + 1}</td>
                        <td className="p-3 font-mono font-bold text-blue-500">{m.orderNo}</td>
                        <td className="p-3 font-mono text-slate-400">
                          {m.trackingNo || '(No tracking supplied)'}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            {outboundMappings.length > 200 && (
              <p className="text-xs text-slate-400 text-right">
                Showing first 200 of {outboundMappings.length.toLocaleString()} target orders.
              </p>
            )}
          </div>
        )}
      </div>
    </div>
  );
};
