import React, { useState, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import {
  FileSpreadsheet,
  Upload,
  Play,
  Download,
  CheckCircle2,
  AlertTriangle,
  RefreshCw,
  Trash2,
  Copy,
  Check,
  Search,
  Filter,
  Layers,
  Box,
  Sparkles,
  Database,
  ArrowRight,
  ShieldCheck,
  FileCheck2,
  FolderArchive,
  ChevronRight,
  Info,
  Mail,
} from 'lucide-react';
import {
  BulkWorkbookState,
  runBulkMacroProcess,
  exportBulkWorkbooksZip,
  cleanString,
  cleanNumber,
  BASE_PO_COLOR_PALETTE,
  NEW_CUSTOMER_ORDER_HEADERS,
  BULK_SUMMARY_HEADERS,
  BUTTON_SUMMARY_HEADERS,
  copyBulkButtonTableForEmail,
  copyBulkSummaryTableForEmail,
} from '../lib/bulkMacroEngine';
import {
  OUTBOUND_DETAIL_HEADERS,
  OUTBOUND_MASTER_HEADERS,
  SKU_HEADERS,
} from '../lib/macroHeaders';

interface BulkMacroViewProps {
  isDark?: boolean;
  mode?: 'bulk' | 'mrn';
  masterMrpRows?: string[][];
  mrpUpdatedAt?: string | null;
  mrpSource?: 'supabase' | 'local' | 'empty' | 'none';
  onRefreshMrp?: () => Promise<void>;
  onUploadMrp?: (file: File) => Promise<void>;
  masterSkuRows?: string[][];
  skuUpdatedAt?: string | null;
  skuSource?: 'supabase' | 'local' | 'empty' | 'none';
  onRefreshSku?: () => Promise<void>;
  onUploadSku?: (file: File) => Promise<void>;
}

export const BulkMacroView: React.FC<BulkMacroViewProps> = ({
  isDark = false,
  mode = 'bulk',
  masterMrpRows = [],
  mrpUpdatedAt = null,
  mrpSource = 'none',
  onRefreshMrp = async () => {},
  onUploadMrp = async () => {},
  masterSkuRows = [],
  skuUpdatedAt = null,
  skuSource = 'none',
  onRefreshSku = async () => {},
  onUploadSku = async () => {},
}) => {
  const safeMrpRows = Array.isArray(masterMrpRows) ? masterMrpRows : [];
  const safeSkuRows = Array.isArray(masterSkuRows) ? masterSkuRows : [];
  const isMRN = mode === 'mrn';
  // Processing mode: normal, mrp, or new_process
  const [processMode, setProcessMode] = useState<'normal' | 'mrp' | 'new_process'>('new_process');
  const [defaultPONo, setDefaultPONo] = useState<string>('I8853');

  // Input data matrices
  const [customerOrderRows, setCustomerOrderRows] = useState<string[][]>([]);
  const [customerOrderFiles, setCustomerOrderFiles] = useState<string[]>([]);
  const [inventoryRows, setInventoryRows] = useState<string[][]>([]);
  const [inventoryFileName, setInventoryFileName] = useState<string>('');
  const [skuSheetRows, setSkuSheetRows] = useState<string[][]>([]);
  const [skuFileName, setSkuFileName] = useState<string>('');

  // Processed Output State
  const [processedState, setProcessedState] = useState<BulkWorkbookState | null>(null);

  // Active view tab
  type ActiveTab =
    | 'button'
    | 'summary'
    | 'new_orders'
    | 'outbound_detail'
    | 'outbound_master'
    | 'cleaned_inv'
    | 'mrp_db'
    | 'sku_db';
  const [activeTab, setActiveTab] = useState<ActiveTab>('button');

  // UI state
  const [isProcessing, setIsProcessing] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [showBulkEmailModal, setShowBulkEmailModal] = useState<boolean>(false);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [skuSearchQuery, setSkuSearchQuery] = useState<string>('');
  const [onlyIssuesFilter, setOnlyIssuesFilter] = useState<boolean>(false);
  const [toastMessage, setToastMessage] = useState<{ type: 'success' | 'error' | 'info'; text: string } | null>(
    null
  );

  // Hidden file inputs
  const customerOrderInputRef = useRef<HTMLInputElement>(null);
  const inventoryInputRef = useRef<HTMLInputElement>(null);
  const skuInputRef = useRef<HTMLInputElement>(null);

  const showToast = (text: string, type: 'success' | 'error' | 'info' = 'info') => {
    setToastMessage({ type, text });
    setTimeout(() => setToastMessage(null), 4000);
  };

  // Helper to parse file to matrix
  const parseFileToMatrix = async (file: File): Promise<string[][]> => {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(buffer, { type: 'array', cellDates: true, raw: true });
    const sheetName = wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const data: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
    return data.map((row) => (row || []).map((cell) => (cell !== null && cell !== undefined ? String(cell) : '')));
  };

  // 1. Handle Customer Order upload (Supports multiple files combined!)
  const handleCustomerOrderFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    try {
      let combined: string[][] = [...customerOrderRows];
      const newFileNames: string[] = [...customerOrderFiles];

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const matrix = await parseFileToMatrix(file);
        if (matrix.length > 0) {
          if (combined.length === 0) {
            // First file: copy header + all data
            combined = matrix;
          } else {
            // Subsequent files: skip header, append data rows (Row 2 onwards)
            const dataRows = matrix.slice(1);
            combined = combined.concat(dataRows);
          }
          newFileNames.push(`${file.name} (${matrix.length - 1} rows)`);
        }
      }

      setCustomerOrderRows(combined);
      setCustomerOrderFiles(newFileNames);
      showToast(
        isMRN
          ? `Loaded ${files.length} MRN Report file(s). Total rows: ${(combined.length - 1).toLocaleString()}`
          : `Loaded ${files.length} Customer Order file(s). Total rows: ${(combined.length - 1).toLocaleString()}`,
        'success'
      );
    } catch (err: any) {
      showToast(`Error parsing ${isMRN ? 'MRN Report' : 'Customer Order'} file: ${err.message}`, 'error');
    } finally {
      if (customerOrderInputRef.current) customerOrderInputRef.current.value = '';
    }
  };

  // 2. Handle Inventory Report upload
  const handleInventoryFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    const file = files[0];

    try {
      const matrix = await parseFileToMatrix(file);
      setInventoryRows(matrix);
      setInventoryFileName(`${file.name} (${(matrix.length - 1).toLocaleString()} rows)`);
      showToast(`Inventory Report loaded: ${(matrix.length - 1).toLocaleString()} rows`, 'success');
    } catch (err: any) {
      showToast(`Error reading inventory file: ${err.message}`, 'error');
    } finally {
      if (inventoryInputRef.current) inventoryInputRef.current.value = '';
    }
  };

  // 3. Handle SKU Sheet override upload (Optional)
  const handleSkuFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    const file = files[0];

    try {
      const matrix = await parseFileToMatrix(file);
      setSkuSheetRows(matrix);
      setSkuFileName(`${file.name} (${(matrix.length - 1).toLocaleString()} SKUs)`);
      showToast(`SKUSheet override loaded: ${(matrix.length - 1).toLocaleString()} SKUs`, 'success');
    } catch (err: any) {
      showToast(`Error reading SKUSheet: ${err.message}`, 'error');
    } finally {
      if (skuInputRef.current) skuInputRef.current.value = '';
    }
  };

  // 4. Run Process Matching
  const handleRunProcess = () => {
    if (customerOrderRows.length <= 1) {
      showToast(isMRN ? 'Please load MRN Pick Report file(s) first!' : 'Please load Customer Order file(s) first!', 'error');
      return;
    }
    if (inventoryRows.length <= 1) {
      showToast('Please load Inventory Report file first!', 'error');
      return;
    }

    // Use Master SKU DB if user hasn't uploaded a manual override file
    const effectiveSkuRows = skuSheetRows.length > 1 ? skuSheetRows : safeSkuRows;

    if (effectiveSkuRows.length <= 1) {
      showToast(
        'No SKU Master data found in Database! Please update Master SKU DB or upload an SKU file.',
        'error'
      );
      return;
    }

    setIsProcessing(true);
    setTimeout(() => {
      try {
        const isMRP = processMode !== 'normal';
        const isNewProcess = processMode === 'new_process';

        const result = runBulkMacroProcess(
          customerOrderRows,
          inventoryRows,
          effectiveSkuRows,
          safeMrpRows,
          {
            isMRP,
            isNewProcess,
            defaultPONo: defaultPONo.trim() || 'I8853',
            isMRN,
          }
        );

        setProcessedState(result);
        setActiveTab('button');

        const modeLabel = isNewProcess
          ? 'New Process (Bin Packing)'
          : isMRP
          ? 'MRP Process'
          : 'Normal Process';

        showToast(
          `${modeLabel} Completed! Generated ${result.newCustomerOrder.length} ${isMRN ? 'MRN pick ' : ''}lines across ${result.buttonSummary?.totalPOsCount || 0} POs (${result.buttonSummary?.basePOGroupsCount || 0} Base Groups). MRP Products: ${result.mrpFoundCount}`,
          'success'
        );
      } catch (err: any) {
        showToast(`Processing error: ${err.message}`, 'error');
      } finally {
        setIsProcessing(false);
      }
    }, 50);
  };

  // 5. Handle Reset All
  const handleResetAll = () => {
    setCustomerOrderRows([]);
    setCustomerOrderFiles([]);
    setInventoryRows([]);
    setInventoryFileName('');
    setSkuSheetRows([]);
    setSkuFileName('');
    setProcessedState(null);
    showToast('All Bulk Pick data reset.', 'info');
  };

  // 6. Handle Export
  const handleExportZip = async (mode: 'split_pos' | 'combined_pos') => {
    if (!processedState) {
      showToast('Please process sales data first before exporting!', 'error');
      return;
    }

    setIsExporting(true);
    try {
      const zipBlob = await exportBulkWorkbooksZip(processedState, safeMrpRows, mode);
      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement('a');
      a.href = url;
      const baseName =
        processedState.newCustomerOrder[0]?.originalPONo || (isMRN ? 'AMANTE_MRN_PICK' : 'AMANTE_BULK_PICK');
      const modeSuffix = mode === 'split_pos' ? 'SPLIT_POS' : 'COMBINED';
      a.download = `${baseName} - ${modeSuffix}_PACKAGE.zip`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      showToast(`ZIP package exported successfully! (${modeSuffix})`, 'success');
    } catch (err: any) {
      showToast(`Export error: ${err.message}`, 'error');
    } finally {
      setIsExporting(false);
    }
  };

  // 7. Copy Button Table for Email (with full Colors & Borders) and Excel
  const handleCopyButtonTable = async () => {
    if (!processedState?.buttonSummary) return;
    try {
      await copyBulkButtonTableForEmail(processedState.buttonSummary);
      setCopiedKey('button');
      setTimeout(() => setCopiedKey(null), 3000);
      showToast(
        'Button Summary copied with full Colors & Borders! Ready to paste into Email (Outlook/Gmail) or Excel.',
        'success'
      );
    } catch (err: any) {
      showToast(`Copy failed: ${err.message}`, 'error');
    }
  };

  // 8. Copy Summery Table for Email & Excel
  const handleCopySummaryTable = async () => {
    if (!processedState?.summary) return;
    try {
      await copyBulkSummaryTableForEmail(processedState.summary);
      setCopiedKey('summary');
      setTimeout(() => setCopiedKey(null), 3000);
      showToast(
        'Summery sheet copied with full Colors & Borders! Ready to paste into Email or Excel.',
        'success'
      );
    } catch (err: any) {
      showToast(`Copy failed: ${err.message}`, 'error');
    }
  };

  // Filtered Summary rows
  const filteredSummary = useMemo(() => {
    if (!processedState?.summary) return [];
    let list = processedState.summary;

    if (onlyIssuesFilter) {
      list = list.filter((r) => r.status === 'ISSUE');
    }

    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase();
      list = list.filter(
        (r) =>
          r.poNo.toLowerCase().includes(q) ||
          r.salesPartNo.toLowerCase().includes(q) ||
          r.globalStyleCode.toLowerCase().includes(q) ||
          r.gtin.toLowerCase().includes(q) ||
          r.location.toLowerCase().includes(q)
      );
    }

    return list;
  }, [processedState?.summary, onlyIssuesFilter, searchQuery]);

  // Filtered Master SKU DB rows
  const filteredSkuRows = useMemo(() => {
    if (!safeSkuRows || safeSkuRows.length <= 1) return [];
    const dataRows = safeSkuRows.slice(1);
    if (!skuSearchQuery.trim()) return dataRows.slice(0, 100);

    const q = skuSearchQuery.toLowerCase();
    return dataRows
      .filter((row) =>
        row.some((cell) => cell && String(cell).toLowerCase().includes(q))
      )
      .slice(0, 100);
  }, [safeSkuRows, skuSearchQuery]);

  return (
    <div className="space-y-6">
      {/* Toast Notification */}
      {toastMessage && (
        <div
          className={`fixed bottom-6 right-6 z-50 px-5 py-3 rounded-2xl shadow-2xl border-2 flex items-center space-x-3 transition-all animate-bounce ${
            toastMessage.type === 'success'
              ? 'bg-emerald-600 border-emerald-400 text-white'
              : toastMessage.type === 'error'
              ? 'bg-rose-600 border-rose-400 text-white'
              : 'bg-indigo-600 border-indigo-400 text-white'
          }`}
        >
          {toastMessage.type === 'success' ? (
            <CheckCircle2 className="w-5 h-5 flex-shrink-0" />
          ) : toastMessage.type === 'error' ? (
            <AlertTriangle className="w-5 h-5 flex-shrink-0" />
          ) : (
            <Info className="w-5 h-5 flex-shrink-0" />
          )}
          <span className="text-xs font-bold">{toastMessage.text}</span>
        </div>
      )}

      {/* ===================================================================
          DUAL MASTER DATABASES STATUS STRIP (MRP & SKU Master DBs)
          =================================================================== */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        {/* DB 1: Persistent Master MRP Database */}
        <div
          className={`border-2 rounded-2xl p-4 flex items-center justify-between gap-4 transition-all ${
            isDark
              ? 'bg-slate-900/80 border-slate-800 shadow-lg'
              : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center space-x-3 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-purple-500/10 border-2 border-purple-500/30 flex items-center justify-center text-purple-500 shrink-0">
              <Sparkles className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center space-x-2 flex-wrap gap-y-1">
                <span className="text-xs font-black uppercase tracking-wider text-purple-500 truncate">
                  Master MRP DB
                </span>
                <span
                  className={`text-[10px] font-bold px-2 py-0.5 rounded-full border ${
                    mrpSource === 'supabase'
                      ? 'bg-purple-500/10 text-purple-600 dark:text-purple-400 border-purple-500/30'
                      : mrpSource === 'local'
                      ? 'bg-cyan-500/10 text-cyan-600 dark:text-cyan-400 border-cyan-500/30'
                      : 'bg-amber-500/10 text-amber-600 dark:text-amber-400 border-amber-500/30'
                  }`}
                >
                  {mrpSource === 'supabase'
                    ? 'Cloud Synced'
                    : mrpSource === 'local'
                    ? 'Local Cache'
                    : 'Empty'}
                </span>
              </div>
              <p className={`text-xs mt-0.5 font-bold ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
                {Math.max(0, safeMrpRows.length - 1).toLocaleString()} SKUs Synced
              </p>
            </div>
          </div>

          <div className="flex items-center space-x-2 shrink-0">
            <button
              onClick={onRefreshMrp}
              className={`p-2 rounded-xl border-2 text-xs font-bold transition-all cursor-pointer active:scale-95 ${
                isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-300 hover:text-white'
                  : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 shadow-sm'
              }`}
              title="Refresh MRP DB from Cloud"
            >
              <RefreshCw className="w-4 h-4" />
            </button>

            <label
              className={`px-3 py-1.5 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                isDark
                  ? 'bg-purple-600/20 border-purple-500/40 text-purple-400 hover:bg-purple-600/30'
                  : 'bg-purple-50 border-purple-200 text-purple-700 hover:bg-purple-100'
              }`}
              title="Upload New Master MRP File"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>Update MRP</span>
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={(e) => {
                  if (e.target.files && e.target.files[0]) {
                    onUploadMrp(e.target.files[0]);
                  }
                }}
              />
            </label>
          </div>
        </div>

        {/* DB 2: Persistent Master SKU Sheet Database */}
        <div
          className={`border-2 rounded-2xl p-4 flex items-center justify-between gap-4 transition-all ${
            isDark
              ? 'bg-slate-900/80 border-slate-800 shadow-lg'
              : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center space-x-3 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-blue-500/10 border-2 border-blue-500/30 flex items-center justify-center text-blue-500 shrink-0">
              <Database className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center space-x-2 flex-wrap gap-y-1">
                <span className="text-xs font-black uppercase tracking-wider text-blue-500 truncate">
                  Master SKU DB (Fixed)
                </span>
                <span
                  className={`text-[10px] font-bold px-2 py-0.5 rounded-full border ${
                    skuSource === 'supabase'
                      ? 'bg-blue-500/10 text-blue-600 dark:text-blue-400 border-blue-500/30'
                      : skuSource === 'local'
                      ? 'bg-cyan-500/10 text-cyan-600 dark:text-cyan-400 border-cyan-500/30'
                      : 'bg-amber-500/10 text-amber-600 dark:text-amber-400 border-amber-500/30'
                  }`}
                >
                  {skuSource === 'supabase'
                    ? 'Cloud Synced'
                    : skuSource === 'local'
                    ? 'Local Cache'
                    : 'Empty'}
                </span>
              </div>
              <p className={`text-xs mt-0.5 font-bold ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
                {Math.max(0, safeSkuRows.length - 1).toLocaleString()} SKUs Synced (Auto-Active)
              </p>
            </div>
          </div>

          <div className="flex items-center space-x-2 shrink-0">
            <button
              onClick={onRefreshSku}
              className={`p-2 rounded-xl border-2 text-xs font-bold transition-all cursor-pointer active:scale-95 ${
                isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-300 hover:text-white'
                  : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 shadow-sm'
              }`}
              title="Refresh SKU DB from Cloud"
            >
              <RefreshCw className="w-4 h-4" />
            </button>

            <label
              className={`px-3 py-1.5 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                isDark
                  ? 'bg-blue-600/20 border-blue-500/40 text-blue-400 hover:bg-blue-600/30'
                  : 'bg-blue-50 border-blue-200 text-blue-700 hover:bg-blue-100'
              }`}
              title="Upload New Master SKU Sheet File"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>Update SKU DB</span>
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={(e) => {
                  if (e.target.files && e.target.files[0]) {
                    onUploadSku(e.target.files[0]);
                  }
                }}
              />
            </label>
          </div>
        </div>
      </div>

      {/* ===================================================================
          ROW 1: 4 KPI METRIC CARDS
          =================================================================== */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        {/* Metric 1: Reserved / Total Pick Qty */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span className="text-[11px] font-black uppercase tracking-wider text-indigo-500">
              Pick Total Units
            </span>
            <div className="p-2 rounded-xl bg-indigo-500/10 border-2 border-indigo-500/20 text-indigo-500">
              <Box className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3">
            <div className={`text-2xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
              {processedState?.buttonSummary
                ? processedState.buttonSummary.grandTotalQty.toLocaleString()
                : customerOrderRows.length > 1
                ? `${(customerOrderRows.length - 1).toLocaleString()} Rows`
                : '0'}
            </div>
            <p className={`text-xs mt-1 font-semibold ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
              {processedState
                ? `${processedState.newCustomerOrder.length.toLocaleString()} Allocated SKU Lines`
                : isMRN ? 'Awaiting MRN Report' : 'Awaiting Customer Order'}
            </p>
          </div>
        </div>

        {/* Metric 2: Split POs & Groups */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span className="text-[11px] font-black uppercase tracking-wider text-blue-500">
              Split POs & Groups
            </span>
            <div className="p-2 rounded-xl bg-blue-500/10 border-2 border-blue-500/20 text-blue-500">
              <Layers className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3">
            <div className={`text-2xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
              {processedState?.buttonSummary
                ? `${processedState.buttonSummary.totalPOsCount} POs`
                : '0 POs'}
            </div>
            <p className={`text-xs mt-1 font-semibold ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
              {processedState?.buttonSummary
                ? `${processedState.buttonSummary.basePOGroupsCount} Unique Base PO Groups`
                : '150/20 Qty Batching'}
            </p>
          </div>
        </div>

        {/* Metric 3: MRP Products Matched */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span className="text-[11px] font-black uppercase tracking-wider text-purple-500">
              MRP Matched
            </span>
            <div className="p-2 rounded-xl bg-purple-500/10 border-2 border-purple-500/20 text-purple-500">
              <Sparkles className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3">
            <div className={`text-2xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
              {processedState ? processedState.mrpFoundCount.toLocaleString() : '0'}
            </div>
            <p className={`text-xs mt-1 font-semibold ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
              {processMode === 'normal'
                ? 'Normal Mode (MRP off)'
                : 'Matched from Master MRP DB'}
            </p>
          </div>
        </div>

        {/* Metric 4: Inventory BG=0 & Issues */}
        <div
          className={`p-5 rounded-2xl border-2 transition-all ${
            isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          <div className="flex items-center justify-between">
            <span className="text-[11px] font-black uppercase tracking-wider text-emerald-500">
              Cleaned Inventory (BG=0)
            </span>
            <div className="p-2 rounded-xl bg-emerald-500/10 border-2 border-emerald-500/20 text-emerald-500">
              <ShieldCheck className="w-4 h-4" />
            </div>
          </div>
          <div className="mt-3">
            <div className={`text-2xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
              {processedState
                ? (processedState.cleanedInventory.length - 1).toLocaleString()
                : inventoryRows.length > 1
                ? `${(inventoryRows.length - 1).toLocaleString()} Loaded`
                : '0'}
            </div>
            <p
              className={`text-xs mt-1 font-semibold ${
                processedState?.summary.some((r) => r.status === 'ISSUE')
                  ? 'text-rose-500 font-bold'
                  : isDark
                  ? 'text-slate-400'
                  : 'text-slate-500'
              }`}
            >
              {processedState
                ? processedState.summary.some((r) => r.status === 'ISSUE')
                  ? `⚠️ ${
                      processedState.summary.filter((r) => r.status === 'ISSUE').length
                    } Stock Shortage Issue(s)`
                  : 'All Stock Verified (No Issues)'
                : 'BG=0 Filtered Automatically'}
            </p>
          </div>
        </div>
      </div>

      {/* ===================================================================
          ROW 2: PIPELINE & ACTION CONTROL BAR
          =================================================================== */}
      <div
        className={`p-5 rounded-2xl border-2 space-y-4 ${
          isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          {/* Step 1: File Uploads */}
          <div className="flex flex-wrap items-center gap-2.5">
            {/* Customer Orders (Multiple files supported!) */}
            <input
              ref={customerOrderInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={handleCustomerOrderFiles}
            />
            <button
              onClick={() => customerOrderInputRef.current?.click()}
              className={`px-3.5 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-2 transition-all cursor-pointer active:scale-95 ${
                customerOrderRows.length > 1
                  ? isDark
                    ? 'bg-emerald-950/40 border-emerald-600/60 text-emerald-400'
                    : 'bg-emerald-50 border-emerald-300 text-emerald-700'
                  : isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-300 hover:border-slate-600'
                  : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 shadow-sm'
              }`}
            >
              <Upload className="w-4 h-4" />
              <span>
                {customerOrderRows.length > 1
                  ? `${isMRN ? 'MRN' : 'Orders'}: ${(customerOrderRows.length - 1).toLocaleString()} rows (${
                      customerOrderFiles.length
                    } files)`
                  : isMRN
                  ? '1. Load MRN Pick Report (Multi)'
                  : '1. Load Customer Orders (Multi)'}
              </span>
            </button>

            {/* Inventory Report */}
            <input
              ref={inventoryInputRef}
              type="file"
              accept=".xlsx,.xls,.xlsm,.csv"
              className="hidden"
              onChange={handleInventoryFile}
            />
            <button
              onClick={() => inventoryInputRef.current?.click()}
              className={`px-3.5 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-2 transition-all cursor-pointer active:scale-95 ${
                inventoryRows.length > 1
                  ? isDark
                    ? 'bg-emerald-950/40 border-emerald-600/60 text-emerald-400'
                    : 'bg-emerald-50 border-emerald-300 text-emerald-700'
                  : isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-300 hover:border-slate-600'
                  : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 shadow-sm'
              }`}
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>
                {inventoryRows.length > 1
                  ? `Inventory: ${(inventoryRows.length - 1).toLocaleString()} rows`
                  : '2. Load HJ Inventory Report'}
              </span>
            </button>

            {/* SKUSheet (Auto-loaded from Master DB or custom override) */}
            <input
              ref={skuInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={handleSkuFile}
            />
            <button
              onClick={() => skuInputRef.current?.click()}
              className={`px-3.5 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-2 transition-all cursor-pointer active:scale-95 ${
                skuSheetRows.length > 1
                  ? isDark
                    ? 'bg-amber-950/40 border-amber-600/60 text-amber-400'
                    : 'bg-amber-50 border-amber-300 text-amber-700'
                  : safeSkuRows.length > 1
                  ? isDark
                    ? 'bg-blue-950/40 border-blue-600/60 text-blue-400'
                    : 'bg-blue-50 border-blue-300 text-blue-700'
                  : isDark
                  ? 'bg-slate-800/60 border-slate-700/80 text-slate-400 hover:border-slate-600'
                  : 'bg-slate-50 border-slate-200 text-slate-600 hover:bg-slate-100 shadow-sm'
              }`}
              title="Master SKU DB is active automatically. Click to override with temporary file (Optional)."
            >
              <FileCheck2 className="w-3.5 h-3.5" />
              <span>
                {skuSheetRows.length > 1
                  ? `3. SKU Sheet (File Override): ${(skuSheetRows.length - 1).toLocaleString()} SKUs`
                  : safeSkuRows.length > 1
                  ? `3. SKU Master DB (Auto): ${(safeSkuRows.length - 1).toLocaleString()} SKUs Active`
                  : '3. Load SKUSheet (Optional)'}
              </span>
            </button>
          </div>

          {/* Default PO input */}
          <div className="flex flex-col sm:flex-row sm:items-center gap-1.5 sm:space-x-2">
            <div className="flex items-center space-x-2">
              <span className={`text-xs font-bold ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
                {isMRN ? 'Default PO / MRN PO:' : 'Default PO:'}
              </span>
              <input
                type="text"
                value={defaultPONo}
                onChange={(e) => setDefaultPONo(e.target.value)}
                placeholder="e.g. I8853"
                className={`w-28 px-3 py-1.5 rounded-xl border-2 text-xs font-bold transition-all focus:outline-none focus:ring-2 focus:ring-indigo-500 ${
                  isDark
                    ? 'bg-slate-950 border-slate-700 text-white'
                    : 'bg-slate-50 border-slate-300 text-slate-900 shadow-inner'
                }`}
              />
            </div>
            <span className="text-[10px] text-slate-500 dark:text-slate-400 italic">
              (Auto-detects Col FF Order No; uses default only if empty)
            </span>
          </div>
        </div>

        {/* Step 2 & 3: Mode Selector & Execution Button */}
        <div className="pt-3 border-t border-slate-200 dark:border-slate-800 flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex flex-wrap items-center gap-2">
            <span className={`text-xs font-bold mr-1 ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
              Algorithm Mode:
            </span>

            {/* Mode 1: Normal Process */}
            <button
              onClick={() => setProcessMode('normal')}
              className={`px-3 py-1.5 rounded-xl text-xs font-bold border-2 transition-all cursor-pointer active:scale-95 ${
                processMode === 'normal'
                  ? 'bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 border-transparent shadow-md'
                  : isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Normal Process
            </button>

            {/* Mode 2: MRP Process */}
            <button
              onClick={() => setProcessMode('mrp')}
              className={`px-3 py-1.5 rounded-xl text-xs font-bold border-2 transition-all cursor-pointer active:scale-95 ${
                processMode === 'mrp'
                  ? 'bg-purple-600 text-white border-purple-400 shadow-md shadow-purple-500/20'
                  : isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-purple-400'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              MRP Process (Classic)
            </button>

            {/* Mode 3: New Process (Bin Packing) */}
            <button
              onClick={() => setProcessMode('new_process')}
              className={`px-3 py-1.5 rounded-xl text-xs font-bold border-2 transition-all cursor-pointer active:scale-95 flex items-center space-x-1.5 ${
                processMode === 'new_process'
                  ? 'bg-indigo-600 text-white border-indigo-400 shadow-md shadow-indigo-500/25'
                  : isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-indigo-400'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              <Sparkles className="w-3.5 h-3.5" />
              <span>New Process (150/20 Bin Packing)</span>
            </button>
          </div>

          {/* Action Execution */}
          <div className="flex items-center space-x-2.5">
            <button
              onClick={handleResetAll}
              className={`px-3.5 py-2 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                isDark
                  ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-rose-400 hover:border-rose-500/40'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:text-rose-600 hover:border-rose-300'
              }`}
            >
              <Trash2 className="w-4 h-4" />
              <span>Reset</span>
            </button>

            <button
              onClick={handleRunProcess}
              disabled={isProcessing}
              className={`px-5 py-2 rounded-xl text-xs font-black text-white flex items-center space-x-2 transition-all shadow-lg border-2 ${
                isProcessing
                  ? 'bg-indigo-700 border-indigo-500 opacity-60 cursor-not-allowed pointer-events-none'
                  : 'bg-emerald-600 hover:bg-emerald-500 border-emerald-400 shadow-emerald-600/30 cursor-pointer active:scale-95'
              }`}
            >
              {isProcessing ? (
                <RefreshCw className="w-4 h-4 animate-spin" />
              ) : (
                <Play className="w-4 h-4 fill-white" />
              )}
              <span>{isProcessing ? 'Processing Sales Data...' : isMRN ? 'Run MRN Sales Matching' : 'Run Sales Matching'}</span>
            </button>

            {/* Outlook Email (.eml) - ALWAYS VISIBLE */}
            <button
              onClick={() => {
                if (!processedState) {
                  showToast('Please load customer orders & inventory, then run Sales Matching first before creating email draft.', 'error');
                  return;
                }
                setShowBulkEmailModal(true);
              }}
              className={`px-4 py-2 rounded-xl text-xs font-black text-white flex items-center space-x-2 transition-all shadow-md border-2 cursor-pointer active:scale-95 ${
                processedState
                  ? 'bg-gradient-to-r from-sky-600 via-blue-600 to-indigo-600 hover:from-sky-500 hover:to-indigo-500 border-sky-400 shadow-sky-600/30'
                  : 'bg-slate-700/80 hover:bg-slate-700 border-slate-600 text-slate-300'
              }`}
              title="Create RFC-822 Outlook Draft Email (.eml) with Excel files attached & summary table"
            >
              <Mail className="w-4 h-4" />
              <span>Outlook Email (.eml)</span>
              {processedState && (
                <span className="w-2 h-2 rounded-full bg-emerald-400 animate-pulse" />
              )}
            </button>
          </div>
        </div>

        {/* Step 4: Export Buttons (Enabled when processed) */}
        {processedState && (
          <div className="pt-3 border-t border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center space-x-2 text-xs font-bold text-emerald-500">
              <CheckCircle2 className="w-4 h-4" />
              <span>
                Ready to Export: {processedState.buttonSummary?.totalPOsCount} POs &{' '}
                {processedState.mrpFoundCount} MRP Records
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {/* Export Split POs (ZIP) - VBA ExportToExcel */}
              <button
                onClick={() => handleExportZip('split_pos')}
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
                <span>{isExporting ? 'Exporting ZIP...' : 'Export Split POs (ZIP)'}</span>
              </button>

              {/* Export Combined POs (ZIP) - VBA ExportToExcel2 */}
              <button
                onClick={() => handleExportZip('combined_pos')}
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
                  <Download className="w-4 h-4" />
                )}
                <span>{isExporting ? 'Exporting Combined...' : 'Export Combined POs (ZIP)'}</span>
              </button>
            </div>
          </div>
        )}
      </div>

      {/* ===================================================================
          ROW 3: TAB NAVIGATION & SEARCH / COPY BAR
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
              onClick={() => setActiveTab('button')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'button'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              PICK ID Summary (Button)
              {processedState?.buttonSummary && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedState.buttonSummary.rows.length}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('summary')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'summary'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Summery Sheet
              {processedState?.summary && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedState.summary.length}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('new_orders')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'new_orders'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              {isMRN ? 'Allocated Pick Lines' : 'NewCustomerOrder'}
              {processedState?.newCustomerOrder && (
                <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                  {processedState.newCustomerOrder.length}
                </span>
              )}
            </button>

            <button
              onClick={() => setActiveTab('outbound_detail')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'outbound_detail'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              OutBound Detail
            </button>

            <button
              onClick={() => setActiveTab('outbound_master')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'outbound_master'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              OutBound MASTER
            </button>

            <button
              onClick={() => setActiveTab('cleaned_inv')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'cleaned_inv'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-slate-800/80 border-slate-700 text-slate-400 hover:text-white'
                  : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
              }`}
            >
              Inventory (Cleaned BG=0)
            </button>

            {/* Master MRP DB (Shared) Tab */}
            <button
              onClick={() => setActiveTab('mrp_db')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'mrp_db'
                  ? 'bg-purple-600 text-white border-purple-400 shadow-sm'
                  : isDark
                  ? 'bg-purple-950/40 border-purple-800/60 text-purple-400 hover:text-white'
                  : 'bg-purple-50 border-purple-200 text-purple-700 hover:bg-purple-100'
              }`}
            >
              Master MRP DB
              <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                {Math.max(0, safeMrpRows.length - 1).toLocaleString()}
              </span>
            </button>

            {/* Master SKU DB (Shared) Tab */}
            <button
              onClick={() => setActiveTab('sku_db')}
              className={`px-3 py-1.5 rounded-xl text-xs font-black border-2 transition-all cursor-pointer active:scale-95 ${
                activeTab === 'sku_db'
                  ? 'bg-blue-600 text-white border-blue-400 shadow-sm'
                  : isDark
                  ? 'bg-blue-950/40 border-blue-800/60 text-blue-400 hover:text-white'
                  : 'bg-blue-50 border-blue-200 text-blue-700 hover:bg-blue-100'
              }`}
            >
              Master SKU DB (Fixed)
              <span className="ml-1.5 px-1.5 py-0.5 rounded-full bg-white/20 text-[10px]">
                {Math.max(0, safeSkuRows.length - 1).toLocaleString()}
              </span>
            </button>
          </div>

          {/* Quick Copy Action */}
          <div className="flex items-center space-x-2">
            {activeTab === 'button' && processedState?.buttonSummary && (
              <button
                onClick={handleCopyButtonTable}
                className="px-4 py-2 rounded-xl border-2 text-xs font-black flex items-center space-x-2 bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 border-emerald-400 text-white cursor-pointer active:scale-95 shadow-md shadow-emerald-600/25 transition-all"
                title="Copies table with all background colors and borders. Paste directly into Outlook, Gmail, or Excel!"
              >
                {copiedKey === 'button' ? (
                  <Check className="w-4 h-4 text-emerald-100" />
                ) : (
                  <Mail className="w-4 h-4 text-emerald-100" />
                )}
                <span>
                  {copiedKey === 'button'
                    ? 'Copied with Colors for Email & Excel!'
                    : 'Copy for Email & Excel (with Colors)'}
                </span>
              </button>
            )}

            {activeTab === 'summary' && processedState?.summary && (
              <button
                onClick={handleCopySummaryTable}
                className="px-4 py-2 rounded-xl border-2 text-xs font-black flex items-center space-x-2 bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 border-emerald-400 text-white cursor-pointer active:scale-95 shadow-md shadow-emerald-600/25 transition-all"
                title="Copies sheet with styling. Paste directly into Outlook, Gmail, or Excel!"
              >
                {copiedKey === 'summary' ? (
                  <Check className="w-4 h-4 text-emerald-100" />
                ) : (
                  <Mail className="w-4 h-4 text-emerald-100" />
                )}
                <span>
                  {copiedKey === 'summary'
                    ? 'Copied with Colors!'
                    : 'Copy for Email & Excel (with Colors)'}
                </span>
              </button>
            )}
          </div>
        </div>

        {/* Tab 1: Button Summary Table */}
        {activeTab === 'button' && (
          <div className="space-y-3">
            {processedState?.buttonSummary ? (
              <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
                <table className="w-full text-center border-collapse text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#1E40AF] text-white font-black text-xs uppercase tracking-wider border-b-2 border-blue-900 shadow-sm">
                      <th className="py-2.5 px-4 border-r border-blue-400/40">PICK ID</th>
                      <th className="py-2.5 px-4 border-r border-blue-400/40">PICK QTY</th>
                      <th className="py-2.5 px-4 border-r border-blue-400/40">GTIN</th>
                      <th className="py-2.5 px-4 text-left">STYLE</th>
                    </tr>
                  </thead>
                  <tbody>
                    {processedState.buttonSummary.rows.map((row, idx) => (
                      <tr
                        key={idx}
                        style={{ backgroundColor: row.bgColor, color: '#0F172A' }}
                        className="font-bold border-b border-slate-300/80 hover:brightness-95 transition-all text-[#0F172A]"
                      >
                        <td className="py-2.5 px-4 border-r border-slate-300/80 font-black tracking-wide font-mono text-[#0F172A]">
                          {row.pickId}
                        </td>
                        <td className="py-2.5 px-4 border-r border-slate-300/80 font-bold text-[#0F172A]">
                          {row.pickQty.toLocaleString()}
                        </td>
                        <td className="py-2.5 px-4 border-r border-slate-300/80 font-bold text-[#0F172A]">
                          {row.gtinCount}
                        </td>
                        <td className="py-2.5 px-4 text-left font-semibold text-[11px] truncate max-w-md text-[#0F172A]">
                          {row.styleList}
                        </td>
                      </tr>
                    ))}
                    {/* Grand Total Row */}
                    <tr className="bg-[#047857] text-white font-black text-xs sticky bottom-0 border-t-2 border-emerald-900 shadow-md">
                      <td className="py-2.5 px-4 border-r border-emerald-800 tracking-wider font-black">
                        GRAND TOTAL
                      </td>
                      <td className="py-2.5 px-4 border-r border-emerald-800 font-black">
                        {processedState.buttonSummary.grandTotalQty.toLocaleString()}
                      </td>
                      <td className="py-2.5 px-4 border-r border-emerald-800 font-black">
                        {processedState.buttonSummary.grandTotalGtin.toLocaleString()}
                      </td>
                      <td className="py-2.5 px-4 text-left italic font-semibold opacity-95">
                        {processedState.buttonSummary.rows.length} Total Batches Across{' '}
                        {processedState.buttonSummary.basePOGroupsCount} Groups
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            ) : (
              <div
                className={`p-12 text-center border-2 border-dashed rounded-2xl ${
                  isDark ? 'border-slate-800 text-slate-500' : 'border-slate-300 text-slate-400'
                }`}
              >
                <FileSpreadsheet className="w-10 h-10 mx-auto mb-2 opacity-50" />
                <p className="text-xs font-bold">No button summary generated yet.</p>
                <p className="text-[11px] mt-0.5">
                  Load Customer Orders and HJ Inventory, then click "Run Sales Matching" to generate the summary.
                </p>
              </div>
            )}
          </div>
        )}

        {/* Tab 2: Summery Sheet Table */}
        {activeTab === 'summary' && (
          <div className="space-y-3">
            {/* Search & Filter Bar */}
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
              <div className="relative flex-1 max-w-sm">
                <Search className="w-3.5 h-3.5 absolute left-3 top-2.5 text-slate-400" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Search PO, SKU, Style, Location..."
                  className={`w-full pl-9 pr-3 py-1.5 rounded-xl border-2 text-xs font-medium focus:outline-none focus:ring-2 focus:ring-indigo-500 ${
                    isDark
                      ? 'bg-slate-950 border-slate-700 text-white placeholder-slate-500'
                      : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
                  }`}
                />
              </div>

              <button
                onClick={() => setOnlyIssuesFilter(!onlyIssuesFilter)}
                className={`px-3 py-1.5 rounded-xl border-2 text-xs font-bold flex items-center space-x-1.5 transition-all cursor-pointer active:scale-95 ${
                  onlyIssuesFilter
                    ? 'bg-rose-600 text-white border-rose-400 shadow-md'
                    : isDark
                    ? 'bg-slate-800 border-slate-700 text-slate-400 hover:text-white'
                    : 'bg-slate-100 border-slate-200 text-slate-600 hover:bg-slate-200'
                }`}
              >
                <AlertTriangle className="w-3.5 h-3.5" />
                <span>Show Shortage Issues Only</span>
              </button>
            </div>

            {filteredSummary.length > 0 ? (
              <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
                <table className="w-full text-center border-collapse text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr
                      className={`font-black text-xs uppercase tracking-wider border-b-2 ${
                        isDark
                          ? 'bg-slate-800 text-slate-200 border-slate-700'
                          : 'bg-slate-200 text-slate-800 border-slate-300'
                      }`}
                    >
                      <th className="py-2.5 px-3">PO No</th>
                      <th className="py-2.5 px-3">GTIN</th>
                      <th className="py-2.5 px-3">Sales Part No</th>
                      <th className="py-2.5 px-3">FGM Size</th>
                      <th className="py-2.5 px-3">Global Style</th>
                      <th className="py-2.5 px-3">Reserved Qty</th>
                      <th className="py-2.5 px-3">Inventory Qty</th>
                      <th className="py-2.5 px-3">Variance</th>
                      <th className="py-2.5 px-3">Status</th>
                      <th className="py-2.5 px-3">Location</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredSummary.map((r, idx) => {
                      const isIssue = r.status === 'ISSUE';
                      return (
                        <tr
                          key={idx}
                          className={`border-b transition-all ${
                            isIssue
                              ? 'bg-rose-100/90 dark:bg-rose-950/40 border-rose-200 dark:border-rose-900/50 text-slate-900 dark:text-rose-100 font-bold'
                              : isDark
                              ? 'border-slate-800 hover:bg-slate-800/40 text-slate-300'
                              : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                          }`}
                        >
                          <td className="py-2 px-3 font-black">{r.poNo}</td>
                          <td className="py-2 px-3 font-mono text-[11px]">{r.gtin}</td>
                          <td className="py-2 px-3 font-semibold">{r.salesPartNo}</td>
                          <td className="py-2 px-3">{r.fgmSize}</td>
                          <td className="py-2 px-3">{r.globalStyleCode}</td>
                          <td className="py-2 px-3 font-bold">{r.reservedQty}</td>
                          <td className="py-2 px-3 font-bold">{r.inventoryQty}</td>
                          <td
                            className={`py-2 px-3 font-black ${
                              isIssue ? 'text-rose-600 dark:text-rose-400' : 'text-emerald-600'
                            }`}
                          >
                            {r.variance}
                          </td>
                          <td className="py-2 px-3">
                            <span
                              className={`px-2 py-0.5 rounded-full text-[10px] font-black border ${
                                isIssue
                                  ? 'bg-rose-600 text-white border-rose-400'
                                  : 'bg-emerald-500/10 text-emerald-600 border-emerald-500/30'
                              }`}
                            >
                              {r.status}
                            </span>
                          </td>
                          <td className="py-2 px-3 font-mono text-[11px]">{r.location}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            ) : (
              <div
                className={`p-12 text-center border-2 border-dashed rounded-2xl ${
                  isDark ? 'border-slate-800 text-slate-500' : 'border-slate-300 text-slate-400'
                }`}
              >
                <p className="text-xs font-bold">No summary records match your filter.</p>
              </div>
            )}
          </div>
        )}

        {/* Tab 3: NewCustomerOrder */}
        {activeTab === 'new_orders' && (
          <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
            {processedState?.newCustomerOrder ? (
              <table className="w-full text-center border-collapse text-xs">
                <thead className="sticky top-0 z-20">
                  <tr
                    className={`font-black text-xs uppercase tracking-wider border-b-2 ${
                      isDark
                        ? 'bg-slate-800 text-slate-200 border-slate-700'
                        : 'bg-slate-200 text-slate-800 border-slate-300'
                    }`}
                  >
                    {NEW_CUSTOMER_ORDER_HEADERS.map((h, i) => (
                      <th key={i} className="py-2.5 px-3">
                        {h}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {processedState.newCustomerOrder.map((r, idx) => (
                    <tr
                      key={idx}
                      className={`border-b ${
                        isDark
                          ? 'border-slate-800 hover:bg-slate-800/40 text-slate-300'
                          : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                      }`}
                    >
                      <td className="py-2 px-3 font-semibold">{r.salesPartNo}</td>
                      <td className="py-2 px-3">{r.globalStyleCode}</td>
                      <td className="py-2 px-3 font-bold">{r.reservedQty}</td>
                      <td className="py-2 px-3 font-mono text-[11px]">{r.inventoryGtinNo}</td>
                      <td className="py-2 px-3">{r.fgmSize}</td>
                      <td className="py-2 px-3 font-bold text-slate-400">{r.originalPONo}</td>
                      <td className="py-2 px-3 font-black text-indigo-500">{r.newPONo}</td>
                      <td className="py-2 px-3 font-bold">{r.poSerialNo}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : (
              <div className="p-12 text-center text-slate-400 text-xs">
                Run sales matching to view NewCustomerOrder table.
              </div>
            )}
          </div>
        )}

        {/* Tab 4: OutBound Detail */}
        {activeTab === 'outbound_detail' && (
          <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
            {processedState?.outboundDetail ? (
              <table className="w-full text-center border-collapse text-[11px]">
                <thead className="sticky top-0 z-20">
                  <tr
                    className={`font-black text-[10px] uppercase border-b-2 ${
                      isDark
                        ? 'bg-slate-800 text-slate-200 border-slate-700'
                        : 'bg-slate-200 text-slate-800 border-slate-300'
                    }`}
                  >
                    {OUTBOUND_DETAIL_HEADERS.map((h, i) => (
                      <th key={i} className="py-2 px-2 whitespace-nowrap">
                        {h || `Col ${i + 1}`}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {processedState.outboundDetail.slice(1).map((row, idx) => (
                    <tr
                      key={idx}
                      className={`border-b ${
                        isDark
                          ? 'border-slate-800 hover:bg-slate-800/40 text-slate-300'
                          : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                      }`}
                    >
                      {row.map((c, ci) => (
                        <td key={ci} className="py-1.5 px-2 whitespace-nowrap">
                          {c != null ? String(c) : ''}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : (
              <div className="p-12 text-center text-slate-400 text-xs">
                Run sales matching to view OutBound Detail.
              </div>
            )}
          </div>
        )}

        {/* Tab 5: OutBound MASTER */}
        {activeTab === 'outbound_master' && (
          <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
            {processedState?.outboundMaster ? (
              <table className="w-full text-center border-collapse text-[11px]">
                <thead className="sticky top-0 z-20">
                  <tr
                    className={`font-black text-[10px] uppercase border-b-2 ${
                      isDark
                        ? 'bg-slate-800 text-slate-200 border-slate-700'
                        : 'bg-slate-200 text-slate-800 border-slate-300'
                      }`}
                  >
                    {OUTBOUND_MASTER_HEADERS.map((h, i) => (
                      <th key={i} className="py-2 px-2 whitespace-nowrap">
                        {h || `Col ${i + 1}`}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {processedState.outboundMaster.slice(1).map((row, idx) => (
                    <tr
                      key={idx}
                      className={`border-b ${
                        isDark
                          ? 'border-slate-800 hover:bg-slate-800/40 text-slate-300'
                          : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                      }`}
                    >
                      {row.map((c, ci) => (
                        <td key={ci} className="py-1.5 px-2 whitespace-nowrap">
                          {c != null ? String(c) : ''}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : (
              <div className="p-12 text-center text-slate-400 text-xs">
                Run sales matching to view OutBound MASTER.
              </div>
            )}
          </div>
        )}

        {/* Tab 6: Cleaned Inventory (BG=0) */}
        {activeTab === 'cleaned_inv' && (
          <div className="space-y-3">
            <div className="flex items-center justify-between text-xs font-bold text-slate-500">
              <span>
                Cleaned Rows (BG == 0):{' '}
                {processedState
                  ? (processedState.cleanedInventory.length - 1).toLocaleString()
                  : 'Run matching to clean'}
              </span>
              <span>"AMANTE-" prefix stripped from Col F</span>
            </div>
            <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
              {processedState?.cleanedInventory ? (
                <table className="w-full text-center border-collapse text-[11px]">
                  <thead className="sticky top-0 z-20">
                    <tr
                      className={`font-black text-[10px] uppercase border-b-2 ${
                        isDark
                          ? 'bg-slate-800 text-slate-200 border-slate-700'
                          : 'bg-slate-200 text-slate-800 border-slate-300'
                      }`}
                    >
                      {processedState.cleanedInventory[0]?.map((h, i) => (
                        <th key={i} className="py-2 px-2 whitespace-nowrap">
                          {h || `Col ${i + 1}`}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {processedState.cleanedInventory.slice(1, 100).map((row, idx) => (
                      <tr
                        key={idx}
                        className={`border-b ${
                          isDark
                            ? 'border-slate-800 hover:bg-slate-800/40 text-slate-300'
                            : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                        }`}
                      >
                        {row.map((c, ci) => (
                          <td key={ci} className="py-1.5 px-2 whitespace-nowrap">
                            {String(c)}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : (
                <div className="p-12 text-center text-slate-400 text-xs">
                  Cleaned inventory will display here once sales data is processed.
                </div>
              )}
            </div>
          </div>
        )}

        {/* Tab 7: Master MRP DB (Shared) */}
        {activeTab === 'mrp_db' && (
          <div className="space-y-3">
            <div className="flex items-center justify-between text-xs font-bold text-slate-500">
              <span className="text-purple-500 font-black">
                Master MRP Database: {Math.max(0, safeMrpRows.length - 1).toLocaleString()} SKUs
              </span>
              <span>Loaded from: {mrpSource === 'supabase' ? 'Supabase Cloud DB' : 'Local Cache'}</span>
            </div>
            <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
              {safeMrpRows.length > 0 ? (
                <table className="w-full text-center border-collapse text-[11px]">
                  <thead className="sticky top-0 z-20">
                    <tr
                      className={`font-black text-[10px] uppercase border-b-2 ${
                        isDark
                          ? 'bg-slate-800 text-slate-200 border-slate-700'
                          : 'bg-slate-200 text-slate-800 border-slate-300'
                      }`}
                    >
                      {safeMrpRows[0]?.map((h, i) => (
                        <th key={i} className="py-2 px-2 whitespace-nowrap">
                          {h || `Col ${i + 1}`}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {safeMrpRows.slice(1, 100).map((row, idx) => (
                      <tr
                        key={idx}
                        className={`border-b ${
                          isDark
                            ? 'border-slate-800 hover:bg-slate-800/40 text-slate-300'
                            : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                        }`}
                      >
                        {row.map((c, ci) => (
                          <td key={ci} className="py-1.5 px-2 whitespace-nowrap">
                            {String(c)}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : (
                <div className="p-12 text-center text-slate-400 text-xs">
                  No MRP Master rows found.
                </div>
              )}
            </div>
          </div>
        )}

        {/* Tab 8: Master SKU DB (Shared - All 22 Columns from Amante SKUSheet) */}
        {activeTab === 'sku_db' && (
          <div className="space-y-3">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
              <div className="flex items-center space-x-2">
                <span className="text-blue-500 font-black text-xs">
                  Master SKU Database: {Math.max(0, safeSkuRows.length - 1).toLocaleString()} SKUs
                </span>
                <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-blue-500/10 text-blue-500 border border-blue-500/30">
                  {skuSource === 'supabase' ? 'Cloud Synced' : skuSource === 'local' ? 'Local Cache' : 'Ready'}
                </span>
              </div>

              {/* Search Bar for SKU Master Table */}
              <div className="relative w-full sm:w-80">
                <Search className="w-3.5 h-3.5 absolute left-3 top-2.5 text-slate-400" />
                <input
                  type="text"
                  value={skuSearchQuery}
                  onChange={(e) => setSkuSearchQuery(e.target.value)}
                  placeholder="Search Part No, Style, GTIN, Size, Color..."
                  className={`w-full pl-9 pr-3 py-1.5 rounded-xl border-2 text-xs font-medium focus:outline-none focus:ring-2 focus:ring-blue-500 ${
                    isDark
                      ? 'bg-slate-950 border-slate-700 text-white placeholder-slate-500'
                      : 'bg-slate-50 border-slate-300 text-slate-900 placeholder-slate-400'
                  }`}
                />
              </div>
            </div>

            <div className="overflow-x-auto border-2 border-slate-200 dark:border-slate-800 rounded-2xl shadow-inner max-h-[550px]">
              {safeSkuRows.length > 1 ? (
                <table className="w-full text-center border-collapse text-[11px]">
                  <thead className="sticky top-0 z-20">
                    <tr
                      className={`font-black text-[10px] uppercase border-b-2 ${
                        isDark
                          ? 'bg-slate-800 text-slate-200 border-slate-700'
                          : 'bg-slate-200 text-slate-800 border-slate-300'
                      }`}
                    >
                      {(safeSkuRows[0] && safeSkuRows[0].length > 0 ? safeSkuRows[0] : SKU_HEADERS).map(
                        (h, i) => (
                          <th key={i} className="py-2.5 px-2.5 whitespace-nowrap border-r border-slate-300/30 dark:border-slate-700/50">
                            {h || `Col ${i + 1}`}
                          </th>
                        )
                      )}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredSkuRows.map((row, idx) => (
                      <tr
                        key={idx}
                        className={`border-b ${
                          isDark
                            ? 'border-slate-800 hover:bg-slate-800/40 text-slate-300'
                            : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                        }`}
                      >
                        {row.map((c, ci) => (
                          <td
                            key={ci}
                            className={`py-1.5 px-2.5 whitespace-nowrap border-r border-slate-200/50 dark:border-slate-800/60 ${
                              ci === 0 || ci === 10
                                ? 'font-black text-indigo-500'
                                : ci === 4 || ci === 2
                                ? 'font-mono text-[10px]'
                                : ''
                            }`}
                          >
                            {String(c)}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              ) : (
                <div className="p-12 text-center text-slate-400 text-xs">
                  <Database className="w-10 h-10 mx-auto mb-2 opacity-50" />
                  <p className="font-bold">No SKU Master data found in Database.</p>
                  <p className="text-[11px] mt-0.5">
                    Click "Update SKU DB" at the top to upload the master SKU Excel sheet.
                  </p>
                </div>
              )}
            </div>
            {safeSkuRows.length > 1 && (
              <div className="flex items-center justify-between text-[11px] text-slate-500 font-medium px-1">
                <span>
                  Showing {filteredSkuRows.length} of {Math.max(0, safeSkuRows.length - 1).toLocaleString()} SKUs
                </span>
                <span>Fixed Master SKU Database (Auto-matched with Customer Orders)</span>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
};
