import React, { useState, useMemo, useRef } from 'react';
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
  Sparkles,
  Barcode,
  Calendar,
  Package,
  FileCheck2,
  ArrowRight,
  Info,
  Clock,
  Scan,
} from 'lucide-react';
import {
  CustomerOrderItem,
  BarcodePickProcessResult,
  parseCustomerOrderFile,
  parseInventoryFile,
  runBarcodePickAllocation,
  exportUploadExcel,
  getFormattedCurrentDate,
} from '../lib/barcodePickEngine';

interface BarcodePickViewProps {
  isDark: boolean;
  selectedCustomer: string;
  notify?: (type: 'success' | 'error' | 'info', message: string) => void;
}

export const BarcodePickView: React.FC<BarcodePickViewProps> = ({
  isDark,
  selectedCustomer,
  notify = () => {},
}) => {
  // Input Configuration
  const [orderNo, setOrderNo] = useState<string>('M52200');
  const [orderDate, setOrderDate] = useState<string>(getFormattedCurrentDate());
  const [detectedOrderNo, setDetectedOrderNo] = useState<string | null>(null);

  // Customer Order File State
  const [customerOrderItems, setCustomerOrderItems] = useState<CustomerOrderItem[]>([]);
  const [customerOrderFileName, setCustomerOrderFileName] = useState<string>('');
  const [customerOrderRaw, setCustomerOrderRaw] = useState<(string | number)[][]>([]);
  const [isParsingCust, setIsParsingCust] = useState(false);

  // Inventory File State
  const [invRawRows, setInvRawRows] = useState<(string | number)[][]>([]);
  const [invHeaders, setInvHeaders] = useState<string[]>([]);
  const [invFileName, setInvFileName] = useState<string>('');
  const [invAvailableRows, setInvAvailableRows] = useState<number>(0);
  const [invAvailablePcs, setInvAvailablePcs] = useState<number>(0);
  const [isParsingInv, setIsParsingInv] = useState(false);

  // Execution Result State
  const [result, setResult] = useState<BarcodePickProcessResult | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [copiedShortages, setCopiedShortages] = useState(false);

  // Table View & Search
  const [tableSearch, setTableSearch] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'partial' | 'full'>('all');
  const [currentPage, setCurrentPage] = useState(1);
  const pageSize = 25;

  const custFileRef = useRef<HTMLInputElement>(null);
  const invFileRef = useRef<HTMLInputElement>(null);

  // Handle Customer Order File Upload
  const handleCustomerOrderUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsParsingCust(true);
    try {
      const parsed = await parseCustomerOrderFile(file);
      setCustomerOrderItems(parsed.items);
      setCustomerOrderFileName(file.name);
      setCustomerOrderRaw(parsed.rawRows);

      if (parsed.detectedOrderNo) {
        setDetectedOrderNo(parsed.detectedOrderNo);
        setOrderNo(parsed.detectedOrderNo);
        notify(
          'info',
          `Detected Order Number "${parsed.detectedOrderNo}" from filename.`
        );
      }

      notify(
        'success',
        `Loaded ${parsed.items.length} customer order lines from ${file.name}`
      );
    } catch (err: any) {
      notify('error', err.message || 'Failed to parse Customer Order file.');
    } finally {
      setIsParsingCust(false);
      if (custFileRef.current) custFileRef.current.value = '';
    }
  };

  // Handle Inventory File Upload
  const handleInventoryUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsParsingInv(true);
    try {
      const parsed = await parseInventoryFile(file);
      setInvHeaders(parsed.headers);
      setInvRawRows(parsed.rawRows);
      setInvFileName(file.name);
      setInvAvailableRows(parsed.availableRowCount);
      setInvAvailablePcs(parsed.totalAvailablePcs);

      notify(
        'success',
        `Loaded inventory (${parsed.availableRowCount} available rows, ${parsed.totalAvailablePcs.toLocaleString()} PCS).`
      );
    } catch (err: any) {
      notify('error', err.message || 'Failed to parse Inventory file.');
    } finally {
      setIsParsingInv(false);
      if (invFileRef.current) invFileRef.current.value = '';
    }
  };

  // Run Allocation
  const handleRunAllocation = () => {
    if (customerOrderItems.length === 0) {
      notify('error', 'Please upload a valid Customer Order file first.');
      return;
    }
    if (invRawRows.length < 2) {
      notify('error', 'Please upload a valid Inventory file first.');
      return;
    }

    const cleanOrd = orderNo.trim() || 'M52200';

    setIsProcessing(true);
    setTimeout(() => {
      try {
        const res = runBarcodePickAllocation({
          orderNo: cleanOrd,
          orderDate,
          customerOrders: customerOrderItems,
          inventoryRawRows: invRawRows,
          headers: invHeaders,
        });

        setResult(res);
        setCurrentPage(1);

        if (res.shortages.length > 0) {
          notify(
            'info',
            `Allocation completed with ${res.shortages.length} shortage items.`
          );
        } else {
          notify('success', 'Allocation completed successfully! 100% fulfilled.');
        }
      } catch (err: any) {
        notify('error', err.message || 'Error running allocation.');
      } finally {
        setIsProcessing(false);
      }
    }, 100);
  };

  // Export UPLOAD file
  const handleExportExcel = async () => {
    if (!result || result.uploadRows.length === 0) {
      notify('error', 'No allocated data to export.');
      return;
    }

    setIsExporting(true);
    try {
      await exportUploadExcel(result);
      notify('success', `Exported UPLOAD_${result.orderNo}.xlsx successfully.`);
    } catch (err: any) {
      notify('error', err.message || 'Failed to export Excel file.');
    } finally {
      setIsExporting(false);
    }
  };

  // Reset / Clear All
  const handleReset = () => {
    setCustomerOrderItems([]);
    setCustomerOrderFileName('');
    setCustomerOrderRaw([]);
    setInvRawRows([]);
    setInvHeaders([]);
    setInvFileName('');
    setInvAvailableRows(0);
    setInvAvailablePcs(0);
    setResult(null);
    setDetectedOrderNo(null);
    setOrderNo('M52200');
    setTableSearch('');
    notify('info', 'Barcode Pick workspace reset.');
  };

  // Copy Shortages Log
  const handleCopyShortages = () => {
    if (!result || result.shortages.length === 0) return;
    const lines = [
      `SHORTAGE REPORT - ORDER: ${result.orderNo}`,
      `Generated: ${result.orderDate}`,
      `Total Shortage Items: ${result.shortages.length}`,
      '------------------------------------------------',
      ...result.shortages.map(
        (s) =>
          `* GTIN: ${s.gtin} | Required: ${s.requiredQty} | Allocated: ${s.allocatedQty} | Shortage: ${s.shortageQty}`
      ),
    ];
    navigator.clipboard.writeText(lines.join('\n'));
    setCopiedShortages(true);
    notify('success', 'Shortage report copied to clipboard.');
    setTimeout(() => setCopiedShortages(false), 2000);
  };

  // Total Customer Order Required PCS
  const totalCustomerOrderQty = useMemo(() => {
    return customerOrderItems.reduce((sum, item) => sum + item.qty, 0);
  }, [customerOrderItems]);

  // Filtered Upload Rows for preview table
  const filteredUploadRows = useMemo(() => {
    if (!result) return [];
    let list = result.uploadRows;

    if (filterMode === 'partial') {
      list = list.filter((r) => r.isPartial);
    } else if (filterMode === 'full') {
      list = list.filter((r) => !r.isPartial);
    }

    if (tableSearch.trim()) {
      const q = tableSearch.toLowerCase().trim();
      list = list.filter((r) => {
        return (
          r.gtin.toLowerCase().includes(q) ||
          String(r.pickQty).includes(q) ||
          r.data.some((val) => String(val).toLowerCase().includes(q))
        );
      });
    }

    return list;
  }, [result, filterMode, tableSearch]);

  const totalPages = Math.max(1, Math.ceil(filteredUploadRows.length / pageSize));
  const paginatedRows = useMemo(() => {
    const start = (currentPage - 1) * pageSize;
    return filteredUploadRows.slice(start, start + pageSize);
  }, [filteredUploadRows, currentPage, pageSize]);

  return (
    <div className="space-y-6">
      {/* =====================================================================
          TOP HEADER & METADATA BAR
          ===================================================================== */}
      <div
        className={`p-6 rounded-3xl border-2 transition-all ${
          isDark
            ? 'bg-[#0E1626]/90 border-slate-800 shadow-xl'
            : 'bg-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-center gap-3.5">
            <div className="w-13 h-13 rounded-2xl bg-gradient-to-tr from-cyan-600 via-blue-600 to-indigo-600 flex items-center justify-center shadow-lg shadow-cyan-500/25 text-white">
              <Barcode className="w-7 h-7" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className={`text-xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  Barcode Pick
                </h1>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black uppercase tracking-wider bg-cyan-500/15 text-cyan-500 border border-cyan-500/30">
                  {selectedCustomer}
                </span>
                <span className="px-2 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-wider bg-emerald-500/15 text-emerald-500 border border-emerald-500/30">
                  ModBulkPick
                </span>
              </div>
              <p className={`text-xs mt-1 font-medium ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
                Automated sequential GTIN inventory allocation, UPLOAD generator, and partial-row tracking.
              </p>
            </div>
          </div>

          {/* Order No & Date Configuration */}
          <div className="flex flex-wrap items-center gap-3 bg-slate-900/40 p-2.5 rounded-2xl border border-slate-700/60">
            <div>
              <label className="block text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
                Order Number (Load ID)
              </label>
              <div className="relative">
                <input
                  type="text"
                  value={orderNo}
                  onChange={(e) => setOrderNo(e.target.value.toUpperCase())}
                  placeholder="e.g. M52200"
                  className={`w-36 px-3 py-1.5 rounded-xl border-2 text-xs font-black uppercase focus:outline-none focus:border-cyan-500 ${
                    isDark
                      ? 'bg-slate-900 border-slate-700 text-white'
                      : 'bg-white border-slate-300 text-slate-900'
                  }`}
                />
                {detectedOrderNo && detectedOrderNo === orderNo && (
                  <span
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-[9px] font-extrabold text-cyan-400 bg-cyan-950 px-1.5 py-0.5 rounded border border-cyan-700"
                    title="Auto-detected from Customer Order filename"
                  >
                    AUTO
                  </span>
                )}
              </div>
            </div>

            <div>
              <label className="block text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
                Order Date
              </label>
              <div className="flex items-center gap-1.5">
                <input
                  type="date"
                  value={orderDate}
                  onChange={(e) => setOrderDate(e.target.value)}
                  className={`px-3 py-1.5 rounded-xl border-2 text-xs font-black focus:outline-none focus:border-cyan-500 ${
                    isDark
                      ? 'bg-slate-900 border-slate-700 text-white'
                      : 'bg-white border-slate-300 text-slate-900'
                  }`}
                />
              </div>
            </div>

            <div className="self-end">
              <button
                onClick={handleReset}
                className={`p-2 rounded-xl border-2 transition cursor-pointer active:scale-95 ${
                  isDark
                    ? 'border-slate-700 bg-slate-800 text-slate-300 hover:bg-slate-700 hover:text-white'
                    : 'border-slate-200 bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
                title="Reset Workspace"
              >
                <Trash2 className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* =====================================================================
          DUAL UPLOAD STATIONS (Customer Order & Inventory)
          ===================================================================== */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
        {/* 1. Customer Order Upload Card */}
        <div
          className={`p-5 rounded-3xl border-2 transition-all flex flex-col justify-between ${
            customerOrderItems.length > 0
              ? isDark
                ? 'bg-cyan-950/20 border-cyan-500/40'
                : 'bg-cyan-50/50 border-cyan-300'
              : isDark
              ? 'bg-[#0E1626]/80 border-slate-800'
              : 'bg-white border-slate-200'
          }`}
        >
          <div>
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-cyan-500/15 border border-cyan-500/30 flex items-center justify-center text-cyan-400">
                  <FileSpreadsheet className="w-5 h-5" />
                </div>
                <div>
                  <h3 className={`text-sm font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                    1. Customer Order
                  </h3>
                  <span className="text-[10px] text-slate-400 font-medium">
                    Reads GTIN (Col C) & Reserved/Sales Qty (Col G/E)
                  </span>
                </div>
              </div>
              {customerOrderItems.length > 0 ? (
                <span className="px-2.5 py-1 rounded-full text-[10px] font-black uppercase tracking-wider bg-emerald-500 text-white flex items-center gap-1 shadow-sm">
                  <CheckCircle2 className="w-3 h-3" /> Ready
                </span>
              ) : (
                <span className="px-2.5 py-1 rounded-full text-[10px] font-black uppercase tracking-wider bg-slate-700 text-slate-300">
                  Required
                </span>
              )}
            </div>

            {customerOrderItems.length > 0 ? (
              <div className="p-3 rounded-2xl bg-slate-900/40 border border-slate-700/60 space-y-1.5 my-3">
                <div className="flex items-center justify-between text-xs">
                  <span className="text-slate-400 font-medium truncate max-w-[200px]">
                    📄 {customerOrderFileName}
                  </span>
                  <span className="text-cyan-400 font-black">
                    {customerOrderItems.length.toLocaleString()} GTINs
                  </span>
                </div>
                <div className="flex items-center justify-between text-xs pt-1 border-t border-slate-800">
                  <span className="text-slate-400 font-medium">Total Demand:</span>
                  <span className="text-white font-black">
                    {totalCustomerOrderQty.toLocaleString()} PCS
                  </span>
                </div>
              </div>
            ) : (
              <p className="text-xs text-slate-500 my-4 leading-relaxed">
                Upload the Customer Order Excel or CSV workbook. Supports auto Order No detection (e.g. M52200) from filename.
              </p>
            )}
          </div>

          <div className="mt-3">
            <input
              ref={custFileRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleCustomerOrderUpload}
              className="hidden"
            />
            <button
              onClick={() => custFileRef.current?.click()}
              disabled={isParsingCust}
              className={`w-full py-2.5 px-4 rounded-xl border-2 text-xs font-black flex items-center justify-center gap-2 cursor-pointer transition active:scale-95 shadow-sm ${
                customerOrderItems.length > 0
                  ? isDark
                    ? 'border-cyan-500/50 bg-cyan-600/20 text-cyan-300 hover:bg-cyan-600/30'
                    : 'border-cyan-300 bg-cyan-50 text-cyan-800 hover:bg-cyan-100'
                  : 'border-dashed border-slate-600 hover:border-cyan-500 text-slate-300 hover:text-white bg-slate-900/30 hover:bg-slate-900/60'
              }`}
            >
              {isParsingCust ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin text-cyan-400" />
                  <span>Parsing Customer Order...</span>
                </>
              ) : (
                <>
                  <Upload className="w-4 h-4 text-cyan-400" />
                  <span>{customerOrderItems.length > 0 ? 'Replace Customer Order' : 'Upload Customer Order File'}</span>
                </>
              )}
            </button>
          </div>
        </div>

        {/* 2. Inventory Upload Card */}
        <div
          className={`p-5 rounded-3xl border-2 transition-all flex flex-col justify-between ${
            invRawRows.length > 1
              ? isDark
                ? 'bg-indigo-950/20 border-indigo-500/40'
                : 'bg-indigo-50/50 border-indigo-300'
              : isDark
              ? 'bg-[#0E1626]/80 border-slate-800'
              : 'bg-white border-slate-200'
          }`}
        >
          <div>
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-indigo-500/15 border border-indigo-500/30 flex items-center justify-center text-indigo-400">
                  <Layers className="w-5 h-5" />
                </div>
                <div>
                  <h3 className={`text-sm font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                    2. Inventory Master
                  </h3>
                  <span className="text-[10px] text-slate-400 font-medium">
                    Reads GTIN (Col F), Qty (Col I) & Status='AVAILABLE' (Col L)
                  </span>
                </div>
              </div>
              {invRawRows.length > 1 ? (
                <span className="px-2.5 py-1 rounded-full text-[10px] font-black uppercase tracking-wider bg-emerald-500 text-white flex items-center gap-1 shadow-sm">
                  <CheckCircle2 className="w-3 h-3" /> Ready
                </span>
              ) : (
                <span className="px-2.5 py-1 rounded-full text-[10px] font-black uppercase tracking-wider bg-slate-700 text-slate-300">
                  Required
                </span>
              )}
            </div>

            {invRawRows.length > 1 ? (
              <div className="p-3 rounded-2xl bg-slate-900/40 border border-slate-700/60 space-y-1.5 my-3">
                <div className="flex items-center justify-between text-xs">
                  <span className="text-slate-400 font-medium truncate max-w-[200px]">
                    📦 {invFileName}
                  </span>
                  <span className="text-indigo-400 font-black">
                    {invAvailableRows.toLocaleString()} Available Rows
                  </span>
                </div>
                <div className="flex items-center justify-between text-xs pt-1 border-t border-slate-800">
                  <span className="text-slate-400 font-medium">Total Available:</span>
                  <span className="text-white font-black">
                    {invAvailablePcs.toLocaleString()} PCS
                  </span>
                </div>
              </div>
            ) : (
              <p className="text-xs text-slate-500 my-4 leading-relaxed">
                Upload the Inventory Excel workbook. All 62+ columns will be preserved in the generated UPLOAD output.
              </p>
            )}
          </div>

          <div className="mt-3">
            <input
              ref={invFileRef}
              type="file"
              accept=".xlsx,.xls,.xlsb,.csv"
              onChange={handleInventoryUpload}
              className="hidden"
            />
            <button
              onClick={() => invFileRef.current?.click()}
              disabled={isParsingInv}
              className={`w-full py-2.5 px-4 rounded-xl border-2 text-xs font-black flex items-center justify-center gap-2 cursor-pointer transition active:scale-95 shadow-sm ${
                invRawRows.length > 1
                  ? isDark
                    ? 'border-indigo-500/50 bg-indigo-600/20 text-indigo-300 hover:bg-indigo-600/30'
                    : 'border-indigo-300 bg-indigo-50 text-indigo-800 hover:bg-indigo-100'
                  : 'border-dashed border-slate-600 hover:border-indigo-500 text-slate-300 hover:text-white bg-slate-900/30 hover:bg-slate-900/60'
              }`}
            >
              {isParsingInv ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin text-indigo-400" />
                  <span>Parsing Inventory...</span>
                </>
              ) : (
                <>
                  <Upload className="w-4 h-4 text-indigo-400" />
                  <span>{invRawRows.length > 1 ? 'Replace Inventory Master' : 'Upload Inventory Excel File'}</span>
                </>
              )}
            </button>
          </div>
        </div>
      </div>

      {/* =====================================================================
          ACTION PIPELINE BAR
          ===================================================================== */}
      <div
        className={`p-4 rounded-3xl border-2 flex flex-col sm:flex-row items-center justify-between gap-4 ${
          isDark ? 'bg-[#0E1626]/90 border-slate-800' : 'bg-white border-slate-200 shadow-sm'
        }`}
      >
        <div className="flex items-center gap-2 text-xs text-slate-400 font-medium">
          <Info className="w-4 h-4 text-cyan-400 shrink-0" />
          <span>
            Matching sequential top-to-bottom GTIN orders against Available inventory rows. Partial picks are tagged & yellow highlighted.
          </span>
        </div>

        <div className="flex items-center gap-3 w-full sm:w-auto">
          {/* Main Action Button */}
          <button
            onClick={handleRunAllocation}
            disabled={
              customerOrderItems.length === 0 ||
              invRawRows.length < 2 ||
              isProcessing
            }
            className={`flex-1 sm:flex-initial px-6 py-3 rounded-2xl font-black text-sm flex items-center justify-center gap-2.5 shadow-lg transition cursor-pointer active:scale-95 ${
              customerOrderItems.length > 0 && invRawRows.length > 1 && !isProcessing
                ? 'bg-gradient-to-r from-cyan-500 via-blue-600 to-indigo-600 hover:from-cyan-400 hover:to-indigo-500 text-white shadow-cyan-500/25 ring-2 ring-cyan-500/40'
                : 'bg-slate-800 text-slate-500 border border-slate-700 cursor-not-allowed opacity-60'
            }`}
          >
            {isProcessing ? (
              <>
                <RefreshCw className="w-4 h-4 animate-spin text-white" />
                <span>Generating Allocation...</span>
              </>
            ) : (
              <>
                <Play className="w-4 h-4 fill-white text-white" />
                <span>Generate Bulk Pick Upload</span>
              </>
            )}
          </button>

          {/* Export Button */}
          <button
            onClick={handleExportExcel}
            disabled={!result || result.uploadRows.length === 0 || isExporting}
            className={`px-5 py-3 rounded-2xl font-black text-sm flex items-center justify-center gap-2 border-2 transition cursor-pointer active:scale-95 shadow-sm ${
              result && result.uploadRows.length > 0 && !isExporting
                ? 'border-emerald-500 bg-emerald-600 hover:bg-emerald-500 text-white shadow-emerald-500/20'
                : 'border-slate-800 bg-slate-800/40 text-slate-600 cursor-not-allowed'
            }`}
          >
            {isExporting ? (
              <>
                <RefreshCw className="w-4 h-4 animate-spin" />
                <span>Exporting...</span>
              </>
            ) : (
              <>
                <Download className="w-4 h-4" />
                <span>Export UPLOAD.xlsx</span>
              </>
            )}
          </button>
        </div>
      </div>

      {/* =====================================================================
          EXECUTION RESULTS & STATISTICAL KPI CARDS
          ===================================================================== */}
      {result && (
        <div className="space-y-5">
          <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
            {/* KPI 1: Order Details */}
            <div
              className={`p-4 rounded-2xl border-2 ${
                isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'
              }`}
            >
              <div className="flex items-center justify-between text-xs text-slate-400 mb-1 font-semibold">
                <span>Order Number</span>
                <Clock className="w-3.5 h-3.5 text-cyan-400" />
              </div>
              <div className="text-xl font-black text-cyan-400 truncate">
                {result.orderNo}
              </div>
              <div className="text-[11px] text-slate-500 mt-1 font-medium">
                Date: {result.orderDate} ({result.executionTimeSec}s)
              </div>
            </div>

            {/* KPI 2: Total Allocated Quantity */}
            <div
              className={`p-4 rounded-2xl border-2 ${
                isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'
              }`}
            >
              <div className="flex items-center justify-between text-xs text-slate-400 mb-1 font-semibold">
                <span>Total Allocated Qty</span>
                <Package className="w-3.5 h-3.5 text-indigo-400" />
              </div>
              <div className="text-xl font-black text-indigo-400">
                {result.totalAllocatedQty.toLocaleString()} PCS
              </div>
              <div className="text-[11px] text-slate-500 mt-1 font-medium">
                From {result.totalOrderLines.toLocaleString()} Demand Lines
              </div>
            </div>

            {/* KPI 3: Rows & Partial Rows */}
            <div
              className={`p-4 rounded-2xl border-2 ${
                result.partialRowsCount > 0
                  ? isDark
                    ? 'bg-yellow-950/20 border-yellow-600/40'
                    : 'bg-yellow-50 border-yellow-300'
                  : isDark
                  ? 'bg-slate-900/60 border-slate-800'
                  : 'bg-white border-slate-200'
              }`}
            >
              <div className="flex items-center justify-between text-xs text-slate-400 mb-1 font-semibold">
                <span>Allocated Rows</span>
                <Layers className="w-3.5 h-3.5 text-yellow-500" />
              </div>
              <div className="text-xl font-black text-white flex items-center gap-2">
                <span>{result.totalAllocatedRows.toLocaleString()}</span>
                {result.partialRowsCount > 0 && (
                  <span className="text-[10px] font-black uppercase px-2 py-0.5 rounded-full bg-yellow-400 text-yellow-950 shadow-xs">
                    {result.partialRowsCount} Split
                  </span>
                )}
              </div>
              <div className="text-[11px] text-slate-500 mt-1 font-medium">
                {result.partialRowsCount} Partial / Split (Yellow)
              </div>
            </div>

            {/* KPI 4: Shortages Status */}
            <div
              className={`p-4 rounded-2xl border-2 ${
                result.shortages.length > 0
                  ? isDark
                    ? 'bg-rose-950/20 border-rose-500/40 text-rose-400'
                    : 'bg-rose-50 border-rose-300 text-rose-700'
                  : isDark
                  ? 'bg-emerald-950/20 border-emerald-500/40 text-emerald-400'
                  : 'bg-emerald-50 border-emerald-300 text-emerald-700'
              }`}
            >
              <div className="flex items-center justify-between text-xs text-slate-400 mb-1 font-semibold">
                <span>Fulfillment Status</span>
                {result.shortages.length > 0 ? (
                  <AlertTriangle className="w-3.5 h-3.5 text-rose-500" />
                ) : (
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500" />
                )}
              </div>
              <div className="text-xl font-black">
                {result.shortages.length > 0 ? `${result.shortages.length} Shortages` : '100% Fulfilled'}
              </div>
              <div className="text-[11px] text-slate-500 mt-1 font-medium">
                {result.shortages.length > 0
                  ? 'Inventory insufficient for some GTINs'
                  : 'Zero shortages encountered'}
              </div>
            </div>
          </div>

          {/* =================================================================
              SHORTAGE WARNING BANNER / DRAWER (If any shortages exist)
              ================================================================= */}
          {result.shortages.length > 0 && (
            <div
              className={`p-4 rounded-2xl border-2 ${
                isDark
                  ? 'bg-rose-950/30 border-rose-600/50 text-rose-200'
                  : 'bg-rose-50 border-rose-300 text-rose-900'
              }`}
            >
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2">
                  <AlertTriangle className="w-5 h-5 text-rose-500 shrink-0" />
                  <span className="text-sm font-black text-rose-400">
                    Warning: {result.shortages.length} GTIN(s) had shortages in inventory
                  </span>
                </div>
                <button
                  onClick={handleCopyShortages}
                  className="px-3 py-1 rounded-xl text-xs font-bold bg-rose-600 hover:bg-rose-500 text-white flex items-center gap-1.5 transition active:scale-95 cursor-pointer shadow-xs"
                >
                  {copiedShortages ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                  <span>{copiedShortages ? 'Copied' : 'Copy Shortages Log'}</span>
                </button>
              </div>

              <div className="max-h-40 overflow-y-auto space-y-1 pr-2">
                {result.shortages.map((s, idx) => (
                  <div
                    key={idx}
                    className="flex items-center justify-between text-xs py-1 px-2.5 rounded-lg bg-black/20 font-mono"
                  >
                    <span className="font-bold text-rose-300">GTIN: {s.gtin}</span>
                    <span className="text-slate-400">
                      Req: <strong className="text-white">{s.requiredQty}</strong> | Allocated:{' '}
                      <strong className="text-emerald-400">{s.allocatedQty}</strong> | Shortage:{' '}
                      <strong className="text-rose-400">-{s.shortageQty}</strong>
                    </span>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* =================================================================
              UPLOAD PREVIEW TABLE
              ================================================================= */}
          <div
            className={`rounded-3xl border-2 overflow-hidden ${
              isDark ? 'bg-[#0E1626]/90 border-slate-800' : 'bg-white border-slate-200 shadow-sm'
            }`}
          >
            {/* Table Header Controls */}
            <div className="p-4 border-b border-slate-800/80 flex flex-col md:flex-row items-center justify-between gap-3">
              <div className="flex items-center gap-2.5">
                <FileCheck2 className="w-5 h-5 text-cyan-400" />
                <h3 className={`text-sm font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  Generated UPLOAD Sheet Preview ({result.uploadRows.length} Total Rows)
                </h3>
              </div>

              <div className="flex items-center gap-3 w-full md:w-auto">
                {/* Filter Mode */}
                <div className="flex items-center bg-slate-900/60 p-1 rounded-xl border border-slate-700/80 text-xs font-bold">
                  <button
                    onClick={() => {
                      setFilterMode('all');
                      setCurrentPage(1);
                    }}
                    className={`px-3 py-1 rounded-lg transition cursor-pointer ${
                      filterMode === 'all'
                        ? 'bg-cyan-500 text-white'
                        : 'text-slate-400 hover:text-white'
                    }`}
                  >
                    All ({result.uploadRows.length})
                  </button>
                  <button
                    onClick={() => {
                      setFilterMode('partial');
                      setCurrentPage(1);
                    }}
                    className={`px-3 py-1 rounded-lg transition cursor-pointer flex items-center gap-1 ${
                      filterMode === 'partial'
                        ? 'bg-yellow-400 text-yellow-950 font-black'
                        : 'text-yellow-400 hover:text-yellow-300'
                    }`}
                  >
                    Split / Partial ({result.partialRowsCount})
                  </button>
                  <button
                    onClick={() => {
                      setFilterMode('full');
                      setCurrentPage(1);
                    }}
                    className={`px-3 py-1 rounded-lg transition cursor-pointer ${
                      filterMode === 'full'
                        ? 'bg-cyan-500 text-white'
                        : 'text-slate-400 hover:text-white'
                    }`}
                  >
                    Full ({result.uploadRows.length - result.partialRowsCount})
                  </button>
                </div>

                {/* Search */}
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={tableSearch}
                    onChange={(e) => {
                      setTableSearch(e.target.value);
                      setCurrentPage(1);
                    }}
                    placeholder="Search GTIN / Order..."
                    className={`pl-9 pr-3 py-1.5 rounded-xl border-2 text-xs focus:outline-none focus:border-cyan-500 ${
                      isDark
                        ? 'bg-slate-900 border-slate-700 text-white'
                        : 'bg-white border-slate-300 text-slate-900'
                    }`}
                  />
                </div>
              </div>
            </div>

            {/* Table Content */}
            <div className="overflow-x-auto max-h-[500px]">
              <table className="w-full text-left text-xs whitespace-nowrap">
                <thead
                  className={`sticky top-0 z-10 text-[11px] font-black uppercase tracking-wider border-b ${
                    isDark
                      ? 'bg-slate-900 text-slate-300 border-slate-800'
                      : 'bg-slate-100 text-slate-700 border-slate-200'
                  }`}
                >
                  <tr>
                    <th className="py-2.5 px-3">#</th>
                    <th className="py-2.5 px-3">Type</th>
                    <th className="py-2.5 px-3 text-cyan-400">GTIN (Col F)</th>
                    <th className="py-2.5 px-3 text-emerald-400 text-right">Actual Qty (Col I)</th>
                    <th className="py-2.5 px-3">Order Type (Col AF)</th>
                    <th className="py-2.5 px-3">Order No (Col AG)</th>
                    <th className="py-2.5 px-3">Store Order (Col AH)</th>
                    <th className="py-2.5 px-3">Order Date (Col AK)</th>
                    <th className="py-2.5 px-3">Load ID (Col AL)</th>
                    <th className="py-2.5 px-3 text-slate-400">Src Inv Row</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800/60 font-mono text-[11px]">
                  {paginatedRows.length > 0 ? (
                    paginatedRows.map((r, idx) => {
                      const globalIdx = (currentPage - 1) * pageSize + idx + 1;
                      return (
                        <tr
                          key={idx}
                          className={`transition ${
                            r.isPartial
                              ? isDark
                                ? 'bg-yellow-950/40 text-yellow-200 hover:bg-yellow-950/60'
                                : 'bg-yellow-100 text-yellow-950 hover:bg-yellow-200'
                              : isDark
                              ? 'hover:bg-slate-800/40 text-slate-300'
                              : 'hover:bg-slate-50 text-slate-700'
                          }`}
                        >
                          <td className="py-2 px-3 font-sans text-slate-500 font-bold">{globalIdx}</td>
                          <td className="py-2 px-3 font-sans">
                            {r.isPartial ? (
                              <span className="px-2 py-0.5 rounded font-black text-[9px] uppercase tracking-wider bg-yellow-400 text-yellow-950 shadow-xs">
                                PARTIAL
                              </span>
                            ) : (
                              <span className="px-2 py-0.5 rounded font-black text-[9px] uppercase tracking-wider bg-slate-700 text-slate-300">
                                FULL
                              </span>
                            )}
                          </td>
                          <td className="py-2 px-3 font-bold text-cyan-400">
                            {String(r.data[5] || r.gtin)}
                          </td>
                          <td className="py-2 px-3 text-right font-black text-emerald-400">
                            {Number(r.data[8] || r.pickQty).toLocaleString()}
                          </td>
                          <td className="py-2 px-3">{String(r.data[31] || 'Sample Orders')}</td>
                          <td className="py-2 px-3 font-bold">{String(r.data[32] || result.orderNo)}</td>
                          <td className="py-2 px-3">{String(r.data[33] || result.orderNo)}</td>
                          <td className="py-2 px-3">{String(r.data[36] || result.orderDate)}</td>
                          <td className="py-2 px-3">{String(r.data[37] || result.orderNo)}</td>
                          <td className="py-2 px-3 text-slate-500">#{r.sourceInvRowIndex}</td>
                        </tr>
                      );
                    })
                  ) : (
                    <tr>
                      <td colSpan={10} className="py-8 text-center text-slate-500 font-sans">
                        No rows found matching current search or filter.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* Pagination Controls */}
            {totalPages > 1 && (
              <div className="p-3 border-t border-slate-800/80 flex items-center justify-between text-xs">
                <span className="text-slate-400 font-medium">
                  Showing {(currentPage - 1) * pageSize + 1} to{' '}
                  {Math.min(currentPage * pageSize, filteredUploadRows.length)} of{' '}
                  {filteredUploadRows.length} rows
                </span>

                <div className="flex items-center gap-1.5 font-bold">
                  <button
                    onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                    disabled={currentPage === 1}
                    className="px-3 py-1 rounded-lg border border-slate-700 bg-slate-800 text-slate-300 disabled:opacity-40 disabled:cursor-not-allowed hover:bg-slate-700 transition"
                  >
                    Previous
                  </button>
                  <span className="px-3 py-1 text-slate-400">
                    Page {currentPage} of {totalPages}
                  </span>
                  <button
                    onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                    disabled={currentPage === totalPages}
                    className="px-3 py-1 rounded-lg border border-slate-700 bg-slate-800 text-slate-300 disabled:opacity-40 disabled:cursor-not-allowed hover:bg-slate-700 transition"
                  >
                    Next
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
