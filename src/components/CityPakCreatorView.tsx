import React, { useState, useMemo, useEffect } from 'react';
import {
  Truck,
  FileSpreadsheet,
  Download,
  Copy,
  CheckCircle2,
  AlertCircle,
  UploadCloud,
  Search,
  Settings2,
  RefreshCw,
  Trash2,
  DollarSign,
  Package,
  MapPin,
  Phone,
  FileText,
  Layers,
  ChevronDown,
  ChevronUp,
} from 'lucide-react';
import {
  CitypakRow,
  CitypakSenderConfig,
  CitypakProcessResult,
  DEFAULT_SENDER_CONFIG,
  parseReportData,
  generateCitypakRows,
  exportCitypakExcel,
  copyCitypakForEmail,
} from '../lib/citypakEngine';

interface CityPakCreatorViewProps {
  isDark: boolean;
  selectedCustomer: string;
  activeReportData?: any[][]; // Optional pre-loaded report data from Daraz Macro
  notify: (type: 'success' | 'error' | 'info', message: string) => void;
}

export const CityPakCreatorView: React.FC<CityPakCreatorViewProps> = ({
  isDark,
  selectedCustomer,
  activeReportData,
  notify,
}) => {
  // Report data state
  const [reportRows, setReportRows] = useState<any[][]>([]);
  const [reportFileName, setReportFileName] = useState<string>('');
  const [availablePicks, setAvailablePicks] = useState<{ pickNo: string; count: number }[]>([]);

  // Selected Pick No
  const [selectedPickNo, setSelectedPickNo] = useState<string>('');
  const [customPickInput, setCustomPickInput] = useState<string>('');

  // Sender Config
  const [senderConfig, setSenderConfig] = useState<CitypakSenderConfig>(() => {
    const saved = localStorage.getItem('efl_citypak_sender');
    if (saved) {
      try {
        return JSON.parse(saved);
      } catch {}
    }
    return DEFAULT_SENDER_CONFIG;
  });
  const [showConfigDrawer, setShowConfigDrawer] = useState(false);

  // Result state
  const [result, setResult] = useState<CitypakProcessResult | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [copySuccess, setCopySuccess] = useState(false);

  // Table filter & search
  const [searchTerm, setSearchTerm] = useState('');
  const [filterType, setFilterType] = useState<'all' | 'cod' | 'prepaid'>('all');

  // Auto-load if activeReportData passed from parent
  useEffect(() => {
    if (activeReportData && activeReportData.length > 1 && reportRows.length === 0) {
      const parsed = parseReportData(activeReportData);
      setReportRows(parsed.rawRows);
      setAvailablePicks(parsed.pickCounts);
      setReportFileName('Active Session Picklist Report');
      if (parsed.pickCounts.length > 0) {
        setSelectedPickNo(parsed.pickCounts[0].pickNo);
        setCustomPickInput(parsed.pickCounts[0].pickNo);
      }
    }
  }, [activeReportData]);

  // Handle Report File Upload
  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    try {
      const buffer = await file.arrayBuffer();
      const parsed = parseReportData(buffer);

      if (parsed.rawRows.length < 2) {
        notify('error', 'The uploaded file does not contain valid data rows.');
        return;
      }

      setReportRows(parsed.rawRows);
      setReportFileName(file.name);
      setAvailablePicks(parsed.pickCounts);

      // Auto-select first detected pick number if available
      if (parsed.pickCounts.length > 0) {
        setSelectedPickNo(parsed.pickCounts[0].pickNo);
        setCustomPickInput(parsed.pickCounts[0].pickNo);
      } else {
        setSelectedPickNo('');
      }

      notify(
        'success',
        `Loaded "${file.name}" with ${parsed.rawRows.length - 1} order rows across ${
          parsed.pickCounts.length
        } picklists.`
      );
    } catch (err: any) {
      notify('error', `Failed to parse file: ${err?.message || err}`);
    } finally {
      e.target.value = '';
    }
  };

  // Run CityPak Creator Process
  const handleGenerateManifest = (pickToUse?: string) => {
    const targetPick = pickToUse || selectedPickNo || customPickInput;

    if (reportRows.length < 2) {
      notify('error', 'Please upload a Report file or load picklist data first.');
      return;
    }

    setIsProcessing(true);
    setTimeout(() => {
      try {
        const res = generateCitypakRows(reportRows, targetPick, senderConfig);
        setResult(res);

        if (res.rows.length === 0) {
          notify(
            'info',
            `No orders found matching Pick No "${targetPick}". Check Pick No criteria.`
          );
        } else {
          notify(
            'success',
            `Generated CityPak manifest with ${res.rows.length} consignments (${res.summary.codOrdersCount} COD, ${res.summary.prepaidOrdersCount} Prepaid).`
          );
        }
      } catch (err: any) {
        notify('error', `Failed to generate manifest: ${err?.message || err}`);
      } finally {
        setIsProcessing(false);
      }
    }, 60);
  };

  // Export Excel
  const handleExportExcel = async () => {
    if (!result || result.rows.length === 0 || isExporting) return;
    setIsExporting(true);
    try {
      notify('info', 'Exporting CityPak upload file...');
      await exportCitypakExcel(result, selectedPickNo || customPickInput);
      notify('success', 'CityPak Excel sheet exported successfully!');
    } catch (err: any) {
      notify('error', `Export failed: ${err?.message || err}`);
    } finally {
      setIsExporting(false);
    }
  };

  // Copy Email Report
  const handleCopyEmail = async () => {
    if (!result || result.rows.length === 0) return;
    try {
      await copyCitypakForEmail(result);
      setCopySuccess(true);
      notify('success', 'Summary copied! Paste directly into Gmail, Outlook, or Excel.');
      setTimeout(() => setCopySuccess(false), 3000);
    } catch (err: any) {
      notify('error', `Failed to copy: ${err?.message || err}`);
    }
  };

  // Save Sender Config to LocalStorage
  const handleSaveSenderConfig = () => {
    localStorage.setItem('efl_citypak_sender', JSON.stringify(senderConfig));
    notify('success', 'Sender configuration saved.');
    setShowConfigDrawer(false);
  };

  const handleResetSenderConfig = () => {
    setSenderConfig(DEFAULT_SENDER_CONFIG);
    localStorage.removeItem('efl_citypak_sender');
    notify('info', 'Sender configuration reset to default Amante Peliyagoda hub.');
  };

  // Filtered rows for display
  const filteredRows = useMemo(() => {
    if (!result) return [];
    return result.rows.filter((row) => {
      const matchesSearch =
        !searchTerm ||
        row.orderNo.toLowerCase().includes(searchTerm.toLowerCase()) ||
        row.receiverName.toLowerCase().includes(searchTerm.toLowerCase()) ||
        row.receiverCity.toLowerCase().includes(searchTerm.toLowerCase()) ||
        row.receiverPhone.includes(searchTerm);

      const matchesFilter =
        filterType === 'all' ||
        (filterType === 'cod' && row.isCod === 'YES') ||
        (filterType === 'prepaid' && row.isCod === 'NO');

      return matchesSearch && matchesFilter;
    });
  }, [result, searchTerm, filterType]);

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
            <div className="p-3.5 rounded-2xl bg-gradient-to-tr from-amber-500 to-orange-600 text-white shadow-lg shadow-amber-500/20">
              <Truck className="w-8 h-8" />
            </div>
            <div>
              <div className="flex items-center gap-2.5 flex-wrap">
                <h1 className={`text-xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  CityPak Dispatch Creator
                </h1>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-amber-100 text-amber-800 border border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800">
                  {selectedCustomer} Hub
                </span>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-emerald-100 text-emerald-800 border border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800">
                  CityPak Courier Ready
                </span>
              </div>
              <p
                className={`text-xs mt-1 font-medium max-w-2xl leading-relaxed ${
                  isDark ? 'text-slate-400' : 'text-slate-500'
                }`}
              >
                Filters dispatch orders by Pick Number (`PK...*`), auto-computes Cash-on-Delivery (COD) vs Prepaid, and exports the official CityPak bulk consignment manifest.
              </p>
            </div>
          </div>

          {/* Master Action Buttons */}
          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={() => setShowConfigDrawer(!showConfigDrawer)}
              className={`flex items-center gap-2 px-3.5 py-2.5 rounded-xl border text-xs font-bold transition-all cursor-pointer ${
                isDark
                  ? 'border-slate-700 bg-slate-800 hover:bg-slate-700 text-slate-200'
                  : 'border-slate-300 bg-slate-100 hover:bg-slate-200 text-slate-700'
              }`}
            >
              <Settings2 className="w-4 h-4 text-amber-500" />
              Sender Config
              {showConfigDrawer ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
            </button>

            <button
              onClick={() => handleGenerateManifest()}
              disabled={isProcessing || isExporting || reportRows.length === 0}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-xl font-black text-xs text-white shadow-md transition-all ${
                isProcessing || isExporting || reportRows.length === 0
                  ? 'bg-slate-400 cursor-not-allowed opacity-60 pointer-events-none'
                  : 'bg-gradient-to-r from-amber-600 to-orange-600 hover:from-amber-500 hover:to-orange-500 active:scale-95 shadow-amber-500/25 cursor-pointer'
              }`}
            >
              {isProcessing ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin text-white" />
                  Generating...
                </>
              ) : (
                <>
                  <Layers className="w-4 h-4 fill-white" />
                  Generate CityPak Manifest
                </>
              )}
            </button>

            {result && result.rows.length > 0 && (
              <>
                <button
                  onClick={handleExportExcel}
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
          </div>
        </div>

        {/* =====================================================================
            COLLAPSIBLE SENDER CONFIG DRAWER
            ===================================================================== */}
        {showConfigDrawer && (
          <div
            className={`mt-5 p-5 border-2 rounded-2xl transition-all ${
              isDark
                ? 'bg-slate-950/60 border-slate-800 text-slate-200'
                : 'bg-amber-50/50 border-amber-200/80 text-slate-800'
            }`}
          >
            <div className="flex items-center justify-between mb-4">
              <span className="text-xs font-black uppercase tracking-wider text-amber-700 dark:text-amber-400 flex items-center gap-2">
                <Settings2 className="w-4 h-4" />
                CityPak Sender &amp; Shipment Default Parameters
              </span>
              <div className="flex items-center gap-2">
                <button
                  onClick={handleResetSenderConfig}
                  className="text-[11px] font-bold text-slate-500 hover:text-rose-500 cursor-pointer"
                >
                  Reset Defaults
                </button>
                <button
                  onClick={handleSaveSenderConfig}
                  className="px-3 py-1 bg-amber-600 hover:bg-amber-500 text-white text-[11px] font-bold rounded-lg cursor-pointer shadow-xs"
                >
                  Save Settings
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs font-medium">
              <div>
                <label className="block text-[11px] font-bold text-slate-500 mb-1">
                  Sender Company Name (Col C)
                </label>
                <input
                  type="text"
                  value={senderConfig.senderName}
                  onChange={(e) =>
                    setSenderConfig((prev) => ({ ...prev, senderName: e.target.value }))
                  }
                  className="w-full px-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-500 mb-1">
                  Sender Address (Col D)
                </label>
                <input
                  type="text"
                  value={senderConfig.senderAddress}
                  onChange={(e) =>
                    setSenderConfig((prev) => ({ ...prev, senderAddress: e.target.value }))
                  }
                  className="w-full px-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-500 mb-1">
                  Sender City / Hub (Col G)
                </label>
                <input
                  type="text"
                  value={senderConfig.senderCity}
                  onChange={(e) =>
                    setSenderConfig((prev) => ({ ...prev, senderCity: e.target.value }))
                  }
                  className="w-full px-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-500 mb-1">
                  Contact Person (Col H)
                </label>
                <input
                  type="text"
                  value={senderConfig.senderContact}
                  onChange={(e) =>
                    setSenderConfig((prev) => ({ ...prev, senderContact: e.target.value }))
                  }
                  className="w-full px-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-500 mb-1">
                  Sender Phone No (Col I)
                </label>
                <input
                  type="text"
                  value={senderConfig.senderPhone}
                  onChange={(e) =>
                    setSenderConfig((prev) => ({ ...prev, senderPhone: e.target.value }))
                  }
                  className="w-full px-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-500 mb-1">
                  Default Weight (Kg) (Col S)
                </label>
                <input
                  type="number"
                  step="0.1"
                  value={senderConfig.weight}
                  onChange={(e) =>
                    setSenderConfig((prev) => ({ ...prev, weight: parseFloat(e.target.value) || 1 }))
                  }
                  className="w-full px-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white"
                />
              </div>
            </div>
          </div>
        )}

        {/* =====================================================================
            INPUT SECTION: REPORT FILE & PICK NUMBER SELECTION
            ===================================================================== */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 mt-6">
          {/* File Upload Card (5 cols) */}
          <div
            className={`lg:col-span-5 border-2 rounded-2xl p-4 transition-all ${
              reportRows.length > 0
                ? isDark
                  ? 'bg-amber-950/20 border-amber-800/80'
                  : 'bg-amber-50/40 border-amber-300'
                : isDark
                ? 'bg-slate-900/50 border-slate-800'
                : 'bg-slate-50/70 border-slate-200'
            }`}
          >
            <div className="flex items-center justify-between mb-2">
              <span className="text-[11px] font-black uppercase tracking-wider text-amber-600 dark:text-amber-400 flex items-center gap-1.5">
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Dispatch Report Source (Report Sheet)
              </span>
              {reportRows.length > 0 && (
                <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300">
                  {reportRows.length - 1} rows
                </span>
              )}
            </div>

            <p className="text-[11px] text-slate-500 mb-3">
              Upload the consolidation or pick report containing Pick Number (Col A) and Orders.
            </p>

            <label className="flex items-center justify-center gap-2 px-3 py-2.5 rounded-xl border border-dashed border-amber-400 dark:border-amber-700 bg-white/60 dark:bg-slate-900/60 hover:bg-amber-50/80 text-xs font-bold text-amber-700 dark:text-amber-300 cursor-pointer transition-all">
              <UploadCloud className="w-4 h-4" />
              {reportRows.length > 0 ? 'Replace Report File' : 'Select Report Excel / CSV'}
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleFileUpload}
                className="hidden"
              />
            </label>

            {reportFileName && (
              <div className="mt-3 flex items-center justify-between text-[11px] py-1.5 px-2.5 rounded-lg bg-white/80 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 font-medium">
                <span className="truncate max-w-[260px]">{reportFileName}</span>
                <button
                  onClick={() => {
                    setReportRows([]);
                    setReportFileName('');
                    setAvailablePicks([]);
                    setResult(null);
                  }}
                  className="text-slate-400 hover:text-rose-500 cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            )}
          </div>

          {/* Pick Number Selection Card (7 cols) */}
          <div
            className={`lg:col-span-7 border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/50 border-slate-800'
                : 'bg-slate-50/70 border-slate-200'
            }`}
          >
            <div className="flex items-center justify-between mb-2">
              <span className="text-[11px] font-black uppercase tracking-wider text-slate-600 dark:text-slate-400 flex items-center gap-1.5">
                <Package className="w-3.5 h-3.5 text-amber-500" />
                Target Pick Number (Pick No : InputBox)
              </span>
              {selectedPickNo && (
                <span className="text-[10px] font-black px-2 py-0.5 rounded-full bg-amber-500 text-white">
                  Active: {selectedPickNo}
                </span>
              )}
            </div>

            {/* Custom Input Box matching VBA pickNo = InputBox("Pick No : ") */}
            <div className="flex items-center gap-2 mb-3">
              <div className="relative flex-1">
                <Search className="w-3.5 h-3.5 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                <input
                  type="text"
                  placeholder="e.g. 1637 or PK1637"
                  value={customPickInput}
                  onChange={(e) => {
                    setCustomPickInput(e.target.value);
                    setSelectedPickNo(e.target.value);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleGenerateManifest(customPickInput);
                  }}
                  className="w-full pl-8 pr-3 py-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-bold text-slate-900 dark:text-white uppercase focus:outline-none focus:ring-2 focus:ring-amber-500"
                />
              </div>
              <button
                onClick={() => handleGenerateManifest(customPickInput)}
                disabled={!customPickInput || reportRows.length === 0}
                className="px-4 py-2 bg-amber-600 hover:bg-amber-500 disabled:opacity-50 text-white text-xs font-black rounded-xl cursor-pointer shadow-sm transition-all"
              >
                Filter Pick
              </button>
            </div>

            {/* Auto-detected Pick Numbers from file */}
            {availablePicks.length > 0 && (
              <div>
                <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block mb-1.5">
                  Available Picklists in Report ({availablePicks.length}):
                </span>
                <div className="flex items-center gap-1.5 flex-wrap max-h-24 overflow-y-auto pr-1">
                  {availablePicks.map((p, idx) => {
                    const isSelected = selectedPickNo === p.pickNo;
                    return (
                      <button
                        key={idx}
                        onClick={() => {
                          setSelectedPickNo(p.pickNo);
                          setCustomPickInput(p.pickNo);
                          handleGenerateManifest(p.pickNo);
                        }}
                        className={`flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                          isSelected
                            ? 'bg-amber-500 text-white shadow-sm'
                            : isDark
                            ? 'bg-slate-800 hover:bg-slate-700 text-slate-300'
                            : 'bg-white hover:bg-slate-100 text-slate-700 border border-slate-200'
                        }`}
                      >
                        <span>{p.pickNo}</span>
                        <span
                          className={`text-[10px] px-1.5 py-0.2 rounded-full font-bold ${
                            isSelected
                              ? 'bg-amber-700 text-amber-100'
                              : 'bg-slate-200 dark:bg-slate-700 text-slate-600 dark:text-slate-300'
                          }`}
                        >
                          {p.count}
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* =====================================================================
          4 KPI SUMMARY CARDS
          ===================================================================== */}
      {result && (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          {/* Card 1: Total Consignments */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-slate-400">
              Total Consignments
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-slate-900 dark:text-white">
                {result.summary.totalOrders}
              </span>
              <span className="text-xs font-bold text-amber-600 dark:text-amber-400">
                Pick {result.summary.pickNo}
              </span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              Weight: {result.summary.totalWeight} Kg ({senderConfig.weight} Kg/pc)
            </p>
          </div>

          {/* Card 2: Cash On Delivery (COD) */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-emerald-600 dark:text-emerald-400">
              Cash on Delivery (COD)
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-emerald-600 dark:text-emerald-400">
                {result.summary.codOrdersCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Orders</span>
            </div>
            <p className="text-[11px] font-bold text-emerald-700 dark:text-emerald-300 mt-1">
              Rs. {result.summary.totalCodAmount.toLocaleString('en-US', { minimumFractionDigits: 2 })}
            </p>
          </div>

          {/* Card 3: Prepaid Orders */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-blue-600 dark:text-blue-400">
              Prepaid Orders
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-blue-600 dark:text-blue-400">
                {result.summary.prepaidOrdersCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Orders</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              Pre-settled online transactions
            </p>
          </div>

          {/* Card 4: Destination Cities */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-indigo-600 dark:text-indigo-400">
              Destination Towns / Cities
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-indigo-600 dark:text-indigo-400">
                {result.summary.citiesCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Cities</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1 truncate">
              {result.summary.topCities.map((c) => c.city).join(', ') || 'All Island'}
            </p>
          </div>
        </div>
      )}

      {/* =====================================================================
          CITYPAK CONSIGNMENT TABLE VIEW
          ===================================================================== */}
      {result && (
        <div
          className={`border-2 rounded-3xl overflow-hidden transition-all ${
            isDark
              ? 'bg-slate-900/80 border-slate-800'
              : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          {/* Table Header Filter & Search */}
          <div className="p-4 border-b border-slate-200 dark:border-slate-800 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="flex items-center gap-2">
              <span className="text-xs font-black uppercase tracking-wider text-slate-700 dark:text-slate-300">
                CityPak Consignment Manifest ({result.rows.length} Consignments)
              </span>
              <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 dark:bg-amber-950 dark:text-amber-300">
                Pick {result.summary.pickNo}
              </span>
            </div>

            <div className="flex items-center gap-2 flex-wrap">
              <div className="relative">
                <Search className="w-3.5 h-3.5 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                <input
                  type="text"
                  placeholder="Search Order / Name / City..."
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  className="pl-8 pr-3 py-1.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-medium focus:outline-none focus:ring-2 focus:ring-amber-500 w-52 text-slate-900 dark:text-white"
                />
              </div>

              <div className="flex items-center gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl">
                <button
                  onClick={() => setFilterType('all')}
                  className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                    filterType === 'all'
                      ? 'bg-white dark:bg-slate-700 shadow-xs text-slate-900 dark:text-white'
                      : 'text-slate-500'
                  }`}
                >
                  All ({result.rows.length})
                </button>
                <button
                  onClick={() => setFilterType('cod')}
                  className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                    filterType === 'cod'
                      ? 'bg-emerald-500 text-white shadow-xs'
                      : 'text-emerald-600 dark:text-emerald-400'
                  }`}
                >
                  COD ({result.summary.codOrdersCount})
                </button>
                <button
                  onClick={() => setFilterType('prepaid')}
                  className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                    filterType === 'prepaid'
                      ? 'bg-blue-600 text-white shadow-xs'
                      : 'text-blue-600 dark:text-blue-400'
                  }`}
                >
                  Prepaid ({result.summary.prepaidOrdersCount})
                </button>
              </div>
            </div>
          </div>

          {/* Table Content */}
          <div className="overflow-x-auto max-h-[600px] overflow-y-auto">
            <table className="w-full text-left text-xs border-collapse">
              <thead className="sticky top-0 bg-slate-100 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 z-10">
                <tr className="text-[11px] font-black text-slate-700 dark:text-slate-300">
                  <th className="p-3">#</th>
                  <th className="p-3">Waybill / Order No</th>
                  <th className="p-3">Receiver Name</th>
                  <th className="p-3">Destination City</th>
                  <th className="p-3">Receiver Address</th>
                  <th className="p-3">Phone</th>
                  <th className="p-3 text-center">COD?</th>
                  <th className="p-3 text-right">Collection Amount</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-medium">
                {filteredRows.map((row, idx) => {
                  const isCod = row.isCod === 'YES';

                  return (
                    <tr
                      key={idx}
                      className={`hover:bg-slate-50 dark:hover:bg-slate-800/40 transition-colors ${
                        isCod
                          ? 'bg-emerald-50/30 dark:bg-emerald-950/10'
                          : 'bg-white dark:bg-slate-900/20'
                      }`}
                    >
                      <td className="p-3 text-slate-400 text-[10px]">{row.rowIndex}</td>
                      <td className="p-3 font-mono font-bold text-slate-900 dark:text-white">
                        {row.orderNo}
                      </td>
                      <td className="p-3 font-medium text-slate-800 dark:text-slate-200">
                        {row.receiverName}
                      </td>
                      <td className="p-3 font-bold text-amber-700 dark:text-amber-400">
                        {row.receiverCity}
                      </td>
                      <td className="p-3 text-slate-600 dark:text-slate-400 max-w-xs truncate text-[11px]">
                        {row.receiverAddress}
                      </td>
                      <td className="p-3 font-mono text-[11px] text-slate-600 dark:text-slate-400">
                        {row.receiverPhone}
                      </td>
                      <td className="p-3 text-center">
                        <span
                          className={`inline-block px-2 py-0.5 rounded-full text-[10px] font-black ${
                            isCod
                              ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300'
                              : 'bg-blue-100 text-blue-800 dark:bg-blue-950 dark:text-blue-300'
                          }`}
                        >
                          {row.isCod}
                        </span>
                      </td>
                      <td className="p-3 text-right font-bold">
                        {isCod ? (
                          <span className="font-mono text-emerald-600 dark:text-emerald-400">
                            Rs. {row.codAmount.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                          </span>
                        ) : (
                          <span className="font-mono text-slate-400 dark:text-slate-500 font-normal">
                            Rs. 0.00
                          </span>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
