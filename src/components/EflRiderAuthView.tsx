import React, { useState, useMemo, useRef } from 'react';
import {
  Upload,
  Download,
  FileSpreadsheet,
  FileText,
  Calendar,
  FolderArchive,
  Search,
  CheckCircle2,
  AlertCircle,
  AlertTriangle,
  Eye,
  X,
  RotateCcw,
  SlidersHorizontal,
  Users,
  Building2,
  ShieldCheck,
  Sparkles,
  CheckSquare,
  Square,
  ChevronDown,
  ChevronUp,
  RefreshCw,
  FileDown,
} from 'lucide-react';
import {
  DateDisplayFormat,
  DEFAULT_LETTER_OPTIONS,
  LetterTemplateOptions,
  ParsedManpowerResult,
  RiderManpowerRecord,
  ZipLayoutMode,
  addOneMonthIsoDate,
  downloadManpowerSampleTemplate,
  downloadSingleRiderPdf,
  exportRiderAuthorizationsZip,
  formatAuthorizationDate,
  getTodayIsoDate,
  parseManpowerExcelFile,
} from '../lib/riderAuthEngine';

interface EflRiderAuthViewProps {
  isDark: boolean;
  selectedCustomer: string;
  notify: (type: 'success' | 'error' | 'info', text: string) => void;
}

export const EflRiderAuthView: React.FC<EflRiderAuthViewProps> = ({
  isDark,
  selectedCustomer,
  notify,
}) => {
  // --------------------------------------------------------------------------
  // State: Excel Upload & Parsed Manpower Data
  // --------------------------------------------------------------------------
  const [uploadedFile, setUploadedFile] = useState<File | null>(null);
  const [parsedResult, setParsedResult] = useState<ParsedManpowerResult | null>(null);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [isDragging, setIsDragging] = useState(false);
  const [isParsing, setIsParsing] = useState(false);

  // --------------------------------------------------------------------------
  // State: Date Range & Letter Configuration
  // --------------------------------------------------------------------------
  const [options, setOptions] = useState<LetterTemplateOptions>(() => ({
    ...DEFAULT_LETTER_OPTIONS,
  }));
  const [autoOneMonth, setAutoOneMonth] = useState<boolean>(true);
  const [showAdvancedSettings, setShowAdvancedSettings] = useState<boolean>(false);

  // --------------------------------------------------------------------------
  // State: Filtering, Preview & Export Progress
  // --------------------------------------------------------------------------
  const [searchQuery, setSearchQuery] = useState('');
  const [supplierFilter, setSupplierFilter] = useState<string>('ALL');
  const [previewRecord, setPreviewRecord] = useState<RiderManpowerRecord | null>(null);
  const [isExporting, setIsExporting] = useState(false);
  const [exportProgress, setExportProgress] = useState<{ current: number; total: number } | null>(
    null
  );

  const fileInputRef = useRef<HTMLInputElement>(null);

  // --------------------------------------------------------------------------
  // Derived Values
  // --------------------------------------------------------------------------
  const records = parsedResult?.records || [];

  const formattedValidFrom = useMemo(
    () => formatAuthorizationDate(options.validFrom, options.dateFormat),
    [options.validFrom, options.dateFormat]
  );

  const formattedValidTo = useMemo(
    () => formatAuthorizationDate(options.validTo, options.dateFormat),
    [options.validTo, options.dateFormat]
  );

  const isDateRangeValid = useMemo(() => {
    if (!options.validFrom || !options.validTo) return false;
    return options.validTo >= options.validFrom;
  }, [options.validFrom, options.validTo]);

  // Identify duplicate Full Names so operator knows they are disambiguated by NIC
  const duplicateNames = useMemo(() => {
    const counts = new Map<string, number>();
    for (const r of records) {
      const key = r.fullName.trim().toUpperCase();
      if (key) counts.set(key, (counts.get(key) || 0) + 1);
    }
    const dups = new Set<string>();
    counts.forEach((cnt, key) => {
      if (cnt > 1) dups.add(key);
    });
    return dups;
  }, [records]);

  const filteredRecords = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return records.filter((rec) => {
      if (supplierFilter !== 'ALL' && rec.supplier !== supplierFilter) {
        return false;
      }
      if (!q) return true;
      return (
        rec.fullName.toLowerCase().includes(q) ||
        rec.designation.toLowerCase().includes(q) ||
        rec.employeeNic.toLowerCase().includes(q) ||
        rec.supplier.toLowerCase().includes(q)
      );
    });
  }, [records, searchQuery, supplierFilter]);

  const selectedRecords = useMemo(
    () => records.filter((r) => selectedIds.has(r.id)),
    [records, selectedIds]
  );

  const allFilteredSelected =
    filteredRecords.length > 0 && filteredRecords.every((r) => selectedIds.has(r.id));

  // --------------------------------------------------------------------------
  // Handlers: Date Range
  // --------------------------------------------------------------------------
  const handleFromDateChange = (newFrom: string) => {
    setOptions((prev) => ({
      ...prev,
      validFrom: newFrom,
      validTo: autoOneMonth && newFrom ? addOneMonthIsoDate(newFrom) : prev.validTo,
    }));
  };

  const applyPresetRange = (preset: 'today' | 'this-month' | 'next-month') => {
    const now = new Date();
    if (preset === 'today') {
      const from = getTodayIsoDate();
      setOptions((prev) => ({
        ...prev,
        validFrom: from,
        validTo: addOneMonthIsoDate(from),
      }));
      return;
    }

    const year = now.getFullYear();
    const monthIndex = preset === 'this-month' ? now.getMonth() : now.getMonth() + 1;
    const start = new Date(year, monthIndex, 1);
    const end = new Date(year, monthIndex + 1, 0);

    const toIso = (d: Date) =>
      `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(
        d.getDate()
      ).padStart(2, '0')}`;

    setOptions((prev) => ({
      ...prev,
      validFrom: toIso(start),
      validTo: toIso(end),
    }));
  };

  // --------------------------------------------------------------------------
  // Handlers: Excel Upload & Sheet Switching
  // --------------------------------------------------------------------------
  const processFile = async (file: File, sheetName?: string) => {
    setIsParsing(true);
    try {
      const result = await parseManpowerExcelFile(file, sheetName);
      setUploadedFile(file);
      setParsedResult(result);
      setSupplierFilter('ALL');
      setSearchQuery('');

      // Auto-select all valid records by default
      const validIds = new Set(
        result.records.filter((r) => r.isValid).map((r) => r.id)
      );
      // If none marked valid (e.g., unusual data), select all rows so user can inspect
      setSelectedIds(
        validIds.size > 0 ? validIds : new Set(result.records.map((r) => r.id))
      );

      notify(
        'success',
        `Loaded ${result.records.length.toLocaleString()} manpower records from "${file.name}" (${result.suppliers.length} suppliers).`
      );
    } catch (err: any) {
      notify('error', `Failed to read Excel file: ${err?.message || err}`);
    } finally {
      setIsParsing(false);
    }
  };

  const handleFileInputChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    await processFile(file);
    e.target.value = '';
  };

  const handleDrop = async (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (!file) return;
    await processFile(file);
  };

  const handleSheetChange = async (sheetName: string) => {
    if (!uploadedFile) return;
    await processFile(uploadedFile, sheetName);
  };

  const handleReset = () => {
    setUploadedFile(null);
    setParsedResult(null);
    setSelectedIds(new Set());
    setSearchQuery('');
    setSupplierFilter('ALL');
    setPreviewRecord(null);
    setExportProgress(null);
    notify('info', 'Workspace cleared. Upload a new Manpower Excel sheet to begin.');
  };

  // --------------------------------------------------------------------------
  // Handlers: Selection & Exports
  // --------------------------------------------------------------------------
  const toggleRowSelection = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleAllFiltered = () => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        filteredRecords.forEach((r) => next.delete(r.id));
      } else {
        filteredRecords.forEach((r) => next.add(r.id));
      }
      return next;
    });
  };

  const handleDownloadSingle = (record: RiderManpowerRecord) => {
    if (!isDateRangeValid) {
      notify('error', 'Please select a valid From and To date range first.');
      return;
    }
    try {
      downloadSingleRiderPdf(record, options);
      notify('success', `Downloaded PDF letter for ${record.fullName || 'User'}.`);
    } catch (err: any) {
      notify('error', `Failed to generate PDF: ${err?.message || err}`);
    }
  };

  const handleExportZip = async () => {
    if (!isDateRangeValid) {
      notify('error', 'Please choose a valid From and To date range before generating the ZIP.');
      return;
    }
    if (selectedRecords.length === 0) {
      notify('error', 'Select at least one employee from the table to generate PDFs.');
      return;
    }

    setIsExporting(true);
    setExportProgress({ current: 0, total: selectedRecords.length });

    try {
      const res = await exportRiderAuthorizationsZip(
        selectedRecords,
        options,
        (current, total) => setExportProgress({ current, total })
      );
      notify(
        'success',
        `Generated ${res.totalGenerated.toLocaleString()} user-wise PDF letters inside "${res.zipFilename}"!`
      );
    } catch (err: any) {
      notify('error', `ZIP generation failed: ${err?.message || err}`);
    } finally {
      setIsExporting(false);
      setExportProgress(null);
    }
  };

  // --------------------------------------------------------------------------
  // Theme Utility Classes
  // --------------------------------------------------------------------------
  const cardCls = isDark
    ? 'bg-slate-900/75 border-slate-800 text-slate-100'
    : 'bg-white border-slate-200/90 text-slate-900 shadow-sm';

  const subCardCls = isDark
    ? 'bg-slate-950/70 border-slate-800'
    : 'bg-slate-50 border-slate-200';

  const inputCls = isDark
    ? 'bg-slate-950 border-slate-700 text-white focus:border-orange-500'
    : 'bg-white border-slate-300 text-slate-900 focus:border-orange-500';

  const mutedTextCls = isDark ? 'text-slate-400' : 'text-slate-500';

  // --------------------------------------------------------------------------
  // Render
  // --------------------------------------------------------------------------
  return (
    <div className="space-y-5">
      {/* ====================================================================
          HERO HEADER BANNER
          ==================================================================== */}
      <div
        className={`rounded-3xl border-2 p-5 sm:p-6 transition-colors ${
          isDark
            ? 'bg-gradient-to-br from-slate-900 via-[#0E1830] to-slate-900 border-slate-800'
            : 'bg-gradient-to-br from-white via-orange-50/40 to-white border-slate-200 shadow-sm'
        }`}
      >
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="flex items-start gap-4">
            <div className="w-12 h-12 rounded-2xl bg-gradient-to-tr from-orange-500 via-amber-500 to-rose-500 text-white flex items-center justify-center shadow-lg shadow-orange-500/25 shrink-0">
              <ShieldCheck className="w-6 h-6" />
            </div>
            <div>
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-[10px] font-black uppercase tracking-widest px-2.5 py-0.5 rounded-full bg-orange-500/15 text-orange-500 border border-orange-500/30">
                  {selectedCustomer}
                </span>
                <span className="text-[10px] font-black uppercase tracking-widest px-2.5 py-0.5 rounded-full bg-emerald-500/15 text-emerald-500 border border-emerald-500/30">
                  User-Wise PDF & ZIP Generator
                </span>
              </div>
              <h2
                className={`text-lg sm:text-xl font-black tracking-tight mt-1 ${
                  isDark ? 'text-white' : 'text-slate-900'
                }`}
              >
                Temporary Authorization for Rider (Manpower)
              </h2>
              <p className={`text-xs mt-1 font-medium ${mutedTextCls}`}>
                Upload your monthly Manpower Excel sheet, choose the validity date range, and
                generate individual A4 PDF authorization letters bundled into one ZIP archive.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            <button
              type="button"
              onClick={() => {
                downloadManpowerSampleTemplate();
                notify('info', 'Downloaded sample Manpower Excel template.');
              }}
              className={`flex items-center gap-2 px-3.5 py-2 rounded-xl border-2 text-xs font-extrabold transition cursor-pointer active:scale-95 ${
                isDark
                  ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-200'
                  : 'bg-white hover:bg-slate-50 border-slate-300 text-slate-800 shadow-xs'
              }`}
            >
              <FileDown className="w-4 h-4 text-emerald-500" />
              <span>Sample Excel</span>
            </button>

            {uploadedFile && (
              <button
                type="button"
                onClick={handleReset}
                className={`flex items-center gap-2 px-3.5 py-2 rounded-xl border-2 text-xs font-extrabold transition cursor-pointer active:scale-95 ${
                  isDark
                    ? 'bg-slate-800 hover:bg-rose-500/20 border-slate-700 hover:border-rose-500/40 text-slate-300 hover:text-rose-300'
                    : 'bg-white hover:bg-rose-50 border-slate-300 hover:border-rose-300 text-slate-700 hover:text-rose-700'
                }`}
              >
                <RotateCcw className="w-4 h-4" />
                <span>Reset</span>
              </button>
            )}
          </div>
        </div>
      </div>

      {/* ====================================================================
          STEP 1 & STEP 2: DATE RANGE + EXCEL UPLOAD GRID
          ==================================================================== */}
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-5">
        {/* STEP 1: MONTHLY VALIDITY DATE RANGE */}
        <div className={`xl:col-span-7 rounded-3xl border-2 p-5 space-y-4 ${cardCls}`}>
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2.5">
              <div className="w-8 h-8 rounded-xl bg-orange-500/15 border border-orange-500/30 text-orange-500 flex items-center justify-center font-black text-xs">
                1
              </div>
              <div>
                <h3 className="text-sm font-black tracking-tight flex items-center gap-2">
                  <Calendar className="w-4 h-4 text-orange-500" />
                  Monthly Validity Date Range
                </h3>
                <p className={`text-[11px] font-medium ${mutedTextCls}`}>
                  Set the 1-month authorization period printed on every generated PDF letter
                </p>
              </div>
            </div>

            {/* Quick Presets */}
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => applyPresetRange('today')}
                className={`px-2.5 py-1 rounded-lg border text-[10px] font-black transition cursor-pointer ${
                  isDark
                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                    : 'bg-slate-100 hover:bg-slate-200 border-slate-300 text-slate-700'
                }`}
              >
                Today + 1M
              </button>
              <button
                type="button"
                onClick={() => applyPresetRange('this-month')}
                className={`px-2.5 py-1 rounded-lg border text-[10px] font-black transition cursor-pointer ${
                  isDark
                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                    : 'bg-slate-100 hover:bg-slate-200 border-slate-300 text-slate-700'
                }`}
              >
                This Month
              </button>
              <button
                type="button"
                onClick={() => applyPresetRange('next-month')}
                className={`px-2.5 py-1 rounded-lg border text-[10px] font-black transition cursor-pointer ${
                  isDark
                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-300'
                    : 'bg-slate-100 hover:bg-slate-200 border-slate-300 text-slate-700'
                }`}
              >
                Next Month
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3.5">
            {/* Valid From */}
            <div>
              <label
                className={`block text-[10px] font-black uppercase tracking-wider mb-1.5 ${mutedTextCls}`}
              >
                Valid From Date *
              </label>
              <input
                type="date"
                value={options.validFrom}
                onChange={(e) => handleFromDateChange(e.target.value)}
                className={`w-full px-3.5 py-2.5 rounded-xl border-2 text-xs font-bold focus:outline-none transition ${inputCls}`}
              />
            </div>

            {/* Valid To */}
            <div>
              <div className="flex items-center justify-between mb-1.5">
                <label
                  className={`block text-[10px] font-black uppercase tracking-wider ${mutedTextCls}`}
                >
                  Valid To Date *
                </label>
                <label className="inline-flex items-center gap-1 text-[10px] font-bold text-orange-500 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={autoOneMonth}
                    onChange={(e) => {
                      const checked = e.target.checked;
                      setAutoOneMonth(checked);
                      if (checked && options.validFrom) {
                        setOptions((prev) => ({
                          ...prev,
                          validTo: addOneMonthIsoDate(prev.validFrom),
                        }));
                      }
                    }}
                    className="accent-orange-500 rounded"
                  />
                  Auto +1M
                </label>
              </div>
              <input
                type="date"
                value={options.validTo}
                onChange={(e) =>
                  setOptions((prev) => ({ ...prev, validTo: e.target.value }))
                }
                className={`w-full px-3.5 py-2.5 rounded-xl border-2 text-xs font-bold focus:outline-none transition ${inputCls}`}
              />
            </div>

            {/* Date Format */}
            <div>
              <label
                className={`block text-[10px] font-black uppercase tracking-wider mb-1.5 ${mutedTextCls}`}
              >
                PDF Date Format
              </label>
              <select
                value={options.dateFormat}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    dateFormat: e.target.value as DateDisplayFormat,
                  }))
                }
                className={`w-full px-3 py-2.5 rounded-xl border-2 text-xs font-bold focus:outline-none cursor-pointer transition ${inputCls}`}
              >
                <option value="bracket_mdy">[MM/DD/YYYY] (Default)</option>
                <option value="plain_mdy">MM/DD/YYYY</option>
                <option value="bracket_dmy">[DD/MM/YYYY]</option>
                <option value="plain_dmy">DD/MM/YYYY</option>
              </select>
            </div>
          </div>

          {/* Live Validity Line Preview / Error */}
          {!isDateRangeValid ? (
            <div className="p-3 rounded-2xl bg-rose-500/10 border-2 border-rose-500/30 text-rose-500 text-xs font-bold flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>
                Invalid date range: "Valid To Date" must be on or after "Valid From Date".
              </span>
            </div>
          ) : (
            <div className={`p-3.5 rounded-2xl border-2 text-xs leading-relaxed ${subCardCls}`}>
              <div className="flex items-center justify-between gap-2 mb-1">
                <span className="text-[10px] font-black uppercase tracking-wider text-emerald-500 flex items-center gap-1.5">
                  <Sparkles className="w-3.5 h-3.5" />
                  Live PDF Validity Line Preview
                </span>
              </div>
              <p className={`font-medium ${isDark ? 'text-slate-200' : 'text-slate-800'}`}>
                • <strong>Validity:</strong> This authorization letter is valid only for one month,
                from <span className="font-black text-orange-500">{formattedValidFrom}</span> to{' '}
                <span className="font-black text-orange-500">{formattedValidTo}</span>.
              </p>
            </div>
          )}

          {/* ZIP Structure & Collapsible Signatory Options */}
          <div className="pt-1 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 border-t border-slate-700/20">
            <div className="flex flex-wrap items-center gap-2">
              <span className={`text-[10px] font-black uppercase tracking-wider ${mutedTextCls}`}>
                ZIP Structure:
              </span>
              {(
                [
                  { id: 'flat', label: 'Flat User PDFs' },
                  { id: 'by-supplier', label: 'By Supplier Folders' },
                  { id: 'user-folders', label: 'Per-User Folders' },
                ] as { id: ZipLayoutMode; label: string }[]
              ).map((mode) => (
                <button
                  key={mode.id}
                  type="button"
                  onClick={() => setOptions((prev) => ({ ...prev, zipLayout: mode.id }))}
                  className={`px-2.5 py-1 rounded-lg border text-[11px] font-bold transition cursor-pointer ${
                    options.zipLayout === mode.id
                      ? 'bg-orange-500 text-white border-orange-500 shadow-xs'
                      : isDark
                      ? 'bg-slate-800/80 border-slate-700 text-slate-300 hover:bg-slate-800'
                      : 'bg-slate-100 border-slate-300 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  {mode.label}
                </button>
              ))}
            </div>

            <button
              type="button"
              onClick={() => setShowAdvancedSettings((prev) => !prev)}
              className={`inline-flex items-center gap-1.5 text-xs font-extrabold transition cursor-pointer ${
                isDark ? 'text-slate-300 hover:text-orange-400' : 'text-slate-600 hover:text-orange-600'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" />
              <span>Signatory & Letter Text</span>
              {showAdvancedSettings ? (
                <ChevronUp className="w-3.5 h-3.5" />
              ) : (
                <ChevronDown className="w-3.5 h-3.5" />
              )}
            </button>
          </div>

          {showAdvancedSettings && (
            <div className={`p-4 rounded-2xl border-2 grid grid-cols-1 sm:grid-cols-2 gap-3 ${subCardCls}`}>
              <div className="sm:col-span-2">
                <label className={`block text-[10px] font-black uppercase mb-1 ${mutedTextCls}`}>
                  Letter Title
                </label>
                <input
                  type="text"
                  value={options.title}
                  onChange={(e) => setOptions((prev) => ({ ...prev, title: e.target.value }))}
                  className={`w-full px-3 py-2 rounded-xl border-2 text-xs font-medium focus:outline-none ${inputCls}`}
                />
              </div>
              <div>
                <label className={`block text-[10px] font-black uppercase mb-1 ${mutedTextCls}`}>
                  Signatory Name
                </label>
                <input
                  type="text"
                  value={options.signatoryName}
                  onChange={(e) =>
                    setOptions((prev) => ({ ...prev, signatoryName: e.target.value }))
                  }
                  className={`w-full px-3 py-2 rounded-xl border-2 text-xs font-medium focus:outline-none ${inputCls}`}
                />
              </div>
              <div>
                <label className={`block text-[10px] font-black uppercase mb-1 ${mutedTextCls}`}>
                  Signatory Designation
                </label>
                <input
                  type="text"
                  value={options.signatoryTitle}
                  onChange={(e) =>
                    setOptions((prev) => ({ ...prev, signatoryTitle: e.target.value }))
                  }
                  className={`w-full px-3 py-2 rounded-xl border-2 text-xs font-medium focus:outline-none ${inputCls}`}
                />
              </div>
              <div className="sm:col-span-2">
                <label className={`block text-[10px] font-black uppercase mb-1 ${mutedTextCls}`}>
                  Company Name
                </label>
                <input
                  type="text"
                  value={options.companyName}
                  onChange={(e) =>
                    setOptions((prev) => ({ ...prev, companyName: e.target.value }))
                  }
                  className={`w-full px-3 py-2 rounded-xl border-2 text-xs font-medium focus:outline-none ${inputCls}`}
                />
              </div>
            </div>
          )}
        </div>

        {/* STEP 2: UPLOAD MANPOWER EXCEL */}
        <div className={`xl:col-span-5 rounded-3xl border-2 p-5 flex flex-col justify-between gap-4 ${cardCls}`}>
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-xl bg-emerald-500/15 border border-emerald-500/30 text-emerald-500 flex items-center justify-center font-black text-xs">
              2
            </div>
            <div>
              <h3 className="text-sm font-black tracking-tight flex items-center gap-2">
                <FileSpreadsheet className="w-4 h-4 text-emerald-500" />
                Upload Manpower Excel Sheet
              </h3>
              <p className={`text-[11px] font-medium ${mutedTextCls}`}>
                Columns: FULLL NAME(MP), DESIGNATION, EMPLOYEE NIC, SUPPLIER
              </p>
            </div>
          </div>

          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleFileInputChange}
            className="hidden"
          />

          <div
            onClick={() => fileInputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            className={`flex-1 min-h-[168px] rounded-2xl border-2 border-dashed p-5 flex flex-col items-center justify-center text-center cursor-pointer transition-all ${
              isDragging
                ? 'border-orange-500 bg-orange-500/10 scale-[1.01]'
                : uploadedFile
                ? isDark
                  ? 'border-emerald-500/50 bg-emerald-500/5 hover:bg-emerald-500/10'
                  : 'border-emerald-400 bg-emerald-50/60 hover:bg-emerald-50'
                : isDark
                ? 'border-slate-700 bg-slate-950/60 hover:border-orange-500/60 hover:bg-slate-900'
                : 'border-slate-300 bg-slate-50 hover:border-orange-400 hover:bg-orange-50/40'
            }`}
          >
            {isParsing ? (
              <div className="flex flex-col items-center gap-2">
                <RefreshCw className="w-8 h-8 text-orange-500 animate-spin" />
                <span className="text-xs font-black">Reading Excel workbook...</span>
              </div>
            ) : uploadedFile && parsedResult ? (
              <div className="space-y-2 w-full">
                <div className="w-11 h-11 rounded-2xl bg-emerald-500/15 border border-emerald-500/30 text-emerald-500 flex items-center justify-center mx-auto">
                  <CheckCircle2 className="w-6 h-6" />
                </div>
                <div className="text-xs font-black truncate max-w-full px-2">
                  {uploadedFile.name}
                </div>
                <div className={`text-[11px] font-semibold ${mutedTextCls}`}>
                  {records.length.toLocaleString()} users parsed • Click or drop a new file to
                  replace
                </div>

                {/* Detected Column Mapping Pills */}
                <div className="flex flex-wrap items-center justify-center gap-1.5 pt-1">
                  {[
                    parsedResult.detectedColumns.fullName,
                    parsedResult.detectedColumns.designation,
                    parsedResult.detectedColumns.employeeNic,
                    parsedResult.detectedColumns.supplier,
                  ].map((col, idx) => (
                    <span
                      key={idx}
                      className={`text-[9px] font-mono font-bold px-2 py-0.5 rounded-full border ${
                        isDark
                          ? 'bg-slate-900 border-slate-700 text-emerald-400'
                          : 'bg-white border-emerald-300 text-emerald-700'
                      }`}
                    >
                      {col}
                    </span>
                  ))}
                </div>
              </div>
            ) : (
              <div className="space-y-2">
                <div className="w-12 h-12 rounded-2xl bg-orange-500/10 border border-orange-500/30 text-orange-500 flex items-center justify-center mx-auto">
                  <Upload className="w-6 h-6" />
                </div>
                <div className="text-xs font-black">
                  Drop Manpower Excel file here or click to browse
                </div>
                <div className={`text-[11px] font-medium ${mutedTextCls}`}>
                  Supports .xlsx, .xls, and .csv files (auto-detects headers & NIC formatting)
                </div>
              </div>
            )}
          </div>

          {/* Multi-sheet selector if Excel has > 1 sheet */}
          {parsedResult && parsedResult.sheetNames.length > 1 && (
            <div className="flex items-center justify-between gap-3">
              <label className={`text-[11px] font-black uppercase ${mutedTextCls}`}>
                Active Sheet:
              </label>
              <select
                value={parsedResult.activeSheet}
                onChange={(e) => handleSheetChange(e.target.value)}
                className={`flex-1 px-3 py-1.5 rounded-xl border-2 text-xs font-bold focus:outline-none cursor-pointer ${inputCls}`}
              >
                {parsedResult.sheetNames.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>
          )}
        </div>
      </div>

      {/* ====================================================================
          STEP 3: KPI SUMMARY + PRIMARY ZIP EXPORT BAR + EMPLOYEE TABLE
          ==================================================================== */}
      {parsedResult && (
        <div className="space-y-4">
          {/* KPI Strip + Primary ZIP Button */}
          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-5 gap-3.5">
            <div className={`rounded-2xl border-2 p-4 flex items-center gap-3 ${cardCls}`}>
              <div className="w-10 h-10 rounded-xl bg-blue-500/15 text-blue-500 flex items-center justify-center shrink-0">
                <Users className="w-5 h-5" />
              </div>
              <div>
                <div className={`text-[10px] font-black uppercase tracking-wider ${mutedTextCls}`}>
                  Total Users
                </div>
                <div className="text-xl font-black leading-tight">
                  {records.length.toLocaleString()}
                </div>
              </div>
            </div>

            <div className={`rounded-2xl border-2 p-4 flex items-center gap-3 ${cardCls}`}>
              <div className="w-10 h-10 rounded-xl bg-emerald-500/15 text-emerald-500 flex items-center justify-center shrink-0">
                <FileText className="w-5 h-5" />
              </div>
              <div>
                <div className={`text-[10px] font-black uppercase tracking-wider ${mutedTextCls}`}>
                  PDFs Selected
                </div>
                <div className="text-xl font-black leading-tight text-emerald-500">
                  {selectedRecords.length.toLocaleString()}
                </div>
              </div>
            </div>

            <div className={`rounded-2xl border-2 p-4 flex items-center gap-3 ${cardCls}`}>
              <div className="w-10 h-10 rounded-xl bg-purple-500/15 text-purple-500 flex items-center justify-center shrink-0">
                <Building2 className="w-5 h-5" />
              </div>
              <div>
                <div className={`text-[10px] font-black uppercase tracking-wider ${mutedTextCls}`}>
                  Suppliers
                </div>
                <div className="text-xl font-black leading-tight">
                  {parsedResult.suppliers.length}
                </div>
              </div>
            </div>

            {/* Primary Generate ZIP CTA spanning 2 columns on XL */}
            <div className="sm:col-span-2 flex items-stretch">
              <button
                type="button"
                disabled={isExporting || selectedRecords.length === 0 || !isDateRangeValid}
                onClick={handleExportZip}
                className={`w-full rounded-2xl px-5 py-4 flex items-center justify-center gap-3 font-black text-sm transition-all shadow-lg cursor-pointer active:scale-[0.99] disabled:opacity-50 disabled:cursor-not-allowed ${
                  isExporting
                    ? 'bg-amber-600 text-white shadow-amber-500/20'
                    : 'bg-gradient-to-r from-orange-500 via-amber-500 to-orange-600 hover:from-orange-600 hover:to-amber-500 text-slate-950 shadow-orange-500/30 border border-orange-400/40'
                }`}
              >
                {isExporting ? (
                  <>
                    <RefreshCw className="w-5 h-5 animate-spin" />
                    <span>
                      Generating PDFs ({exportProgress?.current || 0} /{' '}
                      {exportProgress?.total || selectedRecords.length})...
                    </span>
                  </>
                ) : (
                  <>
                    <FolderArchive className="w-5 h-5" />
                    <span>
                      Generate & Download User-Wise ZIP ({selectedRecords.length}{' '}
                      {selectedRecords.length === 1 ? 'PDF' : 'PDFs'})
                    </span>
                    <Download className="w-4 h-4" />
                  </>
                )}
              </button>
            </div>
          </div>

          {/* Employee Table Card */}
          <div className={`rounded-3xl border-2 overflow-hidden ${cardCls}`}>
            {/* Table Toolbar */}
            <div
              className={`p-4 border-b-2 flex flex-col md:flex-row md:items-center justify-between gap-3 ${
                isDark ? 'border-slate-800 bg-slate-950/50' : 'border-slate-200 bg-slate-50/70'
              }`}
            >
              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  onClick={toggleAllFiltered}
                  className={`inline-flex items-center gap-2 px-3 py-2 rounded-xl border-2 text-xs font-black transition cursor-pointer ${
                    isDark
                      ? 'bg-slate-900 hover:bg-slate-800 border-slate-700 text-slate-200'
                      : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-800'
                  }`}
                >
                  {allFilteredSelected ? (
                    <CheckSquare className="w-4 h-4 text-orange-500" />
                  ) : (
                    <Square className="w-4 h-4 text-slate-400" />
                  )}
                  <span>
                    {allFilteredSelected ? 'Deselect Shown' : 'Select All Shown'} (
                    {filteredRecords.length})
                  </span>
                </button>

                {duplicateNames.size > 0 && (
                  <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl bg-amber-500/15 border border-amber-500/30 text-amber-500 text-[11px] font-bold">
                    <AlertTriangle className="w-3.5 h-3.5" />
                    Duplicate names detected — NIC appended to filenames so no PDF is overwritten
                  </span>
                )}
              </div>

              <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2.5">
                {/* Supplier Filter */}
                <select
                  value={supplierFilter}
                  onChange={(e) => setSupplierFilter(e.target.value)}
                  className={`px-3 py-2 rounded-xl border-2 text-xs font-bold focus:outline-none cursor-pointer ${inputCls}`}
                >
                  <option value="ALL">All Suppliers ({parsedResult.suppliers.length})</option>
                  {parsedResult.suppliers.map((sup) => (
                    <option key={sup} value={sup}>
                      {sup}
                    </option>
                  ))}
                </select>

                {/* Search Input */}
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    placeholder="Search name, NIC, supplier..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className={`w-full sm:w-64 pl-9 pr-3 py-2 rounded-xl border-2 text-xs font-medium focus:outline-none ${inputCls}`}
                  />
                </div>
              </div>
            </div>

            {/* Data Table */}
            <div className="overflow-x-auto max-h-[520px] overflow-y-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead
                  className={`sticky top-0 z-10 text-[10px] font-black uppercase tracking-wider border-b-2 ${
                    isDark
                      ? 'bg-slate-950 border-slate-800 text-slate-400'
                      : 'bg-slate-100 border-slate-200 text-slate-600'
                  }`}
                >
                  <tr>
                    <th className="py-3 px-4 w-10">Pick</th>
                    <th className="py-3 px-3 w-12">#</th>
                    <th className="py-3 px-4">Full Name (MP)</th>
                    <th className="py-3 px-4">Designation</th>
                    <th className="py-3 px-4">Employee NIC</th>
                    <th className="py-3 px-4">Supplier</th>
                    <th className="py-3 px-4 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody
                  className={`divide-y ${isDark ? 'divide-slate-800/80' : 'divide-slate-200/80'}`}
                >
                  {filteredRecords.length === 0 ? (
                    <tr>
                      <td colSpan={7} className={`py-10 text-center font-bold ${mutedTextCls}`}>
                        No manpower records match your current search/filter.
                      </td>
                    </tr>
                  ) : (
                    filteredRecords.map((rec, idx) => {
                      const isChecked = selectedIds.has(rec.id);
                      const isDupName = duplicateNames.has(rec.fullName.trim().toUpperCase());
                      return (
                        <tr
                          key={rec.id}
                          className={`transition-colors ${
                            isChecked
                              ? isDark
                                ? 'bg-orange-500/5 hover:bg-orange-500/10'
                                : 'bg-orange-50/40 hover:bg-orange-50/80'
                              : isDark
                              ? 'hover:bg-slate-800/50'
                              : 'hover:bg-slate-50'
                          }`}
                        >
                          <td className="py-3 px-4">
                            <button
                              type="button"
                              onClick={() => toggleRowSelection(rec.id)}
                              className="cursor-pointer flex items-center justify-center"
                              title={isChecked ? 'Exclude from ZIP' : 'Include in ZIP'}
                            >
                              {isChecked ? (
                                <CheckSquare className="w-4 h-4 text-orange-500" />
                              ) : (
                                <Square className="w-4 h-4 text-slate-400" />
                              )}
                            </button>
                          </td>
                          <td className={`py-3 px-3 font-mono font-bold ${mutedTextCls}`}>
                            {idx + 1}
                          </td>
                          <td className="py-3 px-4 font-extrabold">
                            <div className="flex flex-wrap items-center gap-1.5">
                              <span>{rec.fullName || '—'}</span>
                              {isDupName && (
                                <span className="text-[9px] font-black uppercase px-1.5 py-0.5 rounded bg-amber-500/15 text-amber-500 border border-amber-500/30">
                                  Same Name
                                </span>
                              )}
                              {!rec.isValid && (
                                <span className="text-[9px] font-black uppercase px-1.5 py-0.5 rounded bg-rose-500/15 text-rose-500 border border-rose-500/30">
                                  {rec.validationIssue}
                                </span>
                              )}
                            </div>
                          </td>
                          <td className="py-3 px-4 font-semibold">{rec.designation || '—'}</td>
                          <td className="py-3 px-4 font-mono font-bold">
                            {rec.employeeNic || '—'}
                          </td>
                          <td className="py-3 px-4">
                            <span
                              className={`inline-flex px-2.5 py-0.5 rounded-full text-[10px] font-black uppercase tracking-wider border ${
                                isDark
                                  ? 'bg-indigo-500/15 text-indigo-300 border-indigo-500/30'
                                  : 'bg-indigo-50 text-indigo-700 border-indigo-200'
                              }`}
                            >
                              {rec.supplier || 'UNASSIGNED'}
                            </span>
                          </td>
                          <td className="py-3 px-4">
                            <div className="flex items-center justify-end gap-2">
                              <button
                                type="button"
                                onClick={() => setPreviewRecord(rec)}
                                className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border text-[11px] font-bold transition cursor-pointer ${
                                  isDark
                                    ? 'bg-slate-800 hover:bg-slate-700 border-slate-700 text-slate-200'
                                    : 'bg-white hover:bg-slate-100 border-slate-300 text-slate-700'
                                }`}
                                title="Preview PDF Letter"
                              >
                                <Eye className="w-3.5 h-3.5 text-orange-500" />
                                <span>Preview</span>
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDownloadSingle(rec)}
                                disabled={!isDateRangeValid}
                                className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border text-[11px] font-bold transition cursor-pointer disabled:opacity-40 ${
                                  isDark
                                    ? 'bg-emerald-500/15 hover:bg-emerald-500/25 border-emerald-500/30 text-emerald-300'
                                    : 'bg-emerald-50 hover:bg-emerald-100 border-emerald-300 text-emerald-800'
                                }`}
                                title="Download Single PDF"
                              >
                                <Download className="w-3.5 h-3.5" />
                                <span>PDF</span>
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* ====================================================================
          LIVE LETTER PREVIEW MODAL (EXACT OFFICIAL FORMAT)
          ==================================================================== */}
      {previewRecord && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-sm flex items-center justify-center p-4"
          onClick={() => setPreviewRecord(null)}
        >
          <div
            className={`w-full max-w-3xl rounded-3xl border-2 shadow-2xl overflow-hidden flex flex-col max-h-[90vh] ${
              isDark ? 'bg-slate-900 border-slate-700' : 'bg-white border-slate-200'
            }`}
            onClick={(e) => e.stopPropagation()}
          >
            {/* Modal Header */}
            <div
              className={`px-6 py-4 border-b-2 flex items-center justify-between gap-3 ${
                isDark ? 'border-slate-800 bg-slate-950' : 'border-slate-200 bg-slate-50'
              }`}
            >
              <div className="flex items-center gap-2.5">
                <FileText className="w-5 h-5 text-orange-500" />
                <div>
                  <h3 className="text-sm font-black">PDF Letter Preview</h3>
                  <p className={`text-[11px] font-medium ${mutedTextCls}`}>
                    {previewRecord.fullName} • {previewRecord.employeeNic}
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleDownloadSingle(previewRecord)}
                  disabled={!isDateRangeValid}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-orange-500 hover:bg-orange-600 text-white text-xs font-black transition cursor-pointer active:scale-95 disabled:opacity-50"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Download This PDF</span>
                </button>
                <button
                  type="button"
                  onClick={() => setPreviewRecord(null)}
                  className={`p-2 rounded-xl border transition cursor-pointer ${
                    isDark
                      ? 'border-slate-700 bg-slate-800 hover:bg-slate-700 text-slate-300'
                      : 'border-slate-300 bg-white hover:bg-slate-100 text-slate-700'
                  }`}
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            {/* Simulated A4 White Paper Preview */}
            <div className="p-6 overflow-y-auto bg-slate-200/70 dark:bg-slate-950/90 flex justify-center">
              <div
                className="w-full max-w-[680px] bg-white text-[#141414] rounded-md shadow-xl border border-slate-300 p-10 sm:p-12 space-y-5"
                style={{ fontFamily: 'Helvetica, Arial, sans-serif' }}
              >
                <h1 className="text-[18px] font-bold leading-snug text-[#111111]">
                  {options.title}
                </h1>

                <p className="text-[13.5px] pt-2">Dear Sir/Madam,</p>

                <p className="text-[13.5px] leading-relaxed">
                  This is to certify that the following person is currently working with{' '}
                  {options.companyName} and is authorized to pass through the security checkpoint
                  for official duties:
                </p>

                <ul className="pl-5 space-y-2.5 text-[13.5px] leading-relaxed list-none">
                  <li>
                    <span className="font-bold">• Full Name:</span> {previewRecord.fullName}
                  </li>
                  <li>
                    <span className="font-bold">• Designation:</span> {previewRecord.designation}
                  </li>
                  <li>
                    <span className="font-bold">• Employee NIC:</span> {previewRecord.employeeNic}
                  </li>
                  <li>
                    <span className="font-bold">• Supplier:</span> {previewRecord.supplier}
                  </li>
                  <li>
                    <span className="font-bold">• Validity:</span> This authorization letter is
                    valid only for one month, from {formattedValidFrom} to {formattedValidTo}.
                  </li>
                </ul>

                <p className="text-[13.5px] leading-relaxed pt-1">
                  After the expiry date, this letter will no longer be valid, and fresh
                  authorization will be required.
                </p>

                <p className="text-[13.5px]">Thank you for your cooperation.</p>

                <div className="pt-6 space-y-3 text-[13.5px]">
                  <p>Yours sincerely,</p>
                  <p className="font-bold">{options.signatoryName}</p>
                  <p>{options.signatoryTitle}</p>
                  <p>{options.companyName}</p>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
