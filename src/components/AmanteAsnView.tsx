import React, { useState, useMemo, useRef, useEffect } from 'react';
import { AsnEmailModal } from './AsnEmailModal';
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
  Boxes,
  Truck,
  Hash,
  Database,
  ArrowRight,
  Sparkles,
  RotateCcw,
  Code,
  X,
  Mail,
} from 'lucide-react';
import {
  AsnConfig,
  PlLineItem,
  AsnProcessResult,
  RawItemRecord,
  ASN_MASTER_HEADERS,
  ASN_DETAIL_HEADERS,
  PO_MASTER_HEADERS,
  PO_DETAILS_HEADERS,
  SKU_MASTER_HEADERS,
  SKU_UOM_HEADERS,
  ADV_PL_HEADERS,
  getDefaultHuIdPrefix,
  cleanOrderNumber,
  parseExcelTo2D,
  parseItemsMasterReport,
  executeAsnPipeline,
  exportAsnDetailsWorkbook,
  exportInboundOrdersWorkbook,
  exportItemMasterWorkbook,
  exportAdvPackingListWorkbook,
  exportMailShareAsnWorkbook,
  exportCompleteAsnZip,
  copyAsnEmailTable,
} from '../lib/amanteAsnEngine';
import {
  fetchAsnHuSequence,
  saveAsnHuSequence,
  resetAsnHuSequence,
  ASN_HUID_SEQUENCE_SQL,
} from '../lib/supabase';

interface AmanteAsnViewProps {
  isDark: boolean;
  selectedCustomer: string;
  notify: (type: 'success' | 'error' | 'info', message: string) => void;
  masterSkuRows?: string[][];
  skuUpdatedAt?: string | null;
  skuSource?: 'supabase' | 'cloud' | 'local' | 'empty' | 'none';
  onRefreshSku?: () => Promise<void>;
  onUploadSku?: (file: File) => Promise<void>;
}

type TabType =
  | 'asn_details'
  | 'inbound_orders'
  | 'item_master'
  | 'adv_pl'
  | 'cleaned_items';

export const AmanteAsnView: React.FC<AmanteAsnViewProps> = ({
  isDark,
  selectedCustomer,
  notify,
  masterSkuRows = [],
  skuUpdatedAt,
  skuSource = 'empty',
  onRefreshSku,
  onUploadSku,
}) => {
  // --------------------------------------------------------------------------
  // Configuration State
  // --------------------------------------------------------------------------
  const [config, setConfig] = useState<AsnConfig>({
    invoiceNumber: 'EMRTN31226',
    startingCtnNumber: 1,
    huIdPrefix: getDefaultHuIdPrefix(),
    clientCode: 'AMANTE',
    whId: 'NUGE',
    inventoryType: 'FG',
    classId: 'NGCLAMANTE',
  });

  // --------------------------------------------------------------------------
  // Persistent HU ID Sequence State (Cloud DB & Local Storage)
  // --------------------------------------------------------------------------
  const [huSeqInfo, setHuSeqInfo] = useState<{
    lastCartonNo: number;
    lastHuid: string;
    isNewDay: boolean;
    source: 'supabase' | 'local';
    loading: boolean;
  }>({
    lastCartonNo: 0,
    lastHuid: '',
    isNewDay: true,
    source: 'local',
    loading: true,
  });

  const [showSqlModal, setShowSqlModal] = useState<boolean>(false);
  const [sqlCopied, setSqlCopied] = useState<boolean>(false);

  // Load persistent daily sequence from Supabase / Local DB
  useEffect(() => {
    let isMounted = true;
    (async () => {
      try {
        const seq = await fetchAsnHuSequence(config.clientCode, config.whId);
        if (isMounted) {
          setConfig(prev => ({
            ...prev,
            startingCtnNumber: seq.nextStartingCarton,
            huIdPrefix: seq.prefix,
          }));
          setHuSeqInfo({
            lastCartonNo: seq.lastCartonNo,
            lastHuid: seq.lastHuid,
            isNewDay: seq.isNewDay,
            source: seq.source,
            loading: false,
          });
        }
      } catch (err) {
        console.warn('Error loading ASN sequence:', err);
        if (isMounted) {
          setHuSeqInfo(prev => ({ ...prev, loading: false }));
        }
      }
    })();
    return () => {
      isMounted = false;
    };
  }, [config.clientCode, config.whId]);

  // --------------------------------------------------------------------------
  // File & Raw Data States
  // --------------------------------------------------------------------------
  const [plFile, setPlFile] = useState<File | null>(null);
  const [plRawRows, setPlRawRows] = useState<any[][]>([]);
  const [plDetectedType, setPlDetectedType] = useState<'BULK' | 'ADV' | 'UNKNOWN'>('UNKNOWN');

  const [itemsFile, setItemsFile] = useState<File | null>(null);
  const [itemsRecords, setItemsRecords] = useState<RawItemRecord[]>([]);

  const [customSkuFile, setCustomSkuFile] = useState<File | null>(null);
  const [customSkuRows, setCustomSkuRows] = useState<any[][]>([]);

  // Processing & Exporting State
  const [isProcessing, setIsProcessing] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [showAsnEmailModal, setShowAsnEmailModal] = useState<boolean>(false);
  const [processedResult, setProcessedResult] = useState<AsnProcessResult | null>(null);

  // Active Tab & Filters
  const [activeTab, setActiveTab] = useState<TabType>('asn_details');
  const [subTab, setSubTab] = useState<'master' | 'detail' | 'mail_detail'>('detail');
  const [itemMasterSubTab, setItemMasterSubTab] = useState<'sku_master' | 'sku_uom'>('sku_master');
  const [searchQuery, setSearchQuery] = useState<string>('');

  // Pagination
  const [page, setPage] = useState<number>(1);
  const pageSize = 30;

  // Copy status
  const [isCopied, setIsCopied] = useState<boolean>(false);

  // File Input Refs
  const plInputRef = useRef<HTMLInputElement>(null);
  const itemsInputRef = useRef<HTMLInputElement>(null);
  const skuInputRef = useRef<HTMLInputElement>(null);

  // Active Master SKU rows (custom uploaded or synced from cloud)
  const activeMasterSku = useMemo(() => {
    if (customSkuRows.length > 1) return customSkuRows;
    if (masterSkuRows.length > 1) return masterSkuRows;
    return [];
  }, [customSkuRows, masterSkuRows]);

  // --------------------------------------------------------------------------
  // File Handlers
  // --------------------------------------------------------------------------

  // 1. Customer Packing List (Bulk or ADV)
  const handlePlUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    setPlFile(file);

    try {
      const rows = await parseExcelTo2D(file);
      setPlRawRows(rows);

      // Inspect format
      const headerStr = rows.slice(0, 15).map(r => r.join(' ')).join(' ').toUpperCase();
      let type: 'BULK' | 'ADV' | 'UNKNOWN' = 'UNKNOWN';
      if (headerStr.includes('FROM') && (headerStr.includes('TO') || headerStr.includes('SIZE'))) {
        type = 'BULK';
      } else if (headerStr.includes('CTN NO') || headerStr.includes('GTIN') || headerStr.includes('PART NO')) {
        type = 'ADV';
      } else {
        type = 'BULK';
      }
      setPlDetectedType(type);

      // Robust Auto-detect of Invoice Number (Never confuse with Order No / PO No)
      let detectedInvoice = '';

      // 1. Column header search (e.g. INVOICE, INVOICE NO, INV)
      for (let r = 0; r < Math.min(rows.length, 5); r++) {
        const row = rows[r] || [];
        const invColIdx = row.findIndex((c: any) => {
          const s = String(c || '').trim().toLowerCase();
          return s === 'invoice' || s === 'invoice no' || s === 'invoice_no' || s === 'inv' || s === 'inv no';
        });
        if (invColIdx !== -1) {
          for (let dr = r + 1; dr < Math.min(rows.length, r + 25); dr++) {
            const val = String(rows[dr]?.[invColIdx] || '').trim();
            if (val && val.length >= 3 && val.toUpperCase() !== 'TOTAL') {
              detectedInvoice = val.toUpperCase();
              break;
            }
          }
          if (detectedInvoice) break;
        }
      }

      // 2. File name search (e.g. AMANTE-VAT-01144 or VAT-01144)
      if (!detectedInvoice) {
        const fnMatch = file.name.match(/(?:VAT|EMRTN|INV|INVOICE)[-_]?([0-9A-Z]+)/i);
        if (fnMatch) {
          detectedInvoice = fnMatch[0].toUpperCase();
        }
      }

      // 3. Fallback: Cell match across first rows
      if (!detectedInvoice) {
        for (let r = 0; r < Math.min(rows.length, 10); r++) {
          for (let c = 0; c < (rows[r] || []).length; c++) {
            const cellVal = String(rows[r][c] || '').trim();
            const m = cellVal.match(/^(?:INV(?:OICE)?[:\s\-#]*)([A-Z0-9\-_]{3,})$/i);
            if (m && m[1] && m[1].toUpperCase() !== 'NO' && m[1].toUpperCase() !== 'NUMBER') {
              detectedInvoice = m[1].toUpperCase();
              break;
            }
          }
          if (detectedInvoice) break;
        }
      }

      if (detectedInvoice) {
        const cleanInv = cleanOrderNumber(detectedInvoice, 'AMANTE');
        setConfig(prev => ({ ...prev, invoiceNumber: cleanInv }));
      }

      notify('success', `Loaded Packing List "${file.name}" with ${rows.length.toLocaleString()} rows (${type} format).`);
    } catch (err: any) {
      notify('error', `Failed reading Packing List: ${err.message}`);
    }
  };

  // 2. Items Master Report (Items.xlsx with AMANTE-<gtin> in Col C)
  const handleItemsUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    setItemsFile(file);

    try {
      const rows = await parseExcelTo2D(file);
      const records = parseItemsMasterReport(rows);
      setItemsRecords(records);

      if (records.length === 0) {
        notify('error', 'No valid items found in Items.xlsx. Ensure Column C contains Item Numbers.');
      } else {
        notify('success', `Loaded Items Master "${file.name}" with ${records.length.toLocaleString()} clean GTIN records.`);
      }
    } catch (err: any) {
      notify('error', `Failed reading Items file: ${err.message}`);
    }
  };

  // 3. Custom Master SKU Upload (Optional)
  const handleCustomSkuUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    setCustomSkuFile(file);

    try {
      const rows = await parseExcelTo2D(file);
      setCustomSkuRows(rows);
      notify('success', `Loaded Custom Master SKU with ${(rows.length - 1).toLocaleString()} records.`);
    } catch (err: any) {
      notify('error', `Failed reading Master SKU file: ${err.message}`);
    }
  };

  // --------------------------------------------------------------------------
  // RUN PIPELINE
  // --------------------------------------------------------------------------
  const handleRunPipeline = () => {
    if (plRawRows.length < 2) {
      notify('error', 'Please upload a Customer Packing List file first.');
      return;
    }
    if (itemsRecords.length === 0) {
      notify('error', 'Please upload Items.xlsx (Items Master Report) with AMANTE-<gtin> codes.');
      return;
    }

    setIsProcessing(true);

    // Give DOM time to update spinner state
    setTimeout(async () => {
      try {
        const result = executeAsnPipeline(plRawRows, activeMasterSku, itemsRecords, config);
        setProcessedResult(result);
        setPage(1);

        // Compute highest carton number generated and last HU ID
        const startCtn = result.sequence?.startingCarton || config.startingCtnNumber || 1;
        const maxCtn =
          result.sequence?.lastCartonNo ||
          (result.kpis.totalCartons > 0 ? startCtn + result.kpis.totalCartons - 1 : startCtn);
        const lastHu =
          result.sequence?.lastHuId ||
          (result.advPlRows && result.advPlRows.length > 0 ? result.advPlRows[result.advPlRows.length - 1]?.huId : '') ||
          `${config.huIdPrefix}-${String(maxCtn).padStart(2, '0')}`;
        const nextCtn = result.sequence?.nextStartingCarton || (maxCtn > 0 ? maxCtn + 1 : 1);

        if (maxCtn > 0) {
          // Persist to Supabase and Local Storage for next batch
          await saveAsnHuSequence(config.clientCode, config.whId, maxCtn, lastHu, config.huIdPrefix);

          setHuSeqInfo({
            lastCartonNo: maxCtn,
            lastHuid: lastHu,
            isNewDay: false,
            source: 'supabase',
            loading: false,
          });

          // Prepare next starting carton for subsequent run on the same day
          setConfig(prev => ({
            ...prev,
            startingCtnNumber: nextCtn,
          }));

          notify(
            'success',
            `ASN Pipeline complete! Generated Cartons #${startCtn} to #${maxCtn}. Next batch will auto-start at Carton #${nextCtn} (${config.huIdPrefix}-${String(nextCtn).padStart(2, '0')}).`
          );
        } else {
          notify(
            'success',
            `ASN Pipeline complete! Generated ${result.kpis.totalCartons.toLocaleString()} Cartons, ${result.kpis.totalPieces.toLocaleString()} Pcs.`
          );
        }
      } catch (err: any) {
        console.error('Pipeline execution error:', err);
        notify('error', `Processing Error: ${err.message || err}`);
      } finally {
        setIsProcessing(false);
      }
    }, 60);
  };

  // Reset Sequence to 01
  const handleResetSequence = async () => {
    if (window.confirm('Reset carton sequence back to #01 for today? Next ASN will start at 01.')) {
      await resetAsnHuSequence(config.clientCode, config.whId);
      setConfig(prev => ({ ...prev, startingCtnNumber: 1 }));
      setHuSeqInfo({
        lastCartonNo: 0,
        lastHuid: '',
        isNewDay: true,
        source: 'supabase',
        loading: false,
      });
      notify('info', 'Carton sequence has been reset to #01.');
    }
  };

  // Reset All
  const handleResetAll = () => {
    if (window.confirm('Are you sure you want to reset all files and generated ASN results?')) {
      setPlFile(null);
      setPlRawRows([]);
      setPlDetectedType('UNKNOWN');
      setItemsFile(null);
      setItemsRecords([]);
      setCustomSkuFile(null);
      setCustomSkuRows([]);
      setProcessedResult(null);
      setPage(1);
      setSearchQuery('');
      if (plInputRef.current) plInputRef.current.value = '';
      if (itemsInputRef.current) itemsInputRef.current.value = '';
      if (skuInputRef.current) skuInputRef.current.value = '';
      notify('info', 'AMANTE ASN workspace has been reset.');
    }
  };

  // --------------------------------------------------------------------------
  // Export Actions
  // --------------------------------------------------------------------------
  const triggerDownload = (blob: Blob, filename: string) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleExportZip = async () => {
    if (!processedResult) return;
    setIsExporting(true);
    try {
      const zipBlob = await exportCompleteAsnZip(processedResult);
      triggerDownload(zipBlob, `AMANTE_ASN_PACKAGE_${processedResult.invoiceNumber}_${processedResult.timestamp}.zip`);
      notify('success', 'Complete ASN & Inbound Middleware Package downloaded successfully!');
    } catch (err: any) {
      notify('error', `Export ZIP failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportAsnDetails = async () => {
    if (!processedResult) return;
    setIsExporting(true);
    try {
      const blob = await exportAsnDetailsWorkbook(processedResult);
      triggerDownload(blob, `ASN Details_${processedResult.timestamp}.xlsx`);
      notify('success', 'ASN Details workbook exported successfully.');
    } catch (err: any) {
      notify('error', `Export ASN Details failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportInboundOrders = async () => {
    if (!processedResult) return;
    setIsExporting(true);
    try {
      const blob = await exportInboundOrdersWorkbook(processedResult);
      triggerDownload(blob, `Inbound Orders_${processedResult.timestamp}.xlsx`);
      notify('success', 'Inbound Orders workbook exported successfully.');
    } catch (err: any) {
      notify('error', `Export Inbound Orders failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportItemMaster = async () => {
    if (!processedResult) return;
    if (processedResult.skuMasterRows.length <= 1) {
      notify('info', 'All SKUs in this Packing List already exist in Items.xlsx. No new Item Master file needs to be exported.');
      return;
    }
    setIsExporting(true);
    try {
      const blob = await exportItemMasterWorkbook(processedResult);
      triggerDownload(blob, `Item Master_${processedResult.timestamp}.xlsx`);
      notify('success', `Item Master (${processedResult.skuMasterRows.length - 1} new SKUs) exported successfully.`);
    } catch (err: any) {
      notify('error', `Export Item Master failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportAdvPl = async () => {
    if (!processedResult) return;
    setIsExporting(true);
    try {
      const blob = await exportAdvPackingListWorkbook(processedResult);
      triggerDownload(blob, `BULK TO ADV PL CONVERTER_${processedResult.invoiceNumber}.xlsx`);
      notify('success', 'Converted ADV Packing List exported successfully.');
    } catch (err: any) {
      notify('error', `Export ADV PL failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportMailShare = async () => {
    if (!processedResult) return;
    setIsExporting(true);
    try {
      const blob = await exportMailShareAsnWorkbook(processedResult);
      triggerDownload(blob, `ASN_DETAIL_${processedResult.invoiceNumber}.xlsx`);
      notify('success', 'Mail Share ASN Detail exported successfully.');
    } catch (err: any) {
      notify('error', `Export Mail Share failed: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleCopyEmail = async () => {
    if (!processedResult) return;
    try {
      await copyAsnEmailTable(processedResult);
      setIsCopied(true);
      notify('success', 'Email summary table copied to clipboard! Paste directly into Outlook or Gmail.');
      setTimeout(() => setIsCopied(false), 3000);
    } catch (err: any) {
      notify('error', `Copy failed: ${err.message}`);
    }
  };

  // --------------------------------------------------------------------------
  // Table Data Filtering & Pagination
  // --------------------------------------------------------------------------
  const filteredData = useMemo(() => {
    if (!processedResult) return [];
    const q = searchQuery.toLowerCase().trim();

    if (activeTab === 'asn_details') {
      const rows =
        subTab === 'master'
          ? processedResult.asnMasterRows
          : subTab === 'mail_detail'
          ? processedResult.asnMailDetailRows || processedResult.asnDetailRows
          : processedResult.asnDetailRows;
      if (!q) return rows;
      return rows.filter((r, idx) => {
        if (idx === 0) return true; // keep header
        return r.some(c => String(c ?? '').toLowerCase().includes(q));
      });
    }

    if (activeTab === 'inbound_orders') {
      const rows = subTab === 'master' ? processedResult.poMasterRows : processedResult.poDetailRows;
      if (!q) return rows;
      return rows.filter((r, idx) => {
        if (idx === 0) return true;
        return r.some(c => String(c ?? '').toLowerCase().includes(q));
      });
    }

    if (activeTab === 'item_master') {
      const rows = itemMasterSubTab === 'sku_master' ? processedResult.skuMasterRows : processedResult.skuUomRows;
      if (!q) return rows;
      return rows.filter((r, idx) => {
        if (idx === 0) return true;
        return r.some(c => String(c ?? '').toLowerCase().includes(q));
      });
    }

    if (activeTab === 'adv_pl') {
      const items = processedResult.advPlRows;
      if (!q) return items;
      return items.filter(
        item =>
          item.poNo.toLowerCase().includes(q) ||
          item.partNo.toLowerCase().includes(q) ||
          item.gtin.toLowerCase().includes(q) ||
          item.huId.toLowerCase().includes(q) ||
          item.description.toLowerCase().includes(q) ||
          String(item.ctnNo).includes(q)
      );
    }

    if (activeTab === 'cleaned_items') {
      if (!q) return itemsRecords;
      return itemsRecords.filter(
        it =>
          it.cleanGtin.toLowerCase().includes(q) ||
          it.rawItemNumber.toLowerCase().includes(q) ||
          it.description.toLowerCase().includes(q)
      );
    }

    return [];
  }, [processedResult, activeTab, subTab, itemMasterSubTab, searchQuery, itemsRecords]);

  // Paginated Rows
  const totalCount = useMemo(() => {
    if (activeTab === 'adv_pl') return (filteredData as PlLineItem[]).length;
    if (activeTab === 'cleaned_items') return (filteredData as RawItemRecord[]).length;
    return Math.max(0, (filteredData as any[][]).length - 1);
  }, [filteredData, activeTab]);

  const totalPages = Math.max(1, Math.ceil(totalCount / pageSize));

  const pagedRows = useMemo(() => {
    if (activeTab === 'adv_pl') {
      const start = (page - 1) * pageSize;
      return (filteredData as PlLineItem[]).slice(start, start + pageSize);
    }
    if (activeTab === 'cleaned_items') {
      const start = (page - 1) * pageSize;
      return (filteredData as RawItemRecord[]).slice(start, start + pageSize);
    }
    // 2D Array
    const arr = filteredData as any[][];
    if (arr.length <= 1) return [];
    const header = arr[0];
    const dataRows = arr.slice(1);
    const start = (page - 1) * pageSize;
    return [header, ...dataRows.slice(start, start + pageSize)];
  }, [filteredData, activeTab, page, pageSize]);

  return (
    <div className="space-y-6">
      {/* -------------------------------------------------------------------- */}
      {/* Header Banner & Metadata */}
      {/* -------------------------------------------------------------------- */}
      <div
        className={`p-6 rounded-3xl border ${
          isDark
            ? 'bg-gradient-to-r from-slate-900 via-indigo-950/40 to-slate-900 border-indigo-900/40 shadow-xl'
            : 'bg-gradient-to-r from-white via-indigo-50/50 to-white border-indigo-100 shadow-sm'
        }`}
      >
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-start gap-4">
            <div className="w-12 h-12 rounded-2xl bg-indigo-600/10 border border-indigo-500/30 flex items-center justify-center text-indigo-500 shrink-0 shadow-inner">
              <Boxes className="w-6 h-6" />
            </div>
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-indigo-500/10 text-indigo-400 border border-indigo-500/20">
                  {selectedCustomer}
                </span>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-emerald-500/10 text-emerald-400 border border-emerald-500/20">
                  Inbound & ASN Management
                </span>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-blue-500/10 text-blue-400 border border-blue-500/20">
                  63/67-Col Item Master
                </span>
              </div>
              <h1 className={`text-2xl font-black tracking-tight mt-1 ${isDark ? 'text-white' : 'text-slate-900'}`}>
                AMANTE ASN & Inbound Generator
              </h1>
              <p className={`text-xs mt-1 max-w-3xl leading-relaxed ${isDark ? 'text-slate-400' : 'text-slate-600'}`}>
                Consolidates Bulk & ADV Packing Lists, strips <code className="text-indigo-400 font-mono">AMANTE-</code> prefixes and scientific GTINs, assigns sequential Cartons & HU IDs, generates complete Middleware Upload files (ASN Details, Inbound Orders, 63-col SKU Master & 67-col SKU UOM), and produces converted PLs & Email tables.
              </p>
            </div>
          </div>

          {/* Quick Action Badges */}
          <div className="flex items-center gap-2 self-start lg:self-center">
            {processedResult && (
              <button
                onClick={handleCopyEmail}
                className="flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs font-bold bg-indigo-600 hover:bg-indigo-500 text-white transition-all shadow-md shadow-indigo-600/20"
              >
                {isCopied ? <Check className="w-4 h-4 text-emerald-300" /> : <Copy className="w-4 h-4" />}
                <span>{isCopied ? 'Copied HTML!' : 'Copy Email Table'}</span>
              </button>
            )}
            <button
              onClick={handleResetAll}
              className={`p-2 rounded-xl border text-xs font-semibold transition-all ${
                isDark
                  ? 'border-slate-800 text-slate-400 hover:text-rose-400 hover:border-rose-900/40 hover:bg-rose-950/20'
                  : 'border-slate-200 text-slate-500 hover:text-rose-600 hover:border-rose-200 hover:bg-rose-50'
              }`}
              title="Reset All Workspaces"
            >
              <Trash2 className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* KPI Cards (When Processed) */}
        {processedResult && (
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 mt-6 pt-6 border-t border-indigo-500/10">
            <div className={`p-3 rounded-2xl border ${isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Total Pieces</span>
              <span className="text-xl font-black text-indigo-400 mt-1 block">
                {processedResult.kpis.totalPieces.toLocaleString()}
              </span>
            </div>
            <div className={`p-3 rounded-2xl border ${isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Total Cartons</span>
              <span className="text-xl font-black text-emerald-400 mt-1 block">
                {processedResult.kpis.totalCartons.toLocaleString()}
              </span>
            </div>
            <div className={`p-3 rounded-2xl border ${isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Total CBM</span>
              <span className="text-xl font-black text-cyan-400 mt-1 block">
                {processedResult.kpis.totalCbm.toFixed(3)}
              </span>
            </div>
            <div className={`p-3 rounded-2xl border ${isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Unique Styles</span>
              <span className="text-xl font-black text-amber-400 mt-1 block">
                {processedResult.kpis.uniqueStyles.toLocaleString()}
              </span>
            </div>
            <div className={`p-3 rounded-2xl border ${isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">Unique SKUs</span>
              <span className="text-xl font-black text-purple-400 mt-1 block">
                {processedResult.kpis.uniqueSkus.toLocaleString()}
              </span>
            </div>
            <div className={`p-3 rounded-2xl border ${isDark ? 'bg-slate-900/60 border-slate-800' : 'bg-white border-slate-200'}`}>
              <span className="text-[11px] font-bold text-slate-400 uppercase tracking-wider block">New SKUs (Item Master)</span>
              <span className={`text-xl font-black mt-1 block ${processedResult.kpis.newItemMasterCount > 0 ? 'text-pink-400' : 'text-emerald-400'}`}>
                {processedResult.kpis.newItemMasterCount.toLocaleString()}
              </span>
            </div>
          </div>
        )}
      </div>

      {/* -------------------------------------------------------------------- */}
      {/* Parameters & Configuration Bar */}
      {/* -------------------------------------------------------------------- */}
      <div
        className={`p-5 rounded-3xl border ${
          isDark ? 'bg-slate-900/70 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
        }`}
      >
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-4">
          <div className="flex items-center gap-2">
            <Sparkles className="w-4 h-4 text-indigo-400" />
            <h2 className={`text-xs font-black tracking-wider uppercase ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
              Generation Parameters & Daily Sequence Settings
            </h2>
          </div>

          {/* Sequence Tracker Status & Controls */}
          <div className="flex flex-wrap items-center gap-2">
            {huSeqInfo.loading ? (
              <span className="text-[11px] px-2.5 py-1 rounded-xl bg-slate-800 text-slate-400 border border-slate-700 animate-pulse">
                Checking Sequence...
              </span>
            ) : (
              <div
                className={`flex items-center gap-1.5 px-3 py-1 rounded-xl text-xs border font-medium ${
                  isDark
                    ? 'bg-slate-950 border-slate-800 text-slate-300'
                    : 'bg-slate-100 border-slate-200 text-slate-700'
                }`}
              >
                <span className="w-2 h-2 rounded-full bg-emerald-400 animate-pulse" />
                {huSeqInfo.lastCartonNo > 0 ? (
                  <span>
                    Last: <strong className="text-emerald-400">#{huSeqInfo.lastCartonNo}</strong>{' '}
                    <span className="font-mono text-[11px] text-slate-400">({huSeqInfo.lastHuid || `${config.huIdPrefix}-${String(huSeqInfo.lastCartonNo).padStart(2, '0')}`})</span>
                    {' '}➔ Next: <strong className="text-indigo-400">#{config.startingCtnNumber}</strong>
                  </span>
                ) : (
                  <span>
                    New Day: Starts at <strong className="text-indigo-400">#{config.startingCtnNumber}</strong>{' '}
                    <span className="font-mono text-[11px] text-slate-400">({config.huIdPrefix}-01)</span>
                  </span>
                )}
                <span
                  className={`ml-1 text-[10px] px-1.5 py-0.5 rounded-md font-mono ${
                    huSeqInfo.source === 'supabase'
                      ? 'bg-emerald-500/10 text-emerald-400 border border-emerald-500/20'
                      : 'bg-blue-500/10 text-blue-400 border border-blue-500/20'
                  }`}
                  title={huSeqInfo.source === 'supabase' ? 'Synced with Supabase Cloud DB' : 'Stored in browser LocalStorage'}
                >
                  {huSeqInfo.source === 'supabase' ? 'Cloud Synced' : 'Local'}
                </span>
              </div>
            )}

            <button
              onClick={handleResetSequence}
              title="Reset daily sequence back to carton #01"
              className={`flex items-center gap-1 px-2.5 py-1 rounded-xl text-xs font-bold border transition-colors ${
                isDark
                  ? 'border-slate-800 hover:border-amber-500/40 hover:bg-amber-950/20 text-slate-400 hover:text-amber-300'
                  : 'border-slate-200 hover:border-amber-300 hover:bg-amber-50 text-slate-600 hover:text-amber-700'
              }`}
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Reset #01
            </button>

            <button
              onClick={() => setShowSqlModal(true)}
              title="View & copy Supabase SQL query"
              className={`flex items-center gap-1 px-2.5 py-1 rounded-xl text-xs font-bold border transition-colors ${
                isDark
                  ? 'border-slate-800 hover:border-indigo-500/40 hover:bg-indigo-950/20 text-indigo-400 hover:text-indigo-300'
                  : 'border-slate-200 hover:border-indigo-300 hover:bg-indigo-50 text-indigo-600 hover:text-indigo-700'
              }`}
            >
              <Code className="w-3.5 h-3.5" />
              Supabase SQL
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3">
          {/* Invoice Number */}
          <div>
            <label className="text-[11px] font-bold text-slate-400 block mb-1">Invoice Number</label>
            <input
              type="text"
              value={config.invoiceNumber}
              onChange={e => setConfig(c => ({ ...c, invoiceNumber: e.target.value.toUpperCase() }))}
              placeholder="e.g. EMRTN31226"
              className={`w-full px-3 py-2 rounded-xl text-xs font-mono font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-indigo-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-indigo-600'
              }`}
            />
          </div>

          {/* Starting Carton */}
          <div>
            <label className="text-[11px] font-bold text-slate-400 block mb-1">Starting Carton No</label>
            <input
              type="number"
              min={1}
              value={config.startingCtnNumber}
              onChange={e => setConfig(c => ({ ...c, startingCtnNumber: Math.max(1, parseInt(e.target.value) || 1) }))}
              className={`w-full px-3 py-2 rounded-xl text-xs font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-indigo-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-indigo-600'
              }`}
            />
          </div>

          {/* HU ID Prefix */}
          <div>
            <label className="text-[11px] font-bold text-slate-400 block mb-1">HU ID Prefix</label>
            <input
              type="text"
              value={config.huIdPrefix}
              onChange={e => setConfig(c => ({ ...c, huIdPrefix: e.target.value.toUpperCase() }))}
              placeholder="AMNT<DDMMYYYY>"
              className={`w-full px-3 py-2 rounded-xl text-xs font-mono font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-indigo-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-indigo-600'
              }`}
            />
          </div>

          {/* Warehouse ID */}
          <div>
            <label className="text-[11px] font-bold text-slate-400 block mb-1">Warehouse ID</label>
            <input
              type="text"
              value={config.whId}
              onChange={e => setConfig(c => ({ ...c, whId: e.target.value.toUpperCase() }))}
              className={`w-full px-3 py-2 rounded-xl text-xs font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-indigo-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-indigo-600'
              }`}
            />
          </div>

          {/* Client Code */}
          <div>
            <label className="text-[11px] font-bold text-slate-400 block mb-1">Client Code</label>
            <input
              type="text"
              value={config.clientCode}
              onChange={e => setConfig(c => ({ ...c, clientCode: e.target.value.toUpperCase() }))}
              className={`w-full px-3 py-2 rounded-xl text-xs font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-indigo-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-indigo-600'
              }`}
            />
          </div>

          {/* Class ID */}
          <div>
            <label className="text-[11px] font-bold text-slate-400 block mb-1">Item Class ID</label>
            <input
              type="text"
              value={config.classId}
              onChange={e => setConfig(c => ({ ...c, classId: e.target.value.toUpperCase() }))}
              className={`w-full px-3 py-2 rounded-xl text-xs font-bold border transition-colors outline-none ${
                isDark
                  ? 'bg-slate-950 border-slate-700 text-white focus:border-indigo-500'
                  : 'bg-slate-50 border-slate-300 text-slate-900 focus:border-indigo-600'
              }`}
            />
          </div>
        </div>
      </div>

      {/* -------------------------------------------------------------------- */}
      {/* File Inputs Grid (3 Source Boxes) */}
      {/* -------------------------------------------------------------------- */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        {/* Box 1: Customer Packing List */}
        <div
          className={`p-5 rounded-3xl border flex flex-col justify-between transition-all ${
            plRawRows.length > 0
              ? isDark
                ? 'bg-slate-900/90 border-emerald-500/40'
                : 'bg-emerald-50/30 border-emerald-300'
              : isDark
              ? 'bg-slate-900/60 border-slate-800 hover:border-slate-700'
              : 'bg-white border-slate-200/90 shadow-sm hover:border-slate-300'
          }`}
        >
          <div>
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2">
                <FileSpreadsheet className={`w-5 h-5 ${plRawRows.length > 0 ? 'text-emerald-400' : 'text-indigo-400'}`} />
                <span className={`text-xs font-black tracking-wider uppercase ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
                  1. Customer Packing List
                </span>
              </div>
              <span className="px-2 py-0.5 rounded-full text-[10px] font-bold uppercase bg-rose-500/10 text-rose-400 border border-rose-500/20">
                Required
              </span>
            </div>

            <p className={`text-xs mb-4 ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
              Accepts Bulk PL (matrix format F:AF) or ADV PL format. Multiplies ctn ranges & unpivots styles.
            </p>

            <input
              type="file"
              ref={plInputRef}
              accept=".xlsx,.xls,.csv"
              onChange={handlePlUpload}
              className="hidden"
            />

            {plFile ? (
              <div className={`p-3 rounded-2xl border mb-3 flex items-center justify-between ${
                isDark ? 'bg-slate-950/60 border-slate-800' : 'bg-white border-slate-200'
              }`}>
                <div className="overflow-hidden pr-2">
                  <p className="text-xs font-bold truncate">{plFile.name}</p>
                  <p className="text-[11px] text-slate-400">
                    {plRawRows.length.toLocaleString()} rows • Format: <span className="font-bold text-indigo-400">{plDetectedType}</span>
                  </p>
                </div>
                <button
                  onClick={() => plInputRef.current?.click()}
                  className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-indigo-500/10 text-indigo-400 hover:bg-indigo-500/20 transition-all shrink-0"
                >
                  Replace
                </button>
              </div>
            ) : null}
          </div>

          <button
            onClick={() => plInputRef.current?.click()}
            className={`w-full py-2.5 px-4 rounded-xl text-xs font-bold flex items-center justify-center gap-2 border transition-all ${
              plRawRows.length > 0
                ? isDark
                  ? 'border-emerald-500/40 bg-emerald-950/20 text-emerald-300 hover:bg-emerald-950/30'
                  : 'border-emerald-300 bg-emerald-100/50 text-emerald-800 hover:bg-emerald-100'
                : isDark
                ? 'border-indigo-500/30 bg-indigo-950/20 text-indigo-300 hover:bg-indigo-950/30'
                : 'border-indigo-200 bg-indigo-50 text-indigo-700 hover:bg-indigo-100'
            }`}
          >
            <Upload className="w-4 h-4" />
            <span>{plRawRows.length > 0 ? 'Change Packing List File' : 'Upload Customer PL (.xlsx / .xls)'}</span>
          </button>
        </div>

        {/* Box 2: Items Master Report (Items.xlsx with AMANTE-<gtin>) */}
        <div
          className={`p-5 rounded-3xl border flex flex-col justify-between transition-all ${
            itemsRecords.length > 0
              ? isDark
                ? 'bg-slate-900/90 border-emerald-500/40'
                : 'bg-emerald-50/30 border-emerald-300'
              : isDark
              ? 'bg-slate-900/60 border-slate-800 hover:border-slate-700'
              : 'bg-white border-slate-200/90 shadow-sm hover:border-slate-300'
          }`}
        >
          <div>
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2">
                <Database className={`w-5 h-5 ${itemsRecords.length > 0 ? 'text-emerald-400' : 'text-indigo-400'}`} />
                <span className={`text-xs font-black tracking-wider uppercase ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
                  2. Items Master Report
                </span>
              </div>
              <span className="px-2 py-0.5 rounded-full text-[10px] font-bold uppercase bg-rose-500/10 text-rose-400 border border-rose-500/20">
                Required
              </span>
            </div>

            <p className={`text-xs mb-4 ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
              Upload <code className="text-indigo-400 font-mono">Items.xlsx</code> containing Column C item numbers (e.g. <code className="text-indigo-400 font-mono">AMANTE-8903129...</code>).
            </p>

            <input
              type="file"
              ref={itemsInputRef}
              accept=".xlsx,.xls,.csv"
              onChange={handleItemsUpload}
              className="hidden"
            />

            {itemsFile ? (
              <div className={`p-3 rounded-2xl border mb-3 flex items-center justify-between ${
                isDark ? 'bg-slate-950/60 border-slate-800' : 'bg-white border-slate-200'
              }`}>
                <div className="overflow-hidden pr-2">
                  <p className="text-xs font-bold truncate">{itemsFile.name}</p>
                  <p className="text-[11px] text-slate-400">
                    {itemsRecords.length.toLocaleString()} clean GTINs parsed
                  </p>
                </div>
                <button
                  onClick={() => itemsInputRef.current?.click()}
                  className="px-2.5 py-1 text-[11px] font-bold rounded-lg bg-indigo-500/10 text-indigo-400 hover:bg-indigo-500/20 transition-all shrink-0"
                >
                  Replace
                </button>
              </div>
            ) : null}
          </div>

          <button
            onClick={() => itemsInputRef.current?.click()}
            className={`w-full py-2.5 px-4 rounded-xl text-xs font-bold flex items-center justify-center gap-2 border transition-all ${
              itemsRecords.length > 0
                ? isDark
                  ? 'border-emerald-500/40 bg-emerald-950/20 text-emerald-300 hover:bg-emerald-950/30'
                  : 'border-emerald-300 bg-emerald-100/50 text-emerald-800 hover:bg-emerald-100'
                : isDark
                ? 'border-indigo-500/30 bg-indigo-950/20 text-indigo-300 hover:bg-indigo-950/30'
                : 'border-indigo-200 bg-indigo-50 text-indigo-700 hover:bg-indigo-100'
            }`}
          >
            <Upload className="w-4 h-4" />
            <span>{itemsRecords.length > 0 ? 'Change Items Master File' : 'Upload Items.xlsx (Col C AMANTE-)'}</span>
          </button>
        </div>

        {/* Box 3: Master SKU Sheet / DB (Optional) */}
        <div
          className={`p-5 rounded-3xl border flex flex-col justify-between transition-all ${
            activeMasterSku.length > 1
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
                <Database className={`w-5 h-5 ${activeMasterSku.length > 1 ? 'text-indigo-400' : 'text-slate-400'}`} />
                <span className={`text-xs font-black tracking-wider uppercase ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
                  3. Master SKU Database
                </span>
              </div>
              <span className="px-2 py-0.5 rounded-full text-[10px] font-bold uppercase bg-slate-500/10 text-slate-400 border border-slate-500/20">
                Optional
              </span>
            </div>

            <p className={`text-xs mb-4 ${isDark ? 'text-slate-400' : 'text-slate-500'}`}>
              Provides Part No & Description lookups if not present in Items.xlsx. Auto-linked from Supabase Master SKU cache.
            </p>

            <input
              type="file"
              ref={skuInputRef}
              accept=".xlsx,.xls,.csv"
              onChange={handleCustomSkuUpload}
              className="hidden"
            />

            <div className={`p-3 rounded-2xl border mb-3 flex items-center justify-between ${
              isDark ? 'bg-slate-950/60 border-slate-800' : 'bg-white border-slate-200'
            }`}>
              <div className="overflow-hidden pr-2">
                <p className="text-xs font-bold truncate">
                  {customSkuFile ? customSkuFile.name : `Cloud DB (${skuSource})`}
                </p>
                <p className="text-[11px] text-slate-400">
                  {activeMasterSku.length > 1 ? `${(activeMasterSku.length - 1).toLocaleString()} SKUs available` : 'No Master SKU rows'}
                </p>
              </div>
              {onRefreshSku && (
                <button
                  onClick={onRefreshSku}
                  title="Refresh from Supabase Cloud"
                  className="p-1.5 rounded-lg bg-indigo-500/10 text-indigo-400 hover:bg-indigo-500/20 transition-all shrink-0"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          </div>

          <button
            onClick={() => skuInputRef.current?.click()}
            className={`w-full py-2.5 px-4 rounded-xl text-xs font-bold flex items-center justify-center gap-2 border transition-all ${
              customSkuFile
                ? isDark
                  ? 'border-indigo-500/40 bg-indigo-950/20 text-indigo-300 hover:bg-indigo-950/30'
                  : 'border-indigo-300 bg-indigo-100/50 text-indigo-800 hover:bg-indigo-100'
                : isDark
                ? 'border-slate-800 bg-slate-950/40 text-slate-400 hover:text-white hover:border-slate-700'
                : 'border-slate-300 bg-slate-100/80 text-slate-700 hover:bg-slate-200'
            }`}
          >
            <Upload className="w-4 h-4" />
            <span>{customSkuFile ? 'Replace Local Master SKU' : 'Upload Local Master SKU (Optional)'}</span>
          </button>
        </div>
      </div>

      {/* -------------------------------------------------------------------- */}
      {/* Action Bar (Run Pipeline Button with Double-Click Protection) */}
      {/* -------------------------------------------------------------------- */}
      <div className="flex flex-col sm:flex-row items-center justify-between gap-4">
        <div className="flex items-center gap-2">
          {plRawRows.length > 0 && itemsRecords.length > 0 ? (
            <span className="flex items-center gap-1.5 text-xs font-bold text-emerald-400">
              <CheckCircle2 className="w-4 h-4" /> Ready to process {plRawRows.length.toLocaleString()} PL rows & {itemsRecords.length.toLocaleString()} clean GTINs
            </span>
          ) : (
            <span className="flex items-center gap-1.5 text-xs font-medium text-amber-400">
              <AlertTriangle className="w-4 h-4" /> Please upload both Customer Packing List and Items.xlsx to proceed
            </span>
          )}
        </div>

        <div className="flex items-center gap-3 w-full sm:w-auto">
          <button
            onClick={handleRunPipeline}
            disabled={isProcessing || plRawRows.length < 2 || itemsRecords.length === 0}
            className={`w-full sm:w-auto px-8 py-3.5 rounded-2xl text-xs font-black uppercase tracking-wider flex items-center justify-center gap-2.5 transition-all shadow-xl ${
              isProcessing || plRawRows.length < 2 || itemsRecords.length === 0
                ? 'opacity-60 pointer-events-none bg-slate-700 text-slate-400 shadow-none cursor-not-allowed'
                : 'bg-gradient-to-r from-indigo-600 via-indigo-500 to-indigo-600 hover:from-indigo-500 hover:to-indigo-500 text-white shadow-indigo-600/25 active:scale-[0.99]'
            }`}
          >
            {isProcessing ? (
              <>
                <RefreshCw className="w-4 h-4 animate-spin" />
                <span>Generating Middleware Packages...</span>
              </>
            ) : (
              <>
                <Play className="w-4 h-4 fill-white" />
                <span>Run Complete ASN Pipeline</span>
              </>
            )}
          </button>

          {/* Outlook Email Draft (.eml) - ALWAYS VISIBLE */}
          <button
            onClick={() => {
              if (!processedResult) {
                notify('error', 'Please upload Packing List and run the ASN Pipeline first before creating email draft.');
                return;
              }
              setShowAsnEmailModal(true);
            }}
            className={`w-full sm:w-auto px-6 py-3.5 rounded-2xl text-xs font-black uppercase tracking-wider flex items-center justify-center gap-2.5 transition-all shadow-xl border-2 cursor-pointer active:scale-[0.99] ${
              processedResult
                ? 'bg-gradient-to-r from-sky-600 via-blue-600 to-indigo-600 hover:from-sky-500 hover:to-indigo-500 border-sky-400 text-white shadow-sky-600/30'
                : 'bg-slate-800 hover:bg-slate-750 border-slate-700 text-slate-300'
            }`}
            title="Create RFC-822 Outlook Draft Email (.eml) with Mail Share ASN & Advance PL attached"
          >
            <Mail className="w-4 h-4" />
            <span>Outlook Email (.eml)</span>
            {processedResult && (
              <span className="w-2 h-2 rounded-full bg-emerald-400 animate-pulse" />
            )}
          </button>
        </div>
      </div>

      {/* -------------------------------------------------------------------- */}
      {/* Results & Verification View */}
      {/* -------------------------------------------------------------------- */}
      {processedResult && (
        <div
          className={`rounded-3xl border overflow-hidden ${
            isDark ? 'bg-slate-900/80 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          {/* Export Action Toolbar */}
          <div
            className={`p-4 border-b flex flex-wrap items-center justify-between gap-3 ${
              isDark ? 'bg-slate-950/60 border-slate-800' : 'bg-slate-50/80 border-slate-200'
            }`}
          >
            <div className="flex items-center gap-2">
              <Layers className="w-4 h-4 text-indigo-400" />
              <span className={`text-xs font-black uppercase tracking-wider ${isDark ? 'text-slate-300' : 'text-slate-700'}`}>
                Export Generated Outputs
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                onClick={handleExportZip}
                disabled={isExporting}
                className="px-4 py-2 rounded-xl text-xs font-black uppercase tracking-wider bg-emerald-600 hover:bg-emerald-500 text-white flex items-center gap-2 transition-all shadow-md shadow-emerald-600/20 disabled:opacity-50"
              >
                <FolderArchive className="w-4 h-4" />
                <span>Download Middleware Package (ZIP)</span>
              </button>

              <button
                onClick={handleExportAsnDetails}
                disabled={isExporting}
                className={`px-3 py-2 rounded-xl text-xs font-bold border flex items-center gap-1.5 transition-all ${
                  isDark
                    ? 'border-slate-800 bg-slate-900 hover:bg-slate-800 text-indigo-300'
                    : 'border-slate-200 bg-white hover:bg-slate-50 text-indigo-700 shadow-sm'
                }`}
              >
                <Download className="w-3.5 h-3.5" />
                <span>ASN Details</span>
              </button>

              <button
                onClick={handleExportInboundOrders}
                disabled={isExporting}
                className={`px-3 py-2 rounded-xl text-xs font-bold border flex items-center gap-1.5 transition-all ${
                  isDark
                    ? 'border-slate-800 bg-slate-900 hover:bg-slate-800 text-indigo-300'
                    : 'border-slate-200 bg-white hover:bg-slate-50 text-indigo-700 shadow-sm'
                }`}
              >
                <Download className="w-3.5 h-3.5" />
                <span>Inbound Orders</span>
              </button>

              <button
                onClick={handleExportItemMaster}
                disabled={isExporting}
                className={`px-3 py-2 rounded-xl text-xs font-bold border flex items-center gap-1.5 transition-all ${
                  isDark
                    ? 'border-slate-800 bg-slate-900 hover:bg-slate-800 text-indigo-300'
                    : 'border-slate-200 bg-white hover:bg-slate-50 text-indigo-700 shadow-sm'
                }`}
              >
                <Download className="w-3.5 h-3.5" />
                <span>Item Master (63/67 cols)</span>
              </button>

              <button
                onClick={handleExportAdvPl}
                disabled={isExporting}
                className={`px-3 py-2 rounded-xl text-xs font-bold border flex items-center gap-1.5 transition-all ${
                  isDark
                    ? 'border-slate-800 bg-slate-900 hover:bg-slate-800 text-slate-300'
                    : 'border-slate-200 bg-white hover:bg-slate-50 text-slate-700 shadow-sm'
                }`}
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>Converted ADV PL</span>
              </button>

              <button
                onClick={handleExportMailShare}
                disabled={isExporting}
                className={`px-3 py-2 rounded-xl text-xs font-bold border flex items-center gap-1.5 transition-all ${
                  isDark
                    ? 'border-slate-800 bg-slate-900 hover:bg-slate-800 text-slate-300'
                    : 'border-slate-200 bg-white hover:bg-slate-50 text-slate-700 shadow-sm'
                }`}
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>Mail Share ASN</span>
              </button>
            </div>
          </div>

          {/* Navigation Tabs */}
          <div
            className={`px-4 pt-3 border-b flex flex-wrap items-center justify-between gap-4 ${
              isDark ? 'border-slate-800 bg-slate-900/60' : 'border-slate-200 bg-slate-50/40'
            }`}
          >
            <div className="flex items-center gap-1 overflow-x-auto scrollbar-none">
              <button
                onClick={() => {
                  setActiveTab('asn_details');
                  setPage(1);
                }}
                className={`px-4 py-2.5 rounded-t-xl text-xs font-bold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap ${
                  activeTab === 'asn_details'
                    ? 'border-indigo-500 text-indigo-400 bg-indigo-500/10'
                    : 'border-transparent text-slate-400 hover:text-slate-200'
                }`}
              >
                <Boxes className="w-4 h-4" />
                <span>ASN Details ({processedResult.asnDetailRows.length - 1})</span>
              </button>

              <button
                onClick={() => {
                  setActiveTab('inbound_orders');
                  setPage(1);
                }}
                className={`px-4 py-2.5 rounded-t-xl text-xs font-bold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap ${
                  activeTab === 'inbound_orders'
                    ? 'border-indigo-500 text-indigo-400 bg-indigo-500/10'
                    : 'border-transparent text-slate-400 hover:text-slate-200'
                }`}
              >
                <Truck className="w-4 h-4" />
                <span>Inbound Orders ({processedResult.poDetailRows.length - 1})</span>
              </button>

              <button
                onClick={() => {
                  setActiveTab('item_master');
                  setPage(1);
                }}
                className={`px-4 py-2.5 rounded-t-xl text-xs font-bold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap ${
                  activeTab === 'item_master'
                    ? 'border-indigo-500 text-indigo-400 bg-indigo-500/10'
                    : 'border-transparent text-slate-400 hover:text-slate-200'
                }`}
              >
                <Database className="w-4 h-4" />
                <span>Item Master ({processedResult.skuMasterRows.length - 1})</span>
              </button>

              <button
                onClick={() => {
                  setActiveTab('adv_pl');
                  setPage(1);
                }}
                className={`px-4 py-2.5 rounded-t-xl text-xs font-bold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap ${
                  activeTab === 'adv_pl'
                    ? 'border-indigo-500 text-indigo-400 bg-indigo-500/10'
                    : 'border-transparent text-slate-400 hover:text-slate-200'
                }`}
              >
                <FileSpreadsheet className="w-4 h-4" />
                <span>Converted ADV PL ({processedResult.advPlRows.length})</span>
              </button>

              <button
                onClick={() => {
                  setActiveTab('cleaned_items');
                  setPage(1);
                }}
                className={`px-4 py-2.5 rounded-t-xl text-xs font-bold border-b-2 transition-all flex items-center gap-2 whitespace-nowrap ${
                  activeTab === 'cleaned_items'
                    ? 'border-indigo-500 text-indigo-400 bg-indigo-500/10'
                    : 'border-transparent text-slate-400 hover:text-slate-200'
                }`}
              >
                <CheckCircle2 className="w-4 h-4" />
                <span>Cleaned Items ({itemsRecords.length})</span>
              </button>
            </div>

            {/* Search Input */}
            <div className="pb-3 flex items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={e => {
                    setSearchQuery(e.target.value);
                    setPage(1);
                  }}
                  placeholder="Search table rows..."
                  className={`pl-8 pr-3 py-1.5 rounded-xl text-xs border outline-none transition-colors ${
                    isDark
                      ? 'bg-slate-950 border-slate-800 text-white focus:border-indigo-500'
                      : 'bg-white border-slate-200 text-slate-900 focus:border-indigo-600'
                  }`}
                />
              </div>
            </div>
          </div>

          {/* Sub-Tabs for Multi-sheet datasets */}
          {activeTab === 'asn_details' && (
            <div
              className={`px-4 py-2 border-b flex items-center gap-2 text-xs flex-wrap ${
                isDark ? 'bg-slate-950/40 border-slate-800' : 'bg-slate-50/60 border-slate-200'
              }`}
            >
              <span className="font-bold text-slate-400 mr-2">Sheet View:</span>
              <button
                onClick={() => {
                  setSubTab('detail');
                  setPage(1);
                }}
                className={`px-3 py-1 rounded-lg font-bold transition-all ${
                  subTab === 'detail'
                    ? 'bg-indigo-600 text-white'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                ASN DETAIL - Middleware (38 Cols)
              </button>
              <button
                onClick={() => {
                  setSubTab('mail_detail');
                  setPage(1);
                }}
                className={`px-3 py-1 rounded-lg font-bold transition-all ${
                  subTab === 'mail_detail'
                    ? 'bg-emerald-600 text-white'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                ASN DETAIL - Mail Share (38 Cols)
              </button>
              <button
                onClick={() => {
                  setSubTab('master');
                  setPage(1);
                }}
                className={`px-3 py-1 rounded-lg font-bold transition-all ${
                  subTab === 'master'
                    ? 'bg-indigo-600 text-white'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                ASN Master ({processedResult.asnMasterRows.length - 1} Orders)
              </button>
            </div>
          )}

          {activeTab === 'inbound_orders' && (
            <div
              className={`px-4 py-2 border-b flex items-center gap-2 text-xs ${
                isDark ? 'bg-slate-950/40 border-slate-800' : 'bg-slate-50/60 border-slate-200'
              }`}
            >
              <span className="font-bold text-slate-400 mr-2">Sheet View:</span>
              <button
                onClick={() => {
                  setSubTab('detail');
                  setPage(1);
                }}
                className={`px-3 py-1 rounded-lg font-bold transition-all ${
                  subTab === 'detail'
                    ? 'bg-indigo-600 text-white'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                PO_DETAILS (39 Columns)
              </button>
              <button
                onClick={() => {
                  setSubTab('master');
                  setPage(1);
                }}
                className={`px-3 py-1 rounded-lg font-bold transition-all ${
                  subTab === 'master'
                    ? 'bg-indigo-600 text-white'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                PO_MASTER (27 Columns)
              </button>
            </div>
          )}

          {activeTab === 'item_master' && (
            <div
              className={`px-4 py-2 border-b flex items-center gap-2 text-xs ${
                isDark ? 'bg-slate-950/40 border-slate-800' : 'bg-slate-50/60 border-slate-200'
              }`}
            >
              <span className="font-bold text-slate-400 mr-2">Sheet View:</span>
              <button
                onClick={() => {
                  setItemMasterSubTab('sku_master');
                  setPage(1);
                }}
                className={`px-3 py-1 rounded-lg font-bold transition-all ${
                  itemMasterSubTab === 'sku_master'
                    ? 'bg-indigo-600 text-white'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                SKU Master (63 Columns)
              </button>
              <button
                onClick={() => {
                  setItemMasterSubTab('sku_uom');
                  setPage(1);
                }}
                className={`px-3 py-1 rounded-lg font-bold transition-all ${
                  itemMasterSubTab === 'sku_uom'
                    ? 'bg-indigo-600 text-white'
                    : isDark
                    ? 'text-slate-400 hover:text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                SKU UOM (67 Columns)
              </button>
            </div>
          )}

          {/* Table Container */}
          <div className="overflow-x-auto max-h-[500px]">
            {activeTab === 'adv_pl' ? (
              <table className="w-full text-left text-xs border-collapse">
                <thead className={`sticky top-0 z-10 font-bold uppercase text-[11px] ${
                  isDark ? 'bg-slate-950 text-slate-300' : 'bg-slate-100 text-slate-700'
                }`}>
                  <tr>
                    <th className="py-2.5 px-3 border-b">PO No</th>
                    <th className="py-2.5 px-3 border-b text-center">Ctn No</th>
                    <th className="py-2.5 px-3 border-b">Description</th>
                    <th className="py-2.5 px-3 border-b">Part No</th>
                    <th className="py-2.5 px-3 border-b text-center">Size</th>
                    <th className="py-2.5 px-3 border-b text-right">Qty</th>
                    <th className="py-2.5 px-3 border-b font-mono">GTIN NO</th>
                    <th className="py-2.5 px-3 border-b">INVOICE</th>
                    <th className="py-2.5 px-3 border-b font-mono">HU ID</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800/40 font-mono">
                  {(pagedRows as PlLineItem[]).map((item, idx) => (
                    <tr
                      key={idx}
                      className={
                        idx % 2 === 0
                          ? isDark
                            ? 'bg-slate-900/30'
                            : 'bg-white'
                          : isDark
                          ? 'bg-slate-900/60'
                          : 'bg-slate-50/50'
                      }
                    >
                      <td className="py-2 px-3 font-bold text-indigo-400">{item.poNo}</td>
                      <td className="py-2 px-3 text-center">{item.ctnNo}</td>
                      <td className="py-2 px-3 font-sans truncate max-w-xs">{item.description}</td>
                      <td className="py-2 px-3">{item.partNo}</td>
                      <td className="py-2 px-3 text-center font-bold text-amber-400">{item.size}</td>
                      <td className="py-2 px-3 text-right font-bold text-emerald-400">{typeof item.qty === 'number' ? item.qty.toFixed(2) : item.qty}</td>
                      <td className="py-2 px-3 font-mono text-purple-400">{item.gtin}</td>
                      <td className="py-2 px-3">{item.invoiceNo}</td>
                      <td className="py-2 px-3 font-mono text-cyan-400">{item.huId}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : activeTab === 'cleaned_items' ? (
              <table className="w-full text-left text-xs border-collapse">
                <thead className={`sticky top-0 z-10 font-bold uppercase text-[11px] ${
                  isDark ? 'bg-slate-950 text-slate-300' : 'bg-slate-100 text-slate-700'
                }`}>
                  <tr>
                    <th className="py-2.5 px-3 border-b">Warehouse</th>
                    <th className="py-2.5 px-3 border-b">Client</th>
                    <th className="py-2.5 px-3 border-b font-mono">Raw Item Number</th>
                    <th className="py-2.5 px-3 border-b font-mono text-emerald-400">Cleaned GTIN</th>
                    <th className="py-2.5 px-3 border-b">Description</th>
                    <th className="py-2.5 px-3 border-b text-center">UOM</th>
                    <th className="py-2.5 px-3 border-b">Class ID</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800/40">
                  {(pagedRows as RawItemRecord[]).map((rec, idx) => (
                    <tr
                      key={idx}
                      className={
                        idx % 2 === 0
                          ? isDark
                            ? 'bg-slate-900/30'
                            : 'bg-white'
                          : isDark
                          ? 'bg-slate-900/60'
                          : 'bg-slate-50/50'
                      }
                    >
                      <td className="py-2 px-3">{rec.warehouseId}</td>
                      <td className="py-2 px-3 font-bold">{rec.clientCode}</td>
                      <td className="py-2 px-3 font-mono text-slate-400">{rec.rawItemNumber}</td>
                      <td className="py-2 px-3 font-mono font-bold text-emerald-400">{rec.cleanGtin}</td>
                      <td className="py-2 px-3 truncate max-w-md">{rec.description}</td>
                      <td className="py-2 px-3 text-center font-bold">{rec.uom}</td>
                      <td className="py-2 px-3">{rec.classId}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            ) : activeTab === 'item_master' && processedResult.skuMasterRows.length <= 1 ? (
              <div className="py-16 px-6 text-center flex flex-col items-center justify-center">
                <div className="w-12 h-12 rounded-2xl bg-emerald-500/10 border border-emerald-500/20 flex items-center justify-center mb-3">
                  <CheckCircle2 className="w-6 h-6 text-emerald-400" />
                </div>
                <h3 className="text-sm font-bold text-emerald-400">All SKUs Exist in Items Master Report</h3>
                <p className="text-xs text-slate-400 max-w-md mt-1.5">
                  All {processedResult.kpis.uniqueSkus.toLocaleString()} SKUs in this Packing List already exist in Items.xlsx. No new items need to be uploaded to Middleware.
                </p>
              </div>
            ) : (
              // 2D Array Matrix Table
              <table className="w-full text-left text-xs border-collapse whitespace-nowrap">
                {(pagedRows as any[][]).length > 0 && (
                  <>
                    <thead className={`sticky top-0 z-10 font-bold uppercase text-[11px] ${
                      isDark ? 'bg-slate-950 text-slate-300' : 'bg-slate-100 text-slate-700'
                    }`}>
                      <tr>
                        {(pagedRows as any[][])[0].map((h, hIdx) => (
                          <th key={hIdx} className="py-2.5 px-3 border-b">
                            {String(h ?? '')}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800/40 font-mono text-[11px]">
                      {(pagedRows as any[][]).slice(1).map((r, rIdx) => (
                        <tr
                          key={rIdx}
                          className={
                            rIdx % 2 === 0
                              ? isDark
                                ? 'bg-slate-900/30'
                                : 'bg-white'
                              : isDark
                              ? 'bg-slate-900/60'
                              : 'bg-slate-50/50'
                          }
                        >
                          {r.map((c, cIdx) => {
                            const header = String((pagedRows as any[][])[0]?.[cIdx] || '').toUpperCase();
                            const isQtyCol = header === 'QUANTITY' || header === 'S_QTY';
                            const val = isQtyCol && typeof c === 'number' ? c.toFixed(2) : String(c ?? '');
                            return (
                              <td key={cIdx} className="py-1.5 px-3">
                                {val}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </>
                )}
              </table>
            )}
          </div>

          {/* Pagination Controls */}
          <div
            className={`p-3 border-t flex items-center justify-between text-xs ${
              isDark ? 'bg-slate-950/60 border-slate-800 text-slate-400' : 'bg-slate-50 border-slate-200 text-slate-600'
            }`}
          >
            <div>
              Showing {totalCount === 0 ? 0 : (page - 1) * pageSize + 1} -{' '}
              {Math.min(page * pageSize, totalCount)} of {totalCount.toLocaleString()} rows
            </div>

            <div className="flex items-center gap-1.5">
              <button
                onClick={() => setPage(p => Math.max(1, p - 1))}
                disabled={page <= 1}
                className="p-1.5 rounded-lg border disabled:opacity-40 transition-colors hover:bg-slate-800"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="px-2 font-bold">
                Page {page} of {totalPages}
              </span>
              <button
                onClick={() => setPage(p => Math.min(totalPages, p + 1))}
                disabled={page >= totalPages}
                className="p-1.5 rounded-lg border disabled:opacity-40 transition-colors hover:bg-slate-800"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>
      )}
      {/* -------------------------------------------------------------------- */}
      {/* Supabase SQL Schema Modal */}
      {/* -------------------------------------------------------------------- */}
      {showSqlModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/80 backdrop-blur-sm animate-in fade-in duration-200">
          <div
            className={`w-full max-w-2xl rounded-3xl border shadow-2xl overflow-hidden flex flex-col max-h-[85vh] ${
              isDark ? 'bg-slate-900 border-slate-800 text-white' : 'bg-white border-slate-200 text-slate-900'
            }`}
          >
            <div className="flex items-center justify-between p-5 border-b border-slate-800">
              <div className="flex items-center gap-2.5">
                <div className="p-2 rounded-xl bg-indigo-500/10 text-indigo-400">
                  <Database className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-sm font-black tracking-wide">Supabase HU Sequence Table SQL</h3>
                  <p className="text-xs text-slate-400">Run this SQL in Supabase SQL Editor once to sync daily carton sequence across all users.</p>
                </div>
              </div>
              <button
                onClick={() => setShowSqlModal(false)}
                className="p-2 rounded-xl hover:bg-slate-800 text-slate-400 hover:text-white transition-colors"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-5 flex-1 overflow-y-auto">
              <div className="relative">
                <pre
                  className={`p-4 rounded-2xl text-xs font-mono overflow-x-auto leading-relaxed border ${
                    isDark ? 'bg-slate-950 border-slate-800 text-emerald-400' : 'bg-slate-900 border-slate-800 text-emerald-300'
                  }`}
                >
                  {ASN_HUID_SEQUENCE_SQL}
                </pre>
              </div>
            </div>

            <div
              className={`p-4 border-t flex items-center justify-between gap-3 ${
                isDark ? 'bg-slate-950/60 border-slate-800' : 'bg-slate-50 border-slate-200'
              }`}
            >
              <span className="text-xs text-slate-400">
                Table: <code className="text-indigo-400 font-mono font-bold">public.asn_huid_sequences</code>
              </span>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => {
                    navigator.clipboard.writeText(ASN_HUID_SEQUENCE_SQL);
                    setSqlCopied(true);
                    notify('success', 'SQL script copied to clipboard!');
                    setTimeout(() => setSqlCopied(false), 2000);
                  }}
                  className="px-4 py-2 rounded-xl text-xs font-bold bg-indigo-600 hover:bg-indigo-500 text-white transition-all shadow-md shadow-indigo-600/20 flex items-center gap-1.5"
                >
                  {sqlCopied ? (
                    <>
                      <Check className="w-4 h-4 text-emerald-300" /> Copied!
                    </>
                  ) : (
                    <>
                      <Copy className="w-4 h-4" /> Copy SQL Query
                    </>
                  )}
                </button>
                <button
                  onClick={() => setShowSqlModal(false)}
                  className="px-4 py-2 rounded-xl text-xs font-bold border border-slate-700 hover:bg-slate-800 transition-colors text-slate-300"
                >
                  Close
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
