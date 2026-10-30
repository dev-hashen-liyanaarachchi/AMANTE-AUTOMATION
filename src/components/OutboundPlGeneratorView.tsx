import React, { useState, useMemo } from 'react';
import {
  Boxes,
  FileSpreadsheet,
  Download,
  Copy,
  CheckCircle2,
  AlertTriangle,
  AlertCircle,
  UploadCloud,
  Search,
  RefreshCw,
  Trash2,
  FileText,
  Layers,
  ChevronRight,
  Archive,
  ArrowUpDown,
  Check,
  PackageCheck,
  Hash,
  ExternalLink,
} from 'lucide-react';
import {
  InventoryItem,
  SummaryOrderInput,
  PackingListResult,
  OutboundPlProcessResult,
  parseInventoryData,
  parseSummaryOrders,
  executeOutboundPlProcess,
  exportSinglePackingList,
  exportSummarySheetExcel,
  exportAllPackingListsZip,
  copySummaryForEmail,
} from '../lib/outboundPlEngine';

interface OutboundPlGeneratorViewProps {
  isDark: boolean;
  selectedCustomer: string;
  notify: (type: 'success' | 'error' | 'info', message: string) => void;
}

export const OutboundPlGeneratorView: React.FC<OutboundPlGeneratorViewProps> = ({
  isDark,
  selectedCustomer,
  notify,
}) => {
  // Inventory state
  const [inventoryItems, setInventoryItems] = useState<InventoryItem[]>([]);
  const [invFileName, setInvFileName] = useState<string>('');
  const [detectedOrders, setDetectedOrders] = useState<string[]>([]);

  // Summary Orders input state
  const [summaryOrders, setSummaryOrders] = useState<SummaryOrderInput[]>([]);
  const [ordersInputText, setOrdersInputText] = useState<string>('');
  const [ordersFileName, setOrdersFileName] = useState<string>('');
  const [inputMode, setInputMode] = useState<'paste' | 'manual' | 'detected' | 'file'>('paste');

  // Single order quick add inputs
  const [singleOrderNo, setSingleOrderNo] = useState('');
  const [singlePickQty, setSinglePickQty] = useState('');

  // Process Results
  const [result, setResult] = useState<OutboundPlProcessResult | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [copySuccess, setCopySuccess] = useState(false);

  // Queue Pagination
  const [queuePage, setQueuePage] = useState(1);
  const queuePageSize = 25;

  // Active View Tab
  const [activeTab, setActiveTab] = useState<'summary' | 'pl_detail'>('summary');
  const [selectedOrderForPl, setSelectedOrderForPl] = useState<string>('');

  // Table filtering & search
  const [searchTerm, setSearchTerm] = useState('');
  const [filterStatus, setFilterStatus] = useState<'all' | 'match' | 'variance'>('all');

  // Map of Order No -> total matching inventory PCS (Col I: Actual Qty)
  const inventoryMatchMap = useMemo(() => {
    const map = new Map<string, number>();

    // 1. Direct cleanOrderNo & base order (e.g. M51971B -> M51971)
    for (const item of inventoryItems) {
      if (item.cleanOrderNo) {
        const ord = item.cleanOrderNo.toUpperCase();
        map.set(ord, (map.get(ord) || 0) + item.pcs);

        const base = ord.replace(/[A-Z]$/, '');
        if (base !== ord && base.length >= 4) {
          map.set(base, (map.get(base) || 0) + item.pcs);
        }
      }
    }

    // 2. Also ensure each queued summary order gets its full prefix-matching inventory PCS
    for (const o of summaryOrders) {
      const target = o.orderNo.trim().toUpperCase();
      if (!target) continue;

      let sum = 0;
      let found = false;
      for (const item of inventoryItems) {
        if (
          item.palletCtn.toUpperCase().startsWith(target) ||
          item.cleanOrderNo.toUpperCase() === target ||
          item.cleanOrderNo.toUpperCase().startsWith(target)
        ) {
          sum += item.pcs;
          found = true;
        }
      }
      if (found) {
        map.set(target, sum);
      }
    }

    return map;
  }, [inventoryItems, summaryOrders]);

  // Total Expected Pick Qty in Queue
  const totalExpectedPickQty = useMemo(() => {
    return summaryOrders.reduce((acc, curr) => acc + (curr.expectedQty || 0), 0);
  }, [summaryOrders]);

  // 1. Handle Inventory File Upload
  const handleInventoryUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    try {
      const buffer = await file.arrayBuffer();
      const parsed = parseInventoryData(buffer);

      if (parsed.items.length === 0) {
        notify('error', 'No inventory data found in uploaded file!');
        return;
      }

      setInventoryItems(parsed.items);
      setInvFileName(file.name);
      setDetectedOrders(parsed.detectedOrders);

      notify(
        'success',
        `Loaded "${file.name}" with ${parsed.items.length.toLocaleString()} inventory lines across ${parsed.detectedOrders.length.toLocaleString()} orders.`
      );
    } catch (err: any) {
      notify('error', `Failed to parse inventory: ${err?.message || err}`);
    } finally {
      e.target.value = '';
    }
  };

  // 2. Handle Summary Orders File Upload
  const handleOrdersFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    try {
      const buffer = await file.arrayBuffer();
      const parsed = parseSummaryOrders(buffer);

      if (parsed.length === 0) {
        notify('error', 'No Order Numbers found in Summary file!');
        return;
      }

      setSummaryOrders(parsed);
      setOrdersFileName(file.name);
      notify('success', `Loaded ${parsed.length} orders from "${file.name}".`);
    } catch (err: any) {
      notify('error', `Failed to parse summary file: ${err?.message || err}`);
    } finally {
      e.target.value = '';
    }
  };

  // 3. Handle Manual Pasted Orders
  const handleApplyPastedOrders = () => {
    if (!ordersInputText.trim()) return;
    const parsed = parseSummaryOrders(ordersInputText);
    if (parsed.length === 0) {
      notify('error', 'Could not detect any valid Order Numbers from pasted text.');
      return;
    }
    setSummaryOrders(parsed);
    notify('success', `Applied ${parsed.length} orders from text input.`);
  };

  // 4. Use All Detected Orders from Inventory
  const handleUseDetectedOrders = () => {
    if (detectedOrders.length === 0) {
      notify('info', 'Please upload an Inventory file first to detect order numbers.');
      return;
    }
    const autoOrders: SummaryOrderInput[] = detectedOrders.map((o) => ({
      orderNo: o,
      expectedQty: inventoryMatchMap.get(o.toUpperCase()) || undefined,
    }));
    setSummaryOrders(autoOrders);
    notify('success', `Populated ${autoOrders.length} orders from inventory.`);
  };

  // 4b. Add Single Order & Qty manually
  const handleAddSingleOrder = () => {
    if (!singleOrderNo.trim()) {
      notify('error', 'Please enter an Order Number.');
      return;
    }
    const cleanNo = singleOrderNo.trim().toUpperCase();
    const qty = singlePickQty ? parseFloat(singlePickQty) : undefined;
    setSummaryOrders((prev) => {
      const existingIdx = prev.findIndex((o) => o.orderNo.toUpperCase() === cleanNo);
      if (existingIdx >= 0) {
        const copy = [...prev];
        copy[existingIdx].expectedQty = qty;
        return copy;
      }
      return [...prev, { orderNo: cleanNo, expectedQty: qty }];
    });
    setSingleOrderNo('');
    setSinglePickQty('');
    notify('success', `Added ${cleanNo} with Pick Qty: ${qty !== undefined ? qty : 'Pending'}`);
  };

  // 4c. Update Pick Qty directly in table
  const handleUpdatePickQty = (index: number, val: string) => {
    const num = val === '' ? undefined : parseFloat(val);
    setSummaryOrders((prev) => {
      const copy = [...prev];
      if (copy[index]) {
        copy[index] = { ...copy[index], expectedQty: isNaN(num as any) ? undefined : num };
      }
      return copy;
    });
  };

  // 4d. Remove single order from queue
  const handleDeleteOrder = (index: number) => {
    setSummaryOrders((prev) => prev.filter((_, i) => i !== index));
  };

  // 4e. Auto pre-fill Pick Qty from inventory items
  const handlePreFillFromInventory = () => {
    if (inventoryItems.length === 0) {
      notify('error', 'Please upload Inventory first!');
      return;
    }
    setSummaryOrders((prev) =>
      prev.map((o) => {
        const pcs = inventoryMatchMap.get(o.orderNo.toUpperCase()) || 0;
        return {
          ...o,
          expectedQty: pcs,
        };
      })
    );
    notify('success', 'Populated expected Pick QTY matching Inventory quantities.');
  };

  // 4f. Insert sample 2-column data
  const handleInsertSamplePastedData = () => {
    setOrdersInputText(`SL159673\t150\nSL159674\t80\nSL159675\t220`);
  };

  // 5. Execute Packing List Generator Process
  const handleRunProcess = () => {
    if (inventoryItems.length === 0) {
      notify('error', 'Please upload the HJ Inventory report first!');
      return;
    }

    const ordersToUse =
      summaryOrders.length > 0
        ? summaryOrders
        : detectedOrders.map((o) => ({ orderNo: o }));

    if (ordersToUse.length === 0) {
      notify('error', 'No Order Numbers to process! Please add or select orders.');
      return;
    }

    setIsProcessing(true);
    setTimeout(() => {
      try {
        const res = executeOutboundPlProcess(inventoryItems, ordersToUse);
        setResult(res);

        if (res.packingLists.size > 0) {
          const firstOrder = Array.from(res.packingLists.keys())[0];
          setSelectedOrderForPl(firstOrder);
        }

        notify(
          'success',
          `Successfully generated Packing Lists for ${res.packingLists.size} orders (${res.matchedCount} Matched, ${res.varianceCount} Variances).`
        );
      } catch (err: any) {
        notify('error', `Process error: ${err?.message || err}`);
      } finally {
        setIsProcessing(false);
      }
    }, 60);
  };

  // 6. Clear All Data (Matching VBA Clear_All_Data)
  const handleClearAll = () => {
    setInventoryItems([]);
    setInvFileName('');
    setDetectedOrders([]);
    setSummaryOrders([]);
    setOrdersInputText('');
    setOrdersFileName('');
    setResult(null);
    setSelectedOrderForPl('');
    setQueuePage(1);
    notify('info', 'All data cleared successfully.');
  };

  // 7. Single PL Export
  const handleExportSinglePl = async (orderNo: string) => {
    if (!result || isExporting) return;
    const pl = result.packingLists.get(orderNo);
    if (!pl) {
      notify('error', `Packing list for order ${orderNo} not found.`);
      return;
    }
    setIsExporting(true);
    try {
      notify('info', `Exporting AMANTE PACKING LIST - ${orderNo}.xlsx...`);
      await exportSinglePackingList(pl);
      notify('success', `Exported AMANTE PACKING LIST - ${orderNo}.xlsx`);
    } catch (err: any) {
      notify('error', `Export failed: ${err?.message || err}`);
    } finally {
      setIsExporting(false);
    }
  };

  // 8. Export All PLs as ZIP
  const handleExportAllZip = async () => {
    if (!result || result.packingLists.size === 0 || isExporting) return;
    setIsExporting(true);
    try {
      notify('info', `Generating ZIP archive for ${result.packingLists.size} Packing Lists...`);
      await exportAllPackingListsZip(result);
      notify('success', 'Downloaded all Packing Lists & Summary in ZIP package!');
    } catch (err: any) {
      notify('error', `ZIP export failed: ${err?.message || err}`);
    } finally {
      setIsExporting(false);
    }
  };

  // 9. Export Summary Sheet Excel (matching Image 1)
  const handleExportSummaryExcel = async () => {
    if (!result || result.summaryRows.length === 0 || isExporting) return;
    setIsExporting(true);
    try {
      notify('info', 'Exporting Amante PL Summary sheet...');
      await exportSummarySheetExcel(result.summaryRows);
      notify('success', 'Summary sheet exported successfully!');
    } catch (err: any) {
      notify('error', `Summary export failed: ${err?.message || err}`);
    } finally {
      setIsExporting(false);
    }
  };

  // 10. Copy Summary for Email
  const handleCopyEmail = async () => {
    if (!result || result.summaryRows.length === 0) return;
    try {
      await copySummaryForEmail(result);
      setCopySuccess(true);
      notify('success', 'Summary copied! Paste directly into Gmail, Outlook, or Excel.');
      setTimeout(() => setCopySuccess(false), 3000);
    } catch (err: any) {
      notify('error', `Copy failed: ${err?.message || err}`);
    }
  };

  // Filtered Summary Rows
  const filteredSummaryRows = useMemo(() => {
    if (!result) return [];
    return result.summaryRows.filter((r) => {
      const matchSearch =
        !searchTerm || r.orderNo.toLowerCase().includes(searchTerm.toLowerCase());
      const matchFilter =
        filterStatus === 'all' ||
        (filterStatus === 'match' && r.status === 'MATCH') ||
        (filterStatus === 'variance' && r.status === 'VARIANCE');
      return matchSearch && matchFilter;
    });
  }, [result, searchTerm, filterStatus]);

  // Active Packing List Detail for Tab 2
  const activePlDetail: PackingListResult | undefined = useMemo(() => {
    if (!result || !selectedOrderForPl) return undefined;
    return result.packingLists.get(selectedOrderForPl);
  }, [result, selectedOrderForPl]);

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
            <div className="p-3.5 rounded-2xl bg-gradient-to-tr from-emerald-600 to-teal-600 text-white shadow-lg shadow-emerald-600/20">
              <Boxes className="w-8 h-8" />
            </div>
            <div>
              <div className="flex items-center gap-2.5 flex-wrap">
                <h1 className={`text-xl font-black ${isDark ? 'text-white' : 'text-slate-900'}`}>
                  AMANTE Outbound PL Generator
                </h1>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-emerald-100 text-emerald-800 border border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800">
                  {selectedCustomer} Hub
                </span>
                <span className="px-2.5 py-0.5 rounded-full text-[10px] font-black tracking-wider uppercase bg-teal-100 text-teal-800 border border-teal-300 dark:bg-teal-950/60 dark:text-teal-300 dark:border-teal-800">
                  Carton Grouping & Merging
                </span>
              </div>
              <p
                className={`text-xs mt-1 font-medium max-w-2xl leading-relaxed ${
                  isDark ? 'text-slate-400' : 'text-slate-500'
                }`}
              >
                Filters inventory pallets by Order Number, sorts by Carton & Part No, computes PL QTY and Cartons with merged cells, validates order variance, and exports individual Amante Packing Lists.
              </p>
            </div>
          </div>

          {/* Action Toolbar */}
          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={handleClearAll}
              className={`flex items-center gap-1.5 px-3.5 py-2.5 rounded-xl border text-xs font-bold transition cursor-pointer ${
                isDark
                  ? 'border-slate-800 bg-slate-800/80 hover:bg-rose-950/30 hover:border-rose-800/60 text-slate-300 hover:text-rose-300'
                  : 'border-slate-200 bg-slate-100 hover:bg-rose-50 hover:border-rose-300 text-slate-700 hover:text-rose-700'
              }`}
            >
              <Trash2 className="w-4 h-4 text-rose-500" />
              Clear Data
            </button>

            <button
              onClick={handleRunProcess}
              disabled={isProcessing || isExporting || inventoryItems.length === 0}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-xl font-black text-xs text-white shadow-md transition-all ${
                isProcessing || isExporting || inventoryItems.length === 0
                  ? 'bg-slate-500 cursor-not-allowed opacity-60 pointer-events-none'
                  : 'bg-gradient-to-r from-emerald-600 via-teal-600 to-emerald-700 hover:from-emerald-500 hover:to-teal-500 active:scale-95 shadow-emerald-600/25 cursor-pointer'
              }`}
            >
              {isProcessing ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin text-white" />
                  Generating PLs...
                </>
              ) : (
                <>
                  <Layers className="w-4 h-4 fill-white" />
                  Generate Packing Lists
                </>
              )}
            </button>

            {result && result.packingLists.size > 0 && (
              <>
                <button
                  onClick={handleExportAllZip}
                  disabled={isExporting || isProcessing}
                  className={`flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black text-white shadow-md transition-all shadow-teal-600/20 ${
                    isExporting || isProcessing
                      ? 'bg-teal-800/60 cursor-not-allowed opacity-60 pointer-events-none'
                      : 'bg-teal-600 hover:bg-teal-500 active:scale-95 cursor-pointer'
                  }`}
                >
                  {isExporting ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Archive className="w-4 h-4" />}
                  <span>{isExporting ? 'Packaging ZIP...' : 'Download All PLs (ZIP)'}</span>
                </button>

                <button
                  onClick={handleExportSummaryExcel}
                  disabled={isExporting || isProcessing}
                  className={`flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-black text-white shadow-md transition-all border border-slate-700 ${
                    isExporting || isProcessing
                      ? 'bg-slate-800/60 cursor-not-allowed opacity-60 pointer-events-none'
                      : 'bg-slate-800 hover:bg-slate-700 active:scale-95 cursor-pointer'
                  }`}
                >
                  {isExporting ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Download className="w-4 h-4 text-emerald-400" />}
                  <span>{isExporting ? 'Exporting...' : 'Export Summary'}</span>
                </button>

                <button
                  onClick={handleCopyEmail}
                  className={`flex items-center gap-2 px-3.5 py-2.5 rounded-xl border text-xs font-bold transition-all cursor-pointer ${
                    copySuccess
                      ? 'bg-emerald-500 border-emerald-600 text-white'
                      : isDark
                      ? 'border-slate-700 bg-slate-800 hover:bg-slate-700 text-slate-200'
                      : 'border-slate-300 bg-slate-100 hover:bg-slate-200 text-slate-700'
                  }`}
                >
                  {copySuccess ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4 text-teal-400" />}
                  {copySuccess ? 'Copied!' : 'Copy Email'}
                </button>
              </>
            )}
          </div>
        </div>

        {/* =====================================================================
            INPUT PANELS: INVENTORY (INV) & ORDERS (SUMMARY)
            ===================================================================== */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 mt-6">
          {/* Panel 1: HJ Inventory File Upload (6 cols) */}
          <div
            className={`lg:col-span-6 border-2 rounded-2xl p-4 transition-all ${
              inventoryItems.length > 0
                ? isDark
                  ? 'bg-emerald-950/20 border-emerald-800/80'
                  : 'bg-emerald-50/40 border-emerald-300'
                : isDark
                ? 'bg-slate-900/50 border-slate-800'
                : 'bg-slate-50/70 border-slate-200'
            }`}
          >
            <div className="flex items-center justify-between mb-2">
              <span className="text-[11px] font-black uppercase tracking-wider text-emerald-600 dark:text-emerald-400 flex items-center gap-1.5">
                <FileSpreadsheet className="w-3.5 h-3.5" />
                1. HJ Inventory Source (INV Sheet)
              </span>
              {inventoryItems.length > 0 && (
                <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300">
                  {inventoryItems.length} lines | {detectedOrders.length} orders
                </span>
              )}
            </div>

            <p className="text-[11px] text-slate-500 mb-3">
              Upload the HJ Inventory report with Pallet/Ctn details (Col C), GTINs (Col F), Description (Col G), and PCS (Col I).
            </p>

            <label className="flex items-center justify-center gap-2 px-3 py-2.5 rounded-xl border border-dashed border-emerald-400 dark:border-emerald-700 bg-white/60 dark:bg-slate-900/60 hover:bg-emerald-50/80 text-xs font-bold text-emerald-700 dark:text-emerald-300 cursor-pointer transition-all">
              <UploadCloud className="w-4 h-4" />
              {inventoryItems.length > 0 ? 'Replace Inventory File' : 'Select HJ Inventory Excel / CSV'}
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleInventoryUpload}
                className="hidden"
              />
            </label>

            {invFileName && (
              <div className="mt-3 flex items-center justify-between text-[11px] py-1.5 px-2.5 rounded-lg bg-white/80 dark:bg-slate-800/80 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 font-medium">
                <span className="truncate max-w-[280px] font-mono">{invFileName}</span>
                <button
                  onClick={() => {
                    setInventoryItems([]);
                    setInvFileName('');
                    setDetectedOrders([]);
                  }}
                  className="text-slate-400 hover:text-rose-500 cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            )}
          </div>

          {/* Panel 2: Summary Orders Input (6 cols) */}
          <div
            className={`lg:col-span-6 border-2 rounded-2xl p-4 transition-all ${
              summaryOrders.length > 0
                ? isDark
                  ? 'bg-teal-950/20 border-teal-800/80'
                  : 'bg-teal-50/40 border-teal-300'
                : isDark
                ? 'bg-slate-900/50 border-slate-800'
                : 'bg-slate-50/70 border-slate-200'
            }`}
          >
            <div className="flex items-center justify-between mb-2">
              <span className="text-[11px] font-black uppercase tracking-wider text-teal-600 dark:text-teal-400 flex items-center gap-1.5">
                <PackageCheck className="w-3.5 h-3.5" />
                2. Target Orders & Pick QTY (SUMMARY)
              </span>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => setInputMode('paste')}
                  className={`px-2 py-0.5 rounded text-[10px] font-bold cursor-pointer transition ${
                    inputMode === 'paste'
                      ? 'bg-teal-600 text-white'
                      : 'text-slate-500 hover:text-slate-800 dark:hover:text-slate-300'
                  }`}
                >
                  📋 Paste 2 Cols
                </button>
                <button
                  type="button"
                  onClick={() => setInputMode('manual')}
                  className={`px-2 py-0.5 rounded text-[10px] font-bold cursor-pointer transition ${
                    inputMode === 'manual'
                      ? 'bg-teal-600 text-white'
                      : 'text-slate-500 hover:text-slate-800 dark:hover:text-slate-300'
                  }`}
                >
                  ➕ Quick Add
                </button>
                <button
                  type="button"
                  onClick={() => setInputMode('detected')}
                  className={`px-2 py-0.5 rounded text-[10px] font-bold cursor-pointer transition ${
                    inputMode === 'detected'
                      ? 'bg-teal-600 text-white'
                      : 'text-slate-500 hover:text-slate-800 dark:hover:text-slate-300'
                  }`}
                >
                  📦 From INV ({detectedOrders.length})
                </button>
                <button
                  type="button"
                  onClick={() => setInputMode('file')}
                  className={`px-2 py-0.5 rounded text-[10px] font-bold cursor-pointer transition ${
                    inputMode === 'file'
                      ? 'bg-teal-600 text-white'
                      : 'text-slate-500 hover:text-slate-800 dark:hover:text-slate-300'
                  }`}
                >
                  📁 File
                </button>
              </div>
            </div>

            {/* Mode 1: Paste 2 Columns directly from Excel */}
            {inputMode === 'paste' && (
              <div className="space-y-2">
                <p className="text-[11px] text-slate-500">
                  Copy 2 columns from Excel: <strong>[ORDER NO]</strong> and <strong>[PICK QTY]</strong> and paste here:
                </p>
                <textarea
                  rows={3}
                  placeholder={`Paste directly from Excel (e.g.):\nSL159673\t150\nSL159674\t80\nSL159675\t220\n(Or comma separated: SL159673, 150)`}
                  value={ordersInputText}
                  onChange={(e) => setOrdersInputText(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-xs rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white font-mono"
                />
                <div className="flex items-center justify-between">
                  <button
                    type="button"
                    onClick={handleApplyPastedOrders}
                    className="px-3 py-1.5 rounded-lg bg-teal-600 hover:bg-teal-500 text-white text-xs font-bold cursor-pointer shadow-xs"
                  >
                    Apply Pasted Orders & QTY
                  </button>
                  <button
                    type="button"
                    onClick={handleInsertSamplePastedData}
                    className="text-[11px] text-teal-600 hover:underline cursor-pointer"
                  >
                    Insert 2-Col Sample
                  </button>
                </div>
              </div>
            )}

            {/* Mode 2: Quick Add Single Order & Qty */}
            {inputMode === 'manual' && (
              <div className="space-y-2">
                <p className="text-[11px] text-slate-500">
                  Add an individual order with its target Pick Quantity:
                </p>
                <div className="flex items-center gap-2">
                  <input
                    type="text"
                    placeholder="Order No (e.g. SL159673)"
                    value={singleOrderNo}
                    onChange={(e) => setSingleOrderNo(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') handleAddSingleOrder();
                    }}
                    className="flex-1 px-2.5 py-1.5 text-xs rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white font-mono"
                  />
                  <input
                    type="number"
                    min="0"
                    placeholder="Pick Qty (e.g. 150)"
                    value={singlePickQty}
                    onChange={(e) => setSinglePickQty(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') handleAddSingleOrder();
                    }}
                    className="w-32 px-2.5 py-1.5 text-xs rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white font-mono"
                  />
                  <button
                    type="button"
                    onClick={handleAddSingleOrder}
                    className="px-3.5 py-1.5 rounded-xl bg-teal-600 hover:bg-teal-500 text-white text-xs font-bold cursor-pointer shadow-xs shrink-0"
                  >
                    + Add
                  </button>
                </div>
              </div>
            )}

            {/* Mode 3: Detected Orders from Inventory */}
            {inputMode === 'detected' && (
              <div>
                <p className="text-[11px] text-slate-500 mb-2">
                  Auto-populated {detectedOrders.length} orders found inside the uploaded inventory report.
                </p>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={handleUseDetectedOrders}
                    disabled={detectedOrders.length === 0}
                    className="px-3 py-1.5 rounded-lg bg-teal-600 hover:bg-teal-500 text-white text-xs font-bold cursor-pointer disabled:opacity-50"
                  >
                    Load All {detectedOrders.length} Orders
                  </button>
                  <span className="text-[11px] text-slate-500">
                    {summaryOrders.length} orders currently queued.
                  </span>
                </div>
              </div>
            )}

            {/* Mode 4: Upload File */}
            {inputMode === 'file' && (
              <div>
                <label className="flex items-center justify-center gap-2 px-3 py-2 rounded-xl border border-dashed border-teal-400 dark:border-teal-700 bg-white/60 dark:bg-slate-900/60 hover:bg-teal-50/80 text-xs font-bold text-teal-700 dark:text-teal-300 cursor-pointer transition-all">
                  <UploadCloud className="w-4 h-4" />
                  {ordersFileName || 'Upload Summary Excel / CSV (Col A: Order No, Col B: Qty)'}
                  <input
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleOrdersFileUpload}
                    className="hidden"
                  />
                </label>
              </div>
            )}

            {summaryOrders.length > 0 && (
              <div className="mt-3 pt-2 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] text-slate-500">
                <span>
                  Active Queue: <strong className="text-teal-600 dark:text-teal-400">{summaryOrders.length} Orders</strong>
                </span>
                <span className="font-mono font-bold text-slate-700 dark:text-slate-300">
                  Total Pick Qty: {totalExpectedPickQty.toLocaleString()} PCS
                </span>
              </div>
            )}
          </div>
        </div>

        {/* =====================================================================
            INTERACTIVE TARGET ORDERS & PICK QTY QUEUE TABLE
            Allows editing Pick Qty directly per order!
            ===================================================================== */}
        {summaryOrders.length > 0 && (
          <div className="mt-5 border-2 rounded-2xl overflow-hidden border-teal-500/30 bg-teal-950/10 dark:bg-slate-900/40 p-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-3 border-b border-teal-500/20">
              <div className="flex items-center gap-2 flex-wrap">
                <span className="text-xs font-black uppercase tracking-wider text-teal-800 dark:text-teal-300">
                  Target Orders & Pick QTY Queue ({summaryOrders.length} Orders)
                </span>
                <span className="text-[11px] font-mono font-bold px-2.5 py-0.5 rounded-full bg-teal-100 text-teal-800 dark:bg-teal-950 dark:text-teal-300 border border-teal-300">
                  Total Expected Pick Qty: {totalExpectedPickQty.toLocaleString()} PCS
                </span>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handlePreFillFromInventory}
                  disabled={inventoryItems.length === 0}
                  className="px-2.5 py-1 text-[11px] font-bold rounded-lg border border-teal-500/40 bg-teal-50 hover:bg-teal-100 dark:bg-teal-950/60 dark:hover:bg-teal-900 text-teal-700 dark:text-teal-300 transition cursor-pointer disabled:opacity-40"
                  title="Auto-fill expected Pick Qty matching Inventory items"
                >
                  ⚡ Auto-fill QTY from Inventory
                </button>
                <button
                  type="button"
                  onClick={() => setSummaryOrders([])}
                  className="px-2.5 py-1 text-[11px] font-bold rounded-lg border border-rose-300 bg-rose-50 hover:bg-rose-100 text-rose-700 dark:bg-rose-950/40 dark:text-rose-300 transition cursor-pointer"
                >
                  Clear Queue
                </button>
              </div>
            </div>

            {(() => {
              const totalQueuePages = Math.max(1, Math.ceil(summaryOrders.length / queuePageSize));
              const startIdx = (queuePage - 1) * queuePageSize;
              const paginatedQueue = summaryOrders.slice(startIdx, startIdx + queuePageSize);

              return (
                <>
                  <div className="overflow-x-auto max-h-[300px] overflow-y-auto mt-3">
                    <table className="w-full text-left text-xs border-collapse">
                      <thead>
                        <tr className="bg-teal-900/20 text-[10px] font-black uppercase text-slate-700 dark:text-slate-300 border-b border-slate-200 dark:border-slate-800">
                          <th className="p-2 w-10 text-center">#</th>
                          <th className="p-2">Order No</th>
                          <th className="p-2 text-right">Pick QTY (Expected)</th>
                          <th className="p-2 text-center">Inventory Match</th>
                          <th className="p-2 w-10 text-center">Action</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 dark:divide-slate-800/60">
                        {paginatedQueue.map((o, pIdx) => {
                          const idx = startIdx + pIdx;
                          const invPcs = inventoryMatchMap.get(o.orderNo.toUpperCase());
                          const hasInv = invPcs !== undefined;
                          const isQtyMatching =
                            o.expectedQty !== undefined && invPcs !== undefined && o.expectedQty === invPcs;

                          return (
                            <tr key={idx} className="hover:bg-slate-50 dark:hover:bg-slate-800/30">
                              <td className="p-2 text-center text-slate-400 font-mono text-[10px]">{idx + 1}</td>
                              <td className="p-2 font-mono font-bold text-slate-900 dark:text-white">
                                {o.orderNo}
                              </td>
                              <td className="p-2 text-right">
                                <div className="inline-flex items-center gap-1.5 justify-end">
                                  <input
                                    type="number"
                                    min="0"
                                    value={o.expectedQty ?? ''}
                                    placeholder="Enter Pick Qty..."
                                    onChange={(e) => handleUpdatePickQty(idx, e.target.value)}
                                    className="w-28 px-2 py-1 text-xs font-mono font-black rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-right text-slate-900 dark:text-white focus:ring-2 focus:ring-teal-500 focus:outline-none"
                                  />
                                  <span className="text-[10px] font-bold text-slate-400">PCS</span>
                                </div>
                              </td>
                              <td className="p-2 text-center">
                                {hasInv ? (
                                  <span
                                    className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-bold ${
                                      isQtyMatching
                                        ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300 border border-emerald-300'
                                        : 'bg-amber-100 text-amber-800 dark:bg-amber-950 dark:text-amber-300 border border-amber-300'
                                    }`}
                                  >
                                    {invPcs} PCS in INV
                                  </span>
                                ) : (
                                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-bold bg-slate-100 text-slate-500 dark:bg-slate-800 dark:text-slate-400">
                                    Not in INV
                                  </span>
                                )}
                              </td>
                              <td className="p-2 text-center">
                                <button
                                  type="button"
                                  onClick={() => handleDeleteOrder(idx)}
                                  className="p-1 text-slate-400 hover:text-rose-500 transition cursor-pointer"
                                  title="Remove order"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>

                  {totalQueuePages > 1 && (
                    <div className="flex items-center justify-between text-xs pt-3 mt-2 border-t border-teal-500/20 text-slate-500">
                      <span>
                        Showing {startIdx + 1} - {Math.min(startIdx + queuePageSize, summaryOrders.length)} of{' '}
                        {summaryOrders.length} orders
                      </span>
                      <div className="flex items-center gap-1.5 font-bold">
                        <button
                          type="button"
                          onClick={() => setQueuePage((p) => Math.max(1, p - 1))}
                          disabled={queuePage === 1}
                          className="px-2.5 py-1 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 disabled:opacity-40 cursor-pointer"
                        >
                          Prev
                        </button>
                        <span className="px-2 font-mono">
                          Page {queuePage} / {totalQueuePages}
                        </span>
                        <button
                          type="button"
                          onClick={() => setQueuePage((p) => Math.min(totalQueuePages, p + 1))}
                          disabled={queuePage === totalQueuePages}
                          className="px-2.5 py-1 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 disabled:opacity-40 cursor-pointer"
                        >
                          Next
                        </button>
                      </div>
                    </div>
                  )}
                </>
              );
            })()}
          </div>
        )}
      </div>

      {/* =====================================================================
          KPI METRIC SUMMARY CARDS
          ===================================================================== */}
      {result && (
        <div className="grid grid-cols-2 md:grid-cols-5 gap-4">
          {/* Card 1: Total Orders */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark ? 'bg-slate-900/80 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-slate-500">
              Orders Processed
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-slate-900 dark:text-white">
                {result.totalOrdersCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Orders</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">Reconciled in Summary</p>
          </div>

          {/* Card 2: Matches (0 Variance) */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark ? 'bg-emerald-950/20 border-emerald-800' : 'bg-emerald-50/50 border-emerald-300'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-emerald-700 dark:text-emerald-400">
              0 Variance (Match)
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-emerald-600 dark:text-emerald-400">
                {result.matchedCount}
              </span>
              <span className="text-xs font-bold text-emerald-700 dark:text-emerald-400">Orders</span>
            </div>
            <p className="text-[11px] text-emerald-600/80 dark:text-emerald-400/80 mt-1">
              Exact quantity match
            </p>
          </div>

          {/* Card 3: Variances */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              result.varianceCount > 0
                ? isDark
                  ? 'bg-rose-950/20 border-rose-800'
                  : 'bg-rose-50/50 border-rose-300'
                : isDark
                ? 'bg-slate-900/80 border-slate-800'
                : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span
              className={`text-[11px] font-black uppercase tracking-wider ${
                result.varianceCount > 0 ? 'text-rose-600 dark:text-rose-400' : 'text-slate-500'
              }`}
            >
              Variance Alerts
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span
                className={`text-2xl font-black ${
                  result.varianceCount > 0 ? 'text-rose-600 dark:text-rose-400' : 'text-slate-400'
                }`}
              >
                {result.varianceCount}
              </span>
              <span className="text-xs font-bold text-slate-500">Orders</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">Discrepancy detected</p>
          </div>

          {/* Card 4: Total Pieces */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark ? 'bg-slate-900/80 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-blue-600 dark:text-blue-400">
              Total Packed PCS
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-blue-600 dark:text-blue-400">
                {result.grandTotalPcs.toLocaleString()}
              </span>
              <span className="text-xs font-bold text-slate-500">Units</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">Total items in all PLs</p>
          </div>

          {/* Card 5: Total Cartons */}
          <div
            className={`border-2 rounded-2xl p-4 transition-all ${
              isDark ? 'bg-slate-900/80 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
            }`}
          >
            <span className="text-[11px] font-black uppercase tracking-wider text-amber-600 dark:text-amber-400">
              Total Dispatched CTN
            </span>
            <div className="mt-2 flex items-baseline gap-2">
              <span className="text-2xl font-black text-amber-600 dark:text-amber-400">
                {result.grandTotalCtn.toLocaleString()}
              </span>
              <span className="text-xs font-bold text-slate-500">Boxes</span>
            </div>
            <p className="text-[11px] text-slate-500 mt-1">Distinct merged cartons</p>
          </div>
        </div>
      )}

      {/* =====================================================================
          MAIN DISPLAY TABS: 1. SUMMARY SHEET | 2. PACKING LIST DETAIL
          ===================================================================== */}
      {result && (
        <div
          className={`border-2 rounded-3xl overflow-hidden transition-all ${
            isDark ? 'bg-slate-900/80 border-slate-800' : 'bg-white border-slate-200/90 shadow-sm'
          }`}
        >
          {/* Tab Selection Header */}
          <div className="p-4 border-b border-slate-200 dark:border-slate-800 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="flex items-center gap-2">
              <button
                onClick={() => setActiveTab('summary')}
                className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition cursor-pointer ${
                  activeTab === 'summary'
                    ? 'bg-emerald-600 text-white shadow-md shadow-emerald-600/20'
                    : isDark
                    ? 'bg-slate-800 text-slate-300 hover:bg-slate-700'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                <FileSpreadsheet className="w-4 h-4" />
                SUMMARY Sheet ({result.summaryRows.length})
              </button>

              <button
                onClick={() => setActiveTab('pl_detail')}
                className={`flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-black transition cursor-pointer ${
                  activeTab === 'pl_detail'
                    ? 'bg-teal-600 text-white shadow-md shadow-teal-600/20'
                    : isDark
                    ? 'bg-slate-800 text-slate-300 hover:bg-slate-700'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                <Boxes className="w-4 h-4" />
                PACKING LIST Viewer
                {selectedOrderForPl && (
                  <span className="px-1.5 py-0.5 rounded text-[10px] bg-white/20">
                    {selectedOrderForPl}
                  </span>
                )}
              </button>
            </div>

            {/* Filter & Search Bar */}
            {activeTab === 'summary' && (
              <div className="flex items-center gap-2 flex-wrap">
                <div className="relative">
                  <Search className="w-3.5 h-3.5 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                  <input
                    type="text"
                    placeholder="Search Order Number..."
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    className="pl-8 pr-3 py-1.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-medium focus:outline-none focus:ring-2 focus:ring-emerald-500 w-48 text-slate-900 dark:text-white"
                  />
                </div>

                <div className="flex items-center gap-1 bg-slate-100 dark:bg-slate-800 p-1 rounded-xl">
                  <button
                    onClick={() => setFilterStatus('all')}
                    className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                      filterStatus === 'all'
                        ? 'bg-white dark:bg-slate-700 shadow-xs text-slate-900 dark:text-white'
                        : 'text-slate-500'
                    }`}
                  >
                    All ({result.summaryRows.length})
                  </button>
                  <button
                    onClick={() => setFilterStatus('match')}
                    className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                      filterStatus === 'match'
                        ? 'bg-emerald-500 text-white shadow-xs'
                        : 'text-emerald-600 dark:text-emerald-400'
                    }`}
                  >
                    Match ({result.matchedCount})
                  </button>
                  <button
                    onClick={() => setFilterStatus('variance')}
                    className={`px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer ${
                      filterStatus === 'variance'
                        ? 'bg-rose-500 text-white shadow-xs'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    Variance ({result.varianceCount})
                  </button>
                </div>
              </div>
            )}

            {activeTab === 'pl_detail' && (
              <div className="flex items-center gap-2">
                <span className="text-xs font-bold text-slate-500">Select Order:</span>
                <select
                  value={selectedOrderForPl}
                  onChange={(e) => setSelectedOrderForPl(e.target.value)}
                  className="px-3 py-1.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-bold text-slate-900 dark:text-white font-mono"
                >
                  {Array.from(result.packingLists.keys()).map((orderNo) => (
                    <option key={orderNo} value={orderNo}>
                      {orderNo} ({result.packingLists.get(orderNo)?.plTotalQty} PCS / {result.packingLists.get(orderNo)?.plTotalCtn} CTN)
                    </option>
                  ))}
                </select>

                {selectedOrderForPl && (
                  <button
                    onClick={() => handleExportSinglePl(selectedOrderForPl)}
                    className="flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-black transition cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Download This PL
                  </button>
                )}
              </div>
            )}
          </div>

          {/* TAB 1: SUMMARY TABLE (Matching Image 1) */}
          {activeTab === 'summary' && (
            <div className="overflow-x-auto max-h-[600px] overflow-y-auto">
              <table className="w-full text-left text-xs border-collapse">
                <thead className="sticky top-0 z-10">
                  <tr className="text-[11px] font-black text-slate-900 border-b border-slate-300">
                    <th className="p-3 bg-[#A9D08E] border-r border-[#84A96C]">ORDER NO</th>
                    <th className="p-3 bg-[#A9D08E] border-r border-[#84A96C] text-right">QTY</th>
                    <th className="p-3 bg-[#A9D08E] border-r border-[#84A96C] text-right">PL QTY</th>
                    <th className="p-3 bg-[#A9D08E] border-r border-[#84A96C] text-center">PL CTN</th>
                    <th className="p-3 bg-white dark:bg-slate-800 border-r border-slate-300 text-right text-slate-900 dark:text-white">VARIANCE</th>
                    <th className="p-3 bg-white dark:bg-slate-800 text-center text-slate-900 dark:text-white">STATUS</th>
                    <th className="p-3 bg-slate-100 dark:bg-slate-800 text-center text-slate-600 dark:text-slate-300">ACTIONS</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-medium">
                  {filteredSummaryRows.map((r, idx) => {
                    const isMatch = r.status === 'MATCH';
                    const isNotFound = r.status === 'NOT FOUND';

                    return (
                      <tr
                        key={idx}
                        className={`hover:bg-slate-50 dark:hover:bg-slate-800/40 transition-colors ${
                          !isMatch
                            ? 'bg-rose-50/30 dark:bg-rose-950/10'
                            : 'bg-white dark:bg-slate-900/20'
                        }`}
                      >
                        <td className="p-3 font-mono font-black text-slate-900 dark:text-white">
                          {r.orderNo}
                        </td>
                        <td className="p-3 font-mono text-right text-slate-700 dark:text-slate-300 font-bold">
                          {r.expectedQty.toLocaleString()}
                        </td>
                        <td className="p-3 font-mono text-right text-emerald-700 dark:text-emerald-400 font-black">
                          {r.plQty.toLocaleString()}
                        </td>
                        <td className="p-3 font-mono text-center text-amber-700 dark:text-amber-400 font-black">
                          {r.plCtn}
                        </td>
                        <td className="p-3 font-mono text-right font-black">
                          <span
                            className={
                              r.variance !== 0
                                ? 'text-rose-600 dark:text-rose-400'
                                : 'text-slate-400 dark:text-slate-500'
                            }
                          >
                            {r.variance}
                          </span>
                        </td>
                        <td className="p-3 text-center">
                          <span
                            className={`inline-block px-2.5 py-0.5 rounded-full text-[10px] font-black ${
                              isMatch
                                ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300 border border-emerald-300'
                                : isNotFound
                                ? 'bg-slate-200 text-slate-700 dark:bg-slate-800 dark:text-slate-300'
                                : 'bg-rose-100 text-rose-800 dark:bg-rose-950 dark:text-rose-300 border border-rose-300'
                            }`}
                          >
                            {r.status}
                          </span>
                        </td>
                        <td className="p-3 text-center">
                          <div className="flex items-center justify-center gap-1.5">
                            <button
                              onClick={() => {
                                setSelectedOrderForPl(r.orderNo);
                                setActiveTab('pl_detail');
                              }}
                              disabled={r.plQty === 0}
                              className="px-2 py-1 rounded-md bg-teal-50 hover:bg-teal-100 dark:bg-teal-950/40 text-teal-700 dark:text-teal-300 text-[10px] font-bold transition cursor-pointer disabled:opacity-30"
                              title="View Packing List details"
                            >
                              View PL
                            </button>
                            <button
                              onClick={() => handleExportSinglePl(r.orderNo)}
                              disabled={r.plQty === 0}
                              className="p-1 rounded-md bg-slate-100 hover:bg-emerald-50 dark:bg-slate-800 text-slate-600 hover:text-emerald-600 dark:text-slate-300 transition cursor-pointer disabled:opacity-30"
                              title="Export this packing list file"
                            >
                              <Download className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}

          {/* TAB 2: PACKING LIST DETAIL VIEWER (Matching VBA Layout) */}
          {activeTab === 'pl_detail' && (
            <div className="p-5 space-y-4">
              {activePlDetail ? (
                <div>
                  {/* VBA Header Row Simulation */}
                  <div className="flex items-center justify-between p-3 rounded-xl bg-slate-100 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 mb-3">
                    <div className="flex items-center gap-2">
                      <span className="font-mono text-base font-black text-slate-900 dark:text-white">
                        {activePlDetail.orderNo} -
                      </span>
                      <span className="text-xs text-slate-500 font-medium">
                        (AMANTE PACKING LIST)
                      </span>
                    </div>
                    <span className="text-xs font-mono text-slate-500">
                      {activePlDetail.timestamp}
                    </span>
                  </div>

                  {/* Packing List Lines Table */}
                  <div className="overflow-x-auto border rounded-2xl border-slate-200 dark:border-slate-800">
                    <table className="w-full text-left text-xs border-collapse">
                      <thead>
                        <tr className="bg-slate-100 dark:bg-slate-800 text-[11px] font-black text-slate-800 dark:text-slate-200 border-b border-slate-200 dark:border-slate-700">
                          <th className="p-2.5">Order No</th>
                          <th className="p-2.5">Ctn No</th>
                          <th className="p-2.5">Description</th>
                          <th className="p-2.5 text-center">Part No</th>
                          <th className="p-2.5 text-center">Size</th>
                          <th className="p-2.5 text-right">PCS</th>
                          <th className="p-2.5 text-center">CTN</th>
                          <th className="p-2.5 text-center">GTIN</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 dark:divide-slate-800 font-medium">
                        {activePlDetail.lines.map((line, idx) => (
                          <tr
                            key={idx}
                            className="hover:bg-slate-50 dark:hover:bg-slate-800/40 transition-colors"
                          >
                            <td className="p-2.5 font-mono text-slate-600 dark:text-slate-400">
                              {line.orderNo}
                            </td>
                            <td className="p-2.5 font-mono font-bold text-amber-700 dark:text-amber-400">
                              {line.ctnNo}
                            </td>
                            <td className="p-2.5 text-slate-800 dark:text-slate-200">
                              {line.description}
                            </td>
                            <td className="p-2.5 font-mono text-center text-slate-700 dark:text-slate-300">
                              {line.partNo}
                            </td>
                            <td className="p-2.5 font-mono text-center text-slate-700 dark:text-slate-300">
                              {line.size}
                            </td>
                            <td className="p-2.5 font-mono text-right font-bold text-emerald-700 dark:text-emerald-400">
                              {line.pcs.toLocaleString()}
                            </td>
                            <td className="p-2.5 font-mono text-center font-bold text-slate-700 dark:text-slate-300">
                              {line.ctn}
                            </td>
                            <td className="p-2.5 font-mono text-center text-slate-500 text-[11px]">
                              {line.gtin}
                            </td>
                          </tr>
                        ))}

                        {/* Total Row matching VBA */}
                        <tr className="bg-slate-50 dark:bg-slate-800/80 font-black border-t-2 border-slate-300 dark:border-slate-700">
                          <td colSpan={5} className="p-2.5 text-right uppercase text-[11px] text-slate-600 dark:text-slate-400">
                            Total
                          </td>
                          <td className="p-2.5 font-mono text-right text-sm text-emerald-700 dark:text-emerald-400">
                            {activePlDetail.plTotalQty.toLocaleString()}
                          </td>
                          <td className="p-2.5 font-mono text-center text-sm text-amber-700 dark:text-amber-400">
                            {activePlDetail.plTotalCtn}
                          </td>
                          <td className="p-2.5"></td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                </div>
              ) : (
                <div className="p-8 text-center text-slate-500">
                  Please select an Order from the dropdown above to view its Packing List details.
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
