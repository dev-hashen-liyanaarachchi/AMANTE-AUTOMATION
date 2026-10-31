/**
 * ============================================================================
 * MODULE: ECOM GDN & Reconciliation Engine (Amante Customer)
 * PURPOSE: Reconciles Uniware Sales Orders with Outbound Load scans, detects
 *          variances, generates Uniware Upload CSV, and summarizes dispatch stats.
 * PORTED FROM: VBA ImportAndReconcileReports, ExportReports, ClearAllSheets
 * ============================================================================
 */

import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';

export interface OutboundOrderMapping {
  orderNo: string;
  trackingNo: string;
}

export interface ReconRow {
  loadId: string;
  courier: string;
  orderNo: string;
  sku: string;
  invoiceCode: string;
  packageCode: string;
  loadQty: number;
  salesQty: number;
  variance: number;
  status: 'OK' | 'Issue';
  timestamp: string;
}

export interface UniwareUploadRow {
  packageCode: string;
  shippingProvider: string;
  shippingMethod: string;
  trackingNumber: string;
}

export interface SummaryRow {
  date: string;
  pickId: string;
  reqPCS: number;
  reqOrders: number;
  dispPCS: number;
  dispOrders: number;
  status: 'No Issue' | 'Issue';
}

export interface EcomGdnProcessResult {
  cleanedSalesRows: any[][];
  cleanedLoadRows: any[][];
  reconRows: ReconRow[];
  uniwareRows: UniwareUploadRow[];
  summaryRows: SummaryRow[];
  kpis: {
    totalTargetOrders: number;
    matchedSalesOrders: number;
    matchedSalesUnits: number;
    matchedLoadRecords: number;
    dispatchedUnits: number;
    reconOkCount: number;
    reconIssueCount: number;
    totalVariance: number;
  };
  timestamp: string;
}

// Clean text helper
export function cleanString(val: any): string {
  if (val === undefined || val === null) return '';
  return String(val).trim();
}

// Clean number helper
export function cleanNumber(val: any): number {
  if (val === undefined || val === null || val === '') return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val).replace(/,/g, '').trim();
  const n = parseFloat(cleaned);
  return isNaN(n) ? 0 : n;
}

// Strip "AMANTE-" prefix if present
export function stripAmantePrefix(orderNo: string): string {
  const trimmed = cleanString(orderNo);
  if (trimmed.toUpperCase().startsWith('AMANTE-')) {
    return trimmed.substring(7).trim();
  }
  return trimmed;
}

// Clean SKU (extract before '_' if present)
export function extractCleanSku(rawSku: string): string {
  const trimmed = cleanString(rawSku);
  if (trimmed.includes('_')) {
    return trimmed.split('_')[0].trim();
  }
  return trimmed;
}

// Format timestamp: "yyyy-mm-dd hh-mm-ss AM/PM"
export function formatDateTime(d: Date = new Date()): string {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  let hh = d.getHours();
  const min = String(d.getMinutes()).padStart(2, '0');
  const ss = String(d.getSeconds()).padStart(2, '0');
  const ampm = hh >= 12 ? 'PM' : 'AM';
  hh = hh % 12;
  hh = hh ? hh : 12;
  const hhStr = String(hh).padStart(2, '0');
  return `${yyyy}-${mm}-${dd} ${hhStr}-${min}-${ss} ${ampm}`;
}

export function formatDateShort(d: Date = new Date()): string {
  const m = d.getMonth() + 1;
  const day = d.getDate();
  const y = d.getFullYear();
  return `${m}/${day}/${y}`;
}

/**
 * Read Excel or CSV file buffer to 2D array
 */
export async function parseFileTo2DArray(file: File): Promise<any[][]> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true, raw: false });
  const sheetName = wb.SheetNames[0];
  if (!sheetName) return [];
  const ws = wb.Sheets[sheetName];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }) as any[][];
}

/**
 * Merge multiple 2D arrays (headers from first file, row 1+ from subsequent files)
 */
export function combine2DArrays(filesData: any[][][]): any[][] {
  if (filesData.length === 0) return [];
  const combined: any[][] = [];
  filesData.forEach((rows, fileIdx) => {
    if (rows.length === 0) return;
    if (fileIdx === 0) {
      rows.forEach((r) => combined.push(r));
    } else {
      // Append row 1+ (skip header)
      for (let r = 1; r < rows.length; r++) {
        combined.push(rows[r]);
      }
    }
  });
  return combined;
}

/**
 * Parse Outbound Orders from 2D array or text input
 */
export function parseOutboundOrdersInput(
  rawRows?: any[][],
  rawText?: string
): OutboundOrderMapping[] {
  const result: OutboundOrderMapping[] = [];
  const seen = new Set<string>();

  // Parse from 2D Array if provided
  if (rawRows && rawRows.length > 0) {
    // Detect if row 0 is a header
    let startRow = 0;
    const firstColA = cleanString(rawRows[0][0]).toLowerCase();
    if (
      firstColA.includes('order') ||
      firstColA.includes('outbound') ||
      firstColA === 'po' ||
      firstColA === 'pono'
    ) {
      startRow = 1;
    }

    for (let r = startRow; r < rawRows.length; r++) {
      const row = rawRows[r];
      if (!row) continue;
      const oNo = stripAmantePrefix(cleanString(row[0]));
      const tNo = cleanString(row[1]);
      if (oNo && !seen.has(oNo.toUpperCase())) {
        seen.add(oNo.toUpperCase());
        result.push({ orderNo: oNo, trackingNo: tNo });
      }
    }
  }

  // Parse from raw text if provided
  if (rawText && rawText.trim()) {
    const lines = rawText.split(/\r?\n/);
    lines.forEach((line) => {
      const trimmed = line.trim();
      if (!trimmed) return;
      // Split by tab, comma, semicolon, or whitespace
      let parts = trimmed.split(/[\t,;]+/);
      if (parts.length === 1 && (trimmed.includes(' ') || trimmed.includes('\t'))) {
        parts = trimmed.split(/\s+/);
      }
      const oNo = stripAmantePrefix(cleanString(parts[0]));
      const tNo = cleanString(parts.slice(1).join(' ') || '');
      if (oNo && !seen.has(oNo.toUpperCase())) {
        seen.add(oNo.toUpperCase());
        result.push({ orderNo: oNo, trackingNo: tNo });
      }
    });
  }

  return result;
}

/**
 * Parse Summary Sheet from 2D Array (Pick IDs, Req PCS, Req Orders)
 */
export function parseSummarySheetInput(rawRows: any[][]): {
  pickId: string;
  reqPCS: number;
  reqOrders: number;
}[] {
  const result: { pickId: string; reqPCS: number; reqOrders: number }[] = [];
  if (!rawRows || rawRows.length < 2) return result;

  // Row 1 to lastRow
  for (let r = 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row) continue;
    // Col B (index 1) is Pick ID
    const pickId = cleanString(row[1]);
    if (pickId && !pickId.toLowerCase().includes('total')) {
      const reqPCS = cleanNumber(row[2]); // Col C (index 2)
      const reqOrders = cleanNumber(row[3]); // Col D (index 3)
      result.push({ pickId, reqPCS, reqOrders });
    }
  }

  return result;
}

/**
 * ============================================================================
 * CORE RECONCILIATION ENGINE
 * Matching VBA Sub ImportAndReconcileReports
 * ============================================================================
 */
export function executeImportAndReconcile(
  salesOrderRows: any[][],
  loadRows: any[][],
  outboundMappings: OutboundOrderMapping[],
  userSummaryTemplate?: { pickId: string; reqPCS: number; reqOrders: number }[]
): EcomGdnProcessResult {
  if (salesOrderRows.length < 2) {
    throw new Error('Sales Order sheet is empty or missing data rows.');
  }
  if (loadRows.length < 2) {
    throw new Error('Load sheet (Outbound Reports) is empty or missing data rows.');
  }
  if (outboundMappings.length === 0) {
    throw new Error('No Outbound Orders provided. Please load or paste Outbound Orders.');
  }

  // 1. Build Outbound Orders Dictionary & Tracking Dictionary
  const dictOutbound = new Set<string>();
  const dictTracking: Record<string, string> = {};

  outboundMappings.forEach((m) => {
    const cleanO = stripAmantePrefix(m.orderNo).toUpperCase();
    if (cleanO) {
      dictOutbound.add(cleanO);
      if (m.trackingNo) {
        dictTracking[cleanO] = cleanString(m.trackingNo);
      }
    }
  });

  // 2. Discover Column Indices for Sales Order
  // Priority: Col B (1) = Display Order Code, Col L (11) = Invoice Code, Col AO (40) = Item SKU Code, Col CQ (94) = Shipping Package Code
  const salesHeaders = salesOrderRows[0].map((h) => cleanString(h).toLowerCase());
  let salesOrderCol = -1;
  let salesInvoiceCol = -1;
  let salesSkuCol = -1;
  let salesPackageCol = -1;

  // Pass 1: Exact matches
  salesHeaders.forEach((h, idx) => {
    if (h === 'display order code' || h === 'display order number' || h === 'display order no') {
      salesOrderCol = idx;
    } else if (h === 'invoice code' || h === 'invoice number' || h === 'invoice no') {
      salesInvoiceCol = idx;
    } else if (h === 'item sku code' || h === 'item sku') {
      salesSkuCol = idx;
    } else if (h === 'shipping package code' || h === 'package code' || h === 'package no') {
      salesPackageCol = idx;
    }
  });

  // Pass 2: Fallback matches
  if (salesOrderCol === -1) {
    salesHeaders.forEach((h, idx) => {
      if (h === 'order number' || h === 'order no' || h.includes('display order')) {
        salesOrderCol = idx;
      }
    });
  }
  if (salesOrderCol === -1) {
    salesHeaders.forEach((h, idx) => {
      if (h === 'sale order code' || h === 'sales order no') {
        salesOrderCol = idx;
      }
    });
  }
  if (salesSkuCol === -1) {
    salesHeaders.forEach((h, idx) => {
      if (h === 'sku' || (h.includes('sku') && !h.includes('require') && !h.includes('bundle') && !h.includes('name')) || h === 'sales part no') {
        salesSkuCol = idx;
      }
    });
  }
  if (salesInvoiceCol === -1) {
    salesHeaders.forEach((h, idx) => {
      if (h.includes('invoice code') || h.includes('invoice')) {
        salesInvoiceCol = idx;
      }
    });
  }
  if (salesPackageCol === -1) {
    salesHeaders.forEach((h, idx) => {
      if (h.includes('shipping package') || h.includes('package code')) {
        salesPackageCol = idx;
      }
    });
  }

  // Positional fallback defaults matching standard Uniware templates
  if (salesOrderCol === -1) salesOrderCol = 1; // Col B: Display Order Code
  if (salesInvoiceCol === -1) salesInvoiceCol = 11; // Col L: Invoice Code
  if (salesSkuCol === -1) salesSkuCol = 40; // Col AO: Item SKU Code (or 38 in older CSV)
  if (salesPackageCol === -1) salesPackageCol = 94; // Col CQ: Shipping Package Code

  // 3. Clean Sales Order Sheet: Keep matching outbound rows & add "Qty" = 1 column
  const cleanedSalesRows: any[][] = [];
  const salesHeaderRowWithQty = [...salesOrderRows[0], 'Qty'];
  cleanedSalesRows.push(salesHeaderRowWithQty);

  const dictInvoiceCode: Record<string, string> = {};
  const dictPackageCode: Record<string, string> = {};

  // Map of (orderNo|cleanSku) -> { orderNo, cleanSku, sQty }
  const salesAggMap = new Map<string, { orderNo: string; cleanSku: string; sQty: number }>();

  let matchedSalesUnits = 0;
  const matchedSalesOrderNos = new Set<string>();

  for (let r = 1; r < salesOrderRows.length; r++) {
    const row = salesOrderRows[r];
    if (!row) continue;

    const rawOrder = cleanString(row[salesOrderCol]);
    const cleanOrder = stripAmantePrefix(rawOrder);
    const upperOrder = cleanOrder.toUpperCase();

    // Check if order exists in Outbound Orders (or if no filter, match all)
    if (dictOutbound.size === 0 || dictOutbound.has(upperOrder)) {
      matchedSalesOrderNos.add(upperOrder);
      matchedSalesUnits++;

      // Append row with Qty = 1
      cleanedSalesRows.push([...row, 1]);

      // Cache invoice & package codes
      if (!dictInvoiceCode[cleanOrder]) {
        dictInvoiceCode[cleanOrder] = cleanString(row[salesInvoiceCol]);
      }
      if (!dictPackageCode[cleanOrder]) {
        dictPackageCode[cleanOrder] = cleanString(row[salesPackageCol]);
      }

      // Extract clean SKU
      let rawSku = cleanString(row[salesSkuCol]);
      if (!rawSku && salesOrderRows[0].length > 38) {
        rawSku = cleanString(row[38]) || cleanString(row[40]);
      }
      const cleanSku = extractCleanSku(rawSku);

      if (cleanOrder) {
        const key = cleanSku ? `${cleanOrder}|${cleanSku}` : cleanOrder;
        const existing = salesAggMap.get(key);
        if (existing) {
          existing.sQty += 1;
        } else {
          salesAggMap.set(key, { orderNo: cleanOrder, cleanSku, sQty: 1 });
        }
      }
    }
  }

  // 4. Discover Column Indices for Load Sheet
  // In new 29-col report: Loaded Qty is Col R (idx 17), Color/SKU is Col S (idx 18)
  // In old 23-col report: Loaded Qty is Col L (idx 11), Color/SKU is Col M (idx 12)
  const loadHeaders = loadRows[0].map((h) => cleanString(h).toLowerCase());
  let loadPickIdCol = -1;
  let loadOrderCol = -1;
  let loadSkuCol = -1;
  let loadQtyCol = -1;

  // Pass 1: Exact matches
  loadHeaders.forEach((h, idx) => {
    if (h.includes('pick') || h === 'load id' || h === 'pick id') {
      loadPickIdCol = idx;
    } else if (h === 'order number' || h === 'order no' || h === 'customer po' || h === 'cust po number') {
      loadOrderCol = idx;
    } else if (h === 'color' || h === 'item sku code' || h === 'clean sku' || h === 'sku') {
      loadSkuCol = idx;
    } else if (h === 'loaded qty' || h === 'load qty' || (h.includes('loaded') && h.includes('qty'))) {
      loadQtyCol = idx;
    }
  });

  // Pass 2: Fallbacks
  if (loadSkuCol === -1) {
    loadHeaders.forEach((h, idx) => {
      if (h.includes('color') || h.includes('sku') || h.includes('part no')) {
        loadSkuCol = idx;
      }
    });
  }
  if (loadQtyCol === -1) {
    loadHeaders.forEach((h, idx) => {
      if (h === 'planned qty' || h.includes('qty')) {
        loadQtyCol = idx;
      }
    });
  }
  if (loadOrderCol === -1) {
    loadHeaders.forEach((h, idx) => {
      if (h.includes('order') || h.includes('po')) {
        loadOrderCol = idx;
      }
    });
  }

  // Positional fallback defaults based on Load report variations
  if (loadPickIdCol === -1) loadPickIdCol = 3; // Col D: Load Id
  if (loadOrderCol === -1) loadOrderCol = 5;   // Col F: Order Number
  if (loadQtyCol === -1) {
    loadQtyCol = loadRows[0].length >= 18 ? 17 : (loadRows[0].length > 11 ? 11 : 10);
  }
  if (loadSkuCol === -1) {
    loadSkuCol = loadRows[0].length >= 19 ? 18 : 12;
  }

  // 5. Clean Load Sheet: Keep matching outbound rows (strips "AMANTE-")
  const cleanedLoadRows: any[][] = [];
  cleanedLoadRows.push(loadRows[0]);

  const dictLoadId: Record<string, string> = {};
  // Map of (orderNo|cleanSku) -> { orderNo, cleanSku, lQty }
  const loadAggMap = new Map<string, { orderNo: string; cleanSku: string; lQty: number }>();

  let dispatchedUnits = 0;

  for (let r = 1; r < loadRows.length; r++) {
    const row = loadRows[r];
    if (!row) continue;

    const rawOrder = cleanString(row[loadOrderCol]);
    const cleanOrder = stripAmantePrefix(rawOrder);
    const upperOrder = cleanOrder.toUpperCase();

    if (dictOutbound.size === 0 || dictOutbound.has(upperOrder)) {
      cleanedLoadRows.push(row);

      if (!dictLoadId[cleanOrder]) {
        dictLoadId[cleanOrder] = cleanString(row[loadPickIdCol]);
      }

      let cleanSku = cleanString(row[loadSkuCol]);
      if (!cleanSku && loadRows[0].length > 7) {
        cleanSku = extractCleanSku(cleanString(row[7]));
      }
      const lQty = cleanNumber(row[loadQtyCol]);
      dispatchedUnits += lQty;

      if (cleanOrder) {
        const key = cleanSku ? `${cleanOrder}|${cleanSku}` : cleanOrder;
        const existing = loadAggMap.get(key);
        if (existing) {
          existing.lQty += lQty;
        } else {
          loadAggMap.set(key, { orderNo: cleanOrder, cleanSku, lQty });
        }
      }
    }
  }

  // 6. Reconciliation Process (Sales Order to Load)
  // Union of all keys present in either Sales or Load
  const allReconKeys = new Set<string>([...salesAggMap.keys(), ...loadAggMap.keys()]);

  const reconRows: ReconRow[] = [];
  const nowStr = formatDateTime();

  let reconOkCount = 0;
  let reconIssueCount = 0;
  let totalVariance = 0;

  allReconKeys.forEach((key) => {
    const sItem = salesAggMap.get(key);
    const lItem = loadAggMap.get(key);

    const orderNo = sItem?.orderNo || lItem?.orderNo || key.split('|')[0];
    const cleanSku = sItem?.cleanSku || lItem?.cleanSku || key.split('|')[1];

    const lQty = lItem?.lQty || 0;
    const sQty = sItem?.sQty || 0;
    const variance = lQty - sQty;
    totalVariance += variance;

    const status: 'OK' | 'Issue' = variance === 0 ? 'OK' : 'Issue';
    if (status === 'OK') reconOkCount++;
    else reconIssueCount++;

    const lId = dictLoadId[orderNo] || '';
    let cour = '';
    if (lId) {
      if (lId.includes('-')) {
        cour = lId.substring(lId.indexOf('-') + 1).trim();
      } else {
        cour = lId;
      }
    }

    const iCode = dictInvoiceCode[orderNo] || '';
    const pCode = dictPackageCode[orderNo] || '';

    reconRows.push({
      loadId: lId,
      courier: cour,
      orderNo,
      sku: cleanSku,
      invoiceCode: iCode,
      packageCode: pCode,
      loadQty: lQty,
      salesQty: sQty,
      variance,
      status,
      timestamp: nowStr,
    });
  });

  // Sort Recon Rows by Load ID, Order No, SKU
  reconRows.sort((a, b) => {
    if (a.loadId !== b.loadId) return a.loadId.localeCompare(b.loadId);
    if (a.orderNo !== b.orderNo) return a.orderNo.localeCompare(b.orderNo);
    return a.sku.localeCompare(b.sku);
  });

  // 7. Uniware Upload sheet processing
  const uniwareRows: UniwareUploadRow[] = [];
  const dictAddedTracking = new Set<string>();

  reconRows.forEach((r) => {
    const pkg = cleanString(r.packageCode);
    const courType = cleanString(r.courier);
    const oNumber = cleanString(r.orderNo);

    if (pkg) {
      let mappedCour = '';
      const courUpper = courType.toUpperCase();
      if (courUpper === 'DARAZ' || courUpper === 'DZ') {
        mappedCour = 'DARAZ_SRILANKA1';
      } else if (courUpper === 'CP') {
        mappedCour = 'CITIPAK_MANUAL_SRILANKA1';
      } else {
        mappedCour = courType;
      }

      let trackNum = '';
      if (courUpper === 'DARAZ' || courUpper === 'DZ') {
        trackNum = oNumber;
      } else {
        trackNum = dictTracking[oNumber.toUpperCase()] || dictTracking[oNumber] || '';
      }

      if (trackNum && !dictAddedTracking.has(trackNum.toUpperCase())) {
        dictAddedTracking.add(trackNum.toUpperCase());
        uniwareRows.push({
          packageCode: pkg,
          shippingProvider: mappedCour,
          shippingMethod: mappedCour,
          trackingNumber: trackNum,
        });
      }
    }
  });

  // 8. Summary Sheet processing
  // Determine unique Pick IDs
  let targetPickSummaries: { pickId: string; reqPCS: number; reqOrders: number }[] = [];

  if (userSummaryTemplate && userSummaryTemplate.length > 0) {
    targetPickSummaries = [...userSummaryTemplate];
  } else {
    // Auto-detect unique Pick IDs from cleanedLoadRows
    const detectedPickIds = new Set<string>();
    for (let r = 1; r < cleanedLoadRows.length; r++) {
      const pid = cleanString(cleanedLoadRows[r][loadPickIdCol]);
      if (pid) detectedPickIds.add(pid);
    }

    targetPickSummaries = Array.from(detectedPickIds).map((pid) => ({
      pickId: pid,
      reqPCS: 0,
      reqOrders: 0,
    }));
  }

  const todayStr = formatDateShort();
  const summaryRows: SummaryRow[] = [];

  targetPickSummaries.forEach((s) => {
    const pickId = s.pickId;
    let dispPCS = 0;
    const dispOrdersSet = new Set<string>();

    for (let tempR = 1; tempR < cleanedLoadRows.length; tempR++) {
      const row = cleanedLoadRows[tempR];
      if (cleanString(row[loadPickIdCol]) === pickId) {
        dispPCS += cleanNumber(row[loadQtyCol]);
        const custPo = stripAmantePrefix(cleanString(row[loadOrderCol]));
        if (custPo) dispOrdersSet.add(custPo.toUpperCase());
      }
    }

    const dispOrders = dispOrdersSet.size;

    // Check for issues in Reconciliation Report for this Pick ID
    const hasReconIssue = reconRows.some(
      (r) => r.loadId === pickId && r.variance !== 0
    );

    const reqPCS = s.reqPCS > 0 ? s.reqPCS : dispPCS;
    const reqOrders = s.reqOrders > 0 ? s.reqOrders : dispOrders;

    const status: 'No Issue' | 'Issue' =
      reqPCS === dispPCS && reqOrders === dispOrders && !hasReconIssue
        ? 'No Issue'
        : 'Issue';

    summaryRows.push({
      date: todayStr,
      pickId,
      reqPCS,
      reqOrders,
      dispPCS,
      dispOrders,
      status,
    });
  });

  return {
    cleanedSalesRows,
    cleanedLoadRows,
    reconRows,
    uniwareRows,
    summaryRows,
    kpis: {
      totalTargetOrders: dictOutbound.size,
      matchedSalesOrders: matchedSalesOrderNos.size,
      matchedSalesUnits,
      matchedLoadRecords: cleanedLoadRows.length - 1,
      dispatchedUnits,
      reconOkCount,
      reconIssueCount,
      totalVariance,
    },
    timestamp: nowStr,
  };
}

/**
 * ============================================================================
 * EXPORT 1: Full Reconciled Excel Workbook (.xlsx)
 * Sheets: Load, Reconciliation Report, Sales Order, Summary, Uniware Upload
 * Ported from VBA Sub ExportReports
 * ============================================================================
 */
export async function exportEcomGdnExcel(
  result: EcomGdnProcessResult
): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL AMANTE Automation Engine';
  wb.created = new Date();

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  };

  const headerBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'medium', color: { argb: 'FF64748B' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };

  // --------------------------------------------------------------------------
  // SHEET 1: Load (Cleaned Load Rows)
  // --------------------------------------------------------------------------
  const wsLoad = wb.addWorksheet('Load', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 1 }],
  });

  result.cleanedLoadRows.forEach((row, rIdx) => {
    const excelRow = wsLoad.getRow(rIdx + 1);
    excelRow.height = rIdx === 0 ? 24 : 19;
    row.forEach((val, cIdx) => {
      const cell = wsLoad.getCell(rIdx + 1, cIdx + 1);
      cell.value = val;
      cell.font = {
        name: 'Calibri',
        size: rIdx === 0 ? 10 : 9.5,
        bold: rIdx === 0,
        color: { argb: rIdx === 0 ? 'FFFFFFFF' : 'FF0F172A' },
      };
      cell.border = rIdx === 0 ? headerBorder : thinBorder;
      cell.alignment = { vertical: 'middle' };
      if (rIdx === 0) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FF1E293B' }, // Dark slate
        };
      }
    });
  });

  // --------------------------------------------------------------------------
  // SHEET 2: Reconciliation Report
  // --------------------------------------------------------------------------
  const wsRecon = wb.addWorksheet('Reconciliation Report', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 1 }],
  });

  const reconHeaders = [
    'Load ID',
    'Courier',
    'Order No',
    'SKU',
    'Invoice Code',
    'Package Code',
    'Load Qty',
    'Sales Qty',
    'Variance',
    'Status',
    'Timestamp',
  ];

  const reconColWidths = [18, 14, 18, 22, 18, 22, 12, 12, 12, 12, 22];
  reconColWidths.forEach((w, idx) => {
    wsRecon.getColumn(idx + 1).width = w;
  });

  const hRowRecon = wsRecon.getRow(1);
  hRowRecon.height = 24;
  reconHeaders.forEach((h, idx) => {
    const cell = wsRecon.getCell(1, idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF3B82F6' }, // Blue header
    };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = headerBorder;
  });

  result.reconRows.forEach((r, idx) => {
    const rIdx = idx + 2;
    const excelRow = wsRecon.getRow(rIdx);
    excelRow.height = 20;

    const values = [
      r.loadId,
      r.courier,
      r.orderNo,
      r.sku,
      r.invoiceCode,
      r.packageCode,
      r.loadQty,
      r.salesQty,
      r.variance,
      r.status,
      r.timestamp,
    ];

    values.forEach((v, cIdx) => {
      const cell = wsRecon.getCell(rIdx, cIdx + 1);
      cell.value = v;
      cell.font = { name: 'Calibri', size: 9.5 };
      cell.border = thinBorder;
      cell.alignment = {
        vertical: 'middle',
        horizontal: cIdx >= 6 && cIdx <= 8 ? 'right' : cIdx === 9 ? 'center' : 'left',
      };

      // Numeric format for Qty & Variance
      if (cIdx >= 6 && cIdx <= 8) {
        cell.numFmt = '#,##0';
      }

      // Highlight Status
      if (cIdx === 9) {
        cell.font = { name: 'Calibri', size: 9.5, bold: true };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: r.status === 'OK' ? 'FFDCFCE7' : 'FFFEE2E2' }, // Light green vs Light red
        };
        cell.font = {
          name: 'Calibri',
          size: 9.5,
          bold: true,
          color: { argb: r.status === 'OK' ? 'FF166534' : 'FF991B1B' },
        };
      }
    });
  });

  // Total Row in Reconciliation Report
  const totalReconRowIdx = result.reconRows.length + 2;
  const totRow = wsRecon.getRow(totalReconRowIdx);
  totRow.height = 22;
  wsRecon.getCell(totalReconRowIdx, 1).value = 'TOTAL';
  wsRecon.getCell(totalReconRowIdx, 1).font = { name: 'Calibri', size: 10, bold: true };

  // Col G (Load Qty), Col H (Sales Qty), Col I (Variance) Formulas
  ['G', 'H', 'I'].forEach((colLet, idx) => {
    const cell = wsRecon.getCell(`${colLet}${totalReconRowIdx}`);
    cell.value = {
      formula: `SUM(${colLet}2:${colLet}${totalReconRowIdx - 1})`,
    };
    cell.font = { name: 'Calibri', size: 10, bold: true };
    cell.numFmt = '#,##0';
    cell.border = {
      top: { style: 'thin' },
      bottom: { style: 'double' },
    };
  });

  // --------------------------------------------------------------------------
  // SHEET 3: Sales Order (Cleaned Sales Order Rows)
  // --------------------------------------------------------------------------
  const wsSales = wb.addWorksheet('Sales Order', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 1 }],
  });

  result.cleanedSalesRows.forEach((row, rIdx) => {
    const excelRow = wsSales.getRow(rIdx + 1);
    excelRow.height = rIdx === 0 ? 24 : 19;
    row.forEach((val, cIdx) => {
      const cell = wsSales.getCell(rIdx + 1, cIdx + 1);
      cell.value = val;
      cell.font = {
        name: 'Calibri',
        size: rIdx === 0 ? 10 : 9.5,
        bold: rIdx === 0,
        color: { argb: rIdx === 0 ? 'FFFFFFFF' : 'FF0F172A' },
      };
      cell.border = rIdx === 0 ? headerBorder : thinBorder;
      cell.alignment = { vertical: 'middle' };
      if (rIdx === 0) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FF475569' }, // Slate header
        };
      }
    });
  });

  // --------------------------------------------------------------------------
  // SHEET 4: Summary
  // --------------------------------------------------------------------------
  const wsSummary = wb.addWorksheet('Summary', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 1 }],
  });

  const sumHeaders = [
    'Date',
    'Pick ID',
    'Req PCS',
    'Req Orders',
    'Dispatched PCS',
    'Dispatched Orders',
    'Status',
  ];
  wsSummary.getRow(1).height = 24;
  sumHeaders.forEach((h, idx) => {
    const cell = wsSummary.getCell(1, idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF6366F1' }, // Indigo header
    };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = headerBorder;
  });

  [14, 20, 14, 14, 16, 18, 14].forEach((w, idx) => {
    wsSummary.getColumn(idx + 1).width = w;
  });

  result.summaryRows.forEach((r, idx) => {
    const rIdx = idx + 2;
    const excelRow = wsSummary.getRow(rIdx);
    excelRow.height = 20;

    const values = [
      r.date,
      r.pickId,
      r.reqPCS,
      r.reqOrders,
      r.dispPCS,
      r.dispOrders,
      r.status,
    ];

    values.forEach((v, cIdx) => {
      const cell = wsSummary.getCell(rIdx, cIdx + 1);
      cell.value = v;
      cell.font = { name: 'Calibri', size: 9.5 };
      cell.border = thinBorder;
      cell.alignment = {
        vertical: 'middle',
        horizontal: cIdx >= 2 && cIdx <= 5 ? 'right' : cIdx === 6 ? 'center' : 'left',
      };

      if (cIdx >= 2 && cIdx <= 5) {
        cell.numFmt = '#,##0';
      }

      if (cIdx === 6) {
        cell.font = { name: 'Calibri', size: 9.5, bold: true };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: r.status === 'No Issue' ? 'FFDCFCE7' : 'FFFEE2E2' },
        };
        cell.font = {
          name: 'Calibri',
          size: 9.5,
          bold: true,
          color: { argb: r.status === 'No Issue' ? 'FF166534' : 'FF991B1B' },
        };
      }
    });
  });

  // Total Row in Summary
  const totalSumRowIdx = result.summaryRows.length + 2;
  const totSumRow = wsSummary.getRow(totalSumRowIdx);
  totSumRow.height = 22;
  wsSummary.getCell(totalSumRowIdx, 2).value = 'TOTAL';
  wsSummary.getCell(totalSumRowIdx, 2).font = { name: 'Calibri', size: 10, bold: true };

  ['C', 'D', 'E', 'F'].forEach((colLet) => {
    const cell = wsSummary.getCell(`${colLet}${totalSumRowIdx}`);
    cell.value = {
      formula: `SUM(${colLet}2:${colLet}${totalSumRowIdx - 1})`,
    };
    cell.font = { name: 'Calibri', size: 10, bold: true };
    cell.numFmt = '#,##0';
    cell.border = {
      top: { style: 'thin' },
      bottom: { style: 'double' },
    };
  });

  // --------------------------------------------------------------------------
  // SHEET 5: Uniware Upload
  // --------------------------------------------------------------------------
  const wsUniware = wb.addWorksheet('Uniware Upload', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 1 }],
  });

  const uniHeaders = [
    'Package Code',
    'Shipping Provider Code',
    'Shipping Method',
    'Tracking Number',
  ];
  wsUniware.getRow(1).height = 24;
  uniHeaders.forEach((h, idx) => {
    const cell = wsUniware.getCell(1, idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF0D9488' }, // Teal header
    };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = headerBorder;
  });

  [24, 28, 28, 24].forEach((w, idx) => {
    wsUniware.getColumn(idx + 1).width = w;
  });

  result.uniwareRows.forEach((r, idx) => {
    const rIdx = idx + 2;
    const excelRow = wsUniware.getRow(rIdx);
    excelRow.height = 20;

    const values = [
      r.packageCode,
      r.shippingProvider,
      r.shippingMethod,
      r.trackingNumber,
    ];

    values.forEach((v, cIdx) => {
      const cell = wsUniware.getCell(rIdx, cIdx + 1);
      cell.value = v;
      cell.font = { name: 'Calibri', size: 9.5 };
      cell.border = thinBorder;
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
      // Tracking Number as text
      if (cIdx === 3) {
        cell.numFmt = '@';
      }
    });
  });

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/**
 * ============================================================================
 * EXPORT 2: Uniware Upload CSV
 * Format matching VBA Sub ExportReports
 * ============================================================================
 */
export function exportUniwareUploadCsv(result: EcomGdnProcessResult): Blob {
  const headers = [
    'Package Code',
    'Shipping Provider Code',
    'Shipping Method',
    'Tracking Number',
  ];

  const escapeCsv = (val: string) => {
    if (val.includes(',') || val.includes('"') || val.includes('\n')) {
      return `"${val.replace(/"/g, '""')}"`;
    }
    return val;
  };

  const lines = [headers.join(',')];

  result.uniwareRows.forEach((r) => {
    const line = [
      escapeCsv(r.packageCode),
      escapeCsv(r.shippingProvider),
      escapeCsv(r.shippingMethod),
      escapeCsv(r.trackingNumber),
    ].join(',');
    lines.push(line);
  });

  const csvContent = lines.join('\r\n');
  return new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
}

/**
 * ============================================================================
 * EXPORT 3: Complete ZIP Package (Excel + CSV)
 * ============================================================================
 */
export async function exportEcomGdnZip(result: EcomGdnProcessResult): Promise<Blob> {
  const zip = new JSZip();
  const dt = formatDateTime().replace(/:/g, '-');

  const excelBlob = await exportEcomGdnExcel(result);
  const csvBlob = exportUniwareUploadCsv(result);

  zip.file(`ECOM RECONCILATION ${dt}.xlsx`, excelBlob);
  zip.file(`UNIWARE UPLOAD ${dt}.csv`, csvBlob);

  return await zip.generateAsync({ type: 'blob' });
}

/**
 * Copy Reconciliation Table to clipboard with full HTML formatting & borders
 */
export async function copyReconTableForEmail(reconRows: ReconRow[]): Promise<void> {
  if (reconRows.length === 0) return;

  let html = `<table style="border-collapse:collapse;font-family:Calibri,sans-serif;font-size:11pt;width:100%;">
    <thead>
      <tr style="background-color:#2563EB;color:#FFFFFF;text-align:center;font-weight:bold;">
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Load ID</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Courier</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Order No</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">SKU</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Invoice Code</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Package Code</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Load Qty</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Sales Qty</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Variance</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Status</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Timestamp</th>
      </tr>
    </thead>
    <tbody>`;

  let totLoad = 0;
  let totSales = 0;
  let totVar = 0;

  reconRows.forEach((r, idx) => {
    totLoad += r.loadQty;
    totSales += r.salesQty;
    totVar += r.variance;

    const bg = idx % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
    const statusBg = r.status === 'OK' ? '#DCFCE7' : '#FEE2E2';
    const statusColor = r.status === 'OK' ? '#166534' : '#991B1B';

    html += `<tr style="background-color:${bg};">
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.loadId}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.courier}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.orderNo}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.sku}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.invoiceCode}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.packageCode}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:right;">${r.loadQty}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:right;">${r.salesQty}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:right;font-weight:bold;color:${r.variance !== 0 ? '#DC2626' : '#0F172A'};">${r.variance}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;font-weight:bold;background-color:${statusBg};color:${statusColor};">${r.status}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.timestamp}</td>
    </tr>`;
  });

  html += `<tr style="background-color:#E2E8F0;font-weight:bold;">
    <td colspan="6" style="border:1px solid #94A3B8;padding:6px 8px;text-align:center;">TOTAL</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;text-align:right;">${totLoad}</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;text-align:right;">${totSales}</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;text-align:right;">${totVar}</td>
    <td colspan="2" style="border:1px solid #94A3B8;padding:6px 8px;"></td>
  </tr></tbody></table>`;

  const blobHtml = new Blob([html], { type: 'text/html' });
  const blobText = new Blob(
    [
      'Load ID\tCourier\tOrder No\tSKU\tInvoice Code\tPackage Code\tLoad Qty\tSales Qty\tVariance\tStatus\n' +
        reconRows
          .map(
            (r) =>
              `${r.loadId}\t${r.courier}\t${r.orderNo}\t${r.sku}\t${r.invoiceCode}\t${r.packageCode}\t${r.loadQty}\t${r.salesQty}\t${r.variance}\t${r.status}`
          )
          .join('\n'),
    ],
    { type: 'text/plain' }
  );

  const clipboardItem = new ClipboardItem({
    'text/html': blobHtml,
    'text/plain': blobText,
  });

  await navigator.clipboard.write([clipboardItem]);
}

/**
 * Copy Summary Table to clipboard with HTML formatting
 */
export async function copySummaryTableForEmail(summaryRows: SummaryRow[]): Promise<void> {
  if (summaryRows.length === 0) return;

  let html = `<table style="border-collapse:collapse;font-family:Calibri,sans-serif;font-size:11pt;width:100%;">
    <thead>
      <tr style="background-color:#4F46E5;color:#FFFFFF;text-align:center;font-weight:bold;">
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Date</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Pick ID</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Req PCS</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Req Orders</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Dispatched PCS</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Dispatched Orders</th>
        <th style="border:1px solid #94A3B8;padding:6px 10px;">Status</th>
      </tr>
    </thead>
    <tbody>`;

  let totReqPCS = 0;
  let totReqOrders = 0;
  let totDispPCS = 0;
  let totDispOrders = 0;

  summaryRows.forEach((r, idx) => {
    totReqPCS += r.reqPCS;
    totReqOrders += r.reqOrders;
    totDispPCS += r.dispPCS;
    totDispOrders += r.dispOrders;

    const bg = idx % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
    const statusBg = r.status === 'No Issue' ? '#DCFCE7' : '#FEE2E2';
    const statusColor = r.status === 'No Issue' ? '#166534' : '#991B1B';

    html += `<tr style="background-color:${bg};">
      <td style="border:1px solid #CBD5E1;padding:5px 8px;">${r.date}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;font-weight:bold;">${r.pickId}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:right;">${r.reqPCS}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:right;">${r.reqOrders}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:right;">${r.dispPCS}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:right;">${r.dispOrders}</td>
      <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;font-weight:bold;background-color:${statusBg};color:${statusColor};">${r.status}</td>
    </tr>`;
  });

  html += `<tr style="background-color:#E2E8F0;font-weight:bold;">
    <td colspan="2" style="border:1px solid #94A3B8;padding:6px 8px;text-align:center;">TOTAL</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;text-align:right;">${totReqPCS}</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;text-align:right;">${totReqOrders}</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;text-align:right;">${totDispPCS}</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;text-align:right;">${totDispOrders}</td>
    <td style="border:1px solid #94A3B8;padding:6px 8px;"></td>
  </tr></tbody></table>`;

  const blobHtml = new Blob([html], { type: 'text/html' });
  const blobText = new Blob(
    [
      'Date\tPick ID\tReq PCS\tReq Orders\tDispatched PCS\tDispatched Orders\tStatus\n' +
        summaryRows
          .map(
            (r) =>
              `${r.date}\t${r.pickId}\t${r.reqPCS}\t${r.reqOrders}\t${r.dispPCS}\t${r.dispOrders}\t${r.status}`
          )
          .join('\n'),
    ],
    { type: 'text/plain' }
  );

  const clipboardItem = new ClipboardItem({
    'text/html': blobHtml,
    'text/plain': blobText,
  });

  await navigator.clipboard.write([clipboardItem]);
}
