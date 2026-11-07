import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  OUTBOUND_DETAIL_HEADERS,
  OUTBOUND_MASTER_HEADERS,
  colLetterToIndex,
} from './macroHeaders';

// ============================================================================
// Types & Interfaces for Amante Bulk Pick & Pack Generator
// ============================================================================

export interface BulkCustomerOrderRow {
  salesPartNo: string; // Col H
  reservedQty: number; // Col G
  fullPO: string;      // Col FF (or default from Button sheet)
  originalPO: string;  // After stripping suffix
}

export interface NewCustomerOrderRow {
  salesPartNo: string;      // Col A
  globalStyleCode: string;  // Col B
  reservedQty: number;      // Col C
  inventoryGtinNo: string;  // Col D
  fgmSize: string;          // Col E
  originalPONo: string;     // Col F
  newPONo: string;          // Col G
  poSerialNo: number;       // Col H
}

export interface BulkSummaryRow {
  poNo: string;             // Col A
  gtin: string;             // Col B
  salesPartNo: string;      // Col C
  fgmSize: string;          // Col D
  globalStyleCode: string;  // Col E
  reservedQty: number;      // Col F
  inventoryQty: number;     // Col G (Sum of Col I in cleaned inventory where Col T == salesPartNo)
  variance: number;         // Col H (inventoryQty - reservedQty)
  status: 'NO ISSUE' | 'ISSUE'; // Col I
  location: string;         // Col J (Col E in inventory)
}

export interface BulkButtonRow {
  pickId: string;     // New PO No
  pickQty: number;    // Total Qty
  gtinCount: number;  // Unique GTIN count
  styleList: string;  // Comma-separated unique styles
  basePO: string;
  bgColor: string;    // HEX color
}

export interface BulkButtonSummary {
  rows: BulkButtonRow[];
  grandTotalQty: number;
  grandTotalGtin: number;
  basePOGroupsCount: number;
  totalPOsCount: number;
}

export interface BulkWorkbookState {
  customerOrder: string[][];
  inventory: string[][];
  skuSheet: string[][];
  cleanedInventory: string[][];
  newCustomerOrder: NewCustomerOrderRow[];
  outboundMaster: (string | number | null)[][];
  outboundDetail: (string | number | null)[][];
  summary: BulkSummaryRow[];
  buttonSummary: BulkButtonSummary | null;
  defaultPONo: string;
  processMode: 'normal' | 'mrp' | 'new_process';
  mrpFoundCount: number;
  highStyleCount: number;
  lowStyleCount: number;
}

// Modern Tailwind-inspired harmonious pastel palette for Base PO groups
export const BASE_PO_COLOR_PALETTE: string[] = [
  '#DBEAFE', // Tailwind Blue-100
  '#D1FAE5', // Tailwind Emerald-100
  '#FEF3C7', // Tailwind Amber-100
  '#EDE9FE', // Tailwind Violet-100
  '#FFE4E6', // Tailwind Rose-100
  '#CFFAFE', // Tailwind Cyan-100
  '#FFEDD5', // Tailwind Orange-100
  '#CCFBF1', // Tailwind Teal-100
  '#FAE8FF', // Tailwind Fuchsia-100
  '#E0E7FF', // Tailwind Indigo-100
  '#ECFCCB', // Tailwind Lime-100
  '#FCE7F3', // Tailwind Pink-100
  '#E0F2FE', // Tailwind Sky-100
  '#F3E8FF', // Tailwind Purple-100
  '#FEF9C3', // Tailwind Yellow-100
  '#F1F5F9', // Tailwind Slate-100
];

export const NEW_CUSTOMER_ORDER_HEADERS = [
  'Sales Part No',
  'Global Style Code',
  'Reserved Qty',
  'Inventory Gtin No',
  'Fgm Size',
  'Original PO No',
  'New PO No',
  'PO Serial No',
];

export const BULK_SUMMARY_HEADERS = [
  'PO No',
  'GTIN',
  'Sales Part No',
  'FGM Size',
  'Global Style Code',
  'Reserved Qty',
  'Inventory Qty',
  'Variance',
  'Status',
  'Location',
];

export const BUTTON_SUMMARY_HEADERS = ['PICK ID', 'PICK QTY', 'GTIN', 'STYLE'];

// ============================================================================
// Helper Utilities Matching VBA Exact Rules
// ============================================================================

export function cleanString(val: unknown): string {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

export function cleanNumber(val: unknown): number {
  if (val === null || val === undefined) return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const s = String(val).replace(/,/g, '').trim();
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

/**
 * VBA: Function GetBasePO(ByVal poNumber As String) As String
 * Removes MRP suffix (case insensitive) and single trailing letter (A..Z)
 */
export function getBasePO(poNumber: string): string {
  let result = cleanString(poNumber);
  if (!result) return 'NO_PO';

  // Remove MRP suffix (case insensitive)
  const mrpIdx = result.toUpperCase().indexOf('MRP');
  if (mrpIdx >= 0) {
    result = result.substring(0, mrpIdx);
  }

  // Remove single letter suffix (A-Z) from the end if length > 1
  if (result.length > 1) {
    const lastChar = result.charAt(result.length - 1).toUpperCase();
    if (lastChar >= 'A' && lastChar <= 'Z') {
      result = result.substring(0, result.length - 1);
    }
  }

  return result || poNumber;
}

/**
 * VBA: Function GetExcelColumnLetter(ByVal num As Integer) As String
 * 1 -> A, 2 -> B, 26 -> Z, 27 -> AA
 */
export function getExcelColumnLetter(num: number): string {
  if (num <= 0) return '';
  let result = '';
  let n = num;
  while (n > 0) {
    const remainder = (n - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

/**
 * VBA: Function GeneratePONumber(ByVal thisPO As String, ByVal isMRP As Boolean, ByVal batchCounter As Integer) As String
 */
export function generatePONumber(
  thisPO: string,
  isMRP: boolean,
  batchCounter: number
): string {
  if (isMRP) {
    if (batchCounter === 1) {
      return `${thisPO}MRP`;
    } else if (batchCounter === 2) {
      return `${thisPO}MRPA`;
    } else {
      return `${thisPO}MRP${getExcelColumnLetter(batchCounter - 1)}`;
    }
  } else {
    if (batchCounter === 1) {
      return thisPO;
    } else {
      return `${thisPO}${getExcelColumnLetter(batchCounter - 1)}`;
    }
  }
}

export function sanitizeFileName(name: string): string {
  return name.replace(/[\\/:*?"<>|]/g, '_').trim();
}

/**
 * Cleans size descriptions (e.g. '80cm (S)', '99-107 cm (L) Hip', '90 cm (36C)')
 * to return standard clean FGM size: 'S', 'L', 'M', 'XL', '34D', '36C', etc.
 */
export function cleanFgmSize(val: unknown): string {
  if (val === null || val === undefined) return '';
  const s = String(val).trim();
  if (!s || s === 'NA' || s === 'N/A') return '';

  // Extract content inside parentheses: e.g. '80cm (S)' -> 'S', '99-107 cm (L) Hip' -> 'L', '90 cm (36C)' -> '36C'
  const match = s.match(/\(([^)]+)\)/);
  if (match && match[1]) {
    return match[1].trim();
  }

  // Remove trailing 'Hip' if present (e.g. 'L Hip' -> 'L')
  const hipMatch = s.match(/^([A-Za-z0-9]+)\s+Hip$/i);
  if (hipMatch) return hipMatch[1].trim();

  return s;
}

/**
 * Extracts a clean PO number from a raw PO string (e.g. from Col FF / Customer PO in Customer Order).
 * - Strips leading "AMANTE-" prefix if present.
 * - Extracts order number before dash: e.g. "M45567-amante" -> "M45567", "M52007-Wellawatta" -> "M52007".
 * - If raw PO is empty / missing, falls back to defaultPONo (e.g. "I8853").
 */
export function extractCleanPONumber(rawPO: unknown, defaultPO: string): string {
  let val = cleanString(rawPO).trim();
  if (!val) {
    return cleanString(defaultPO).trim() || 'NO_PO';
  }

  // Strip leading 'AMANTE-' or 'AMANTE ' if present
  if (/^amante[-\s_]+/i.test(val)) {
    val = val.replace(/^amante[-\s_]+/i, '').trim();
  }

  // Extract order number before dash (e.g. M45567-amante -> M45567, M52007-Wellawatta -> M52007)
  const dashIdx = val.indexOf('-');
  if (dashIdx > 0) {
    val = val.substring(0, dashIdx).trim();
  }

  return val || cleanString(defaultPO).trim() || 'NO_PO';
}

// ============================================================================
// Clean Inventory Data (VBA: Sub CleanInventoryData)
// Step 1: Remove merged Row 1 if present
// Step 1.5: Remove "AMANTE-" prefix from Column F
// Step 4-5: KEEP ONLY rows where BG column == 0, discard all others!
// Builds high-speed Map for instant O(1) inventory quantity & location lookup
// ============================================================================

export interface InventoryAggInfo {
  totalQty: number;
  location: string;
}

export function cleanInventoryData(rawInventory: string[][]): {
  cleanedRows: string[][];
  invAggMap: Map<string, InventoryAggInfo>;
} {
  if (!rawInventory || rawInventory.length === 0) {
    return { cleanedRows: [], invAggMap: new Map() };
  }

  // Detect header row index
  let headerRowIdx = 0;
  // If row 0 looks like a merged title banner or does not contain data columns
  const firstRowStr = (rawInventory[0] || []).join(' ').toLowerCase();
  if (
    rawInventory.length > 1 &&
    (firstRowStr.includes('inventory report') ||
      firstRowStr.includes('amante inventory') ||
      rawInventory[0].filter((c) => c && c.trim()).length < 5)
  ) {
    headerRowIdx = 1;
  }

  const headers = rawInventory[headerRowIdx] || [];

  // Column index lookups (fallback to standard VBA letter indices: E=4, F=5, I=8, T=19, BG=58)
  const colEIdx = 4;  // Location
  const colFIdx = 5;  // Sales Part No (prefix stripped)
  const colIIdx = 8;  // Inventory Qty
  const colTIdx = 19; // Sales Part No (lookup key)
  const colBGIdx = 58; // Flag (BG == 0)

  const cleanedRows: string[][] = [headers];
  const invAggMap = new Map<string, InventoryAggInfo>();

  for (let r = headerRowIdx + 1; r < rawInventory.length; r++) {
    const row = rawInventory[r];
    if (!row || row.length === 0) continue;

    // Check BG value: must equal 0
    const bgValRaw = row[colBGIdx] !== undefined ? cleanString(row[colBGIdx]) : '';
    let isZero = false;
    if (bgValRaw === '0' || bgValRaw === '0.0' || bgValRaw === '0.00') {
      isZero = true;
    } else {
      const num = parseFloat(bgValRaw.replace(/,/g, ''));
      if (!isNaN(num) && num === 0) {
        isZero = true;
      }
    }

    if (!isZero) {
      // Discard row if BG != 0, matching VBA Step 5!
      continue;
    }

    const clonedRow = [...row];

    // Col F: remove "AMANTE-" prefix if present
    if (clonedRow[colFIdx]) {
      let valF = cleanString(clonedRow[colFIdx]);
      if (valF.toUpperCase().startsWith('AMANTE-')) {
        valF = valF.substring(7).trim();
        clonedRow[colFIdx] = valF;
      }
    }

    cleanedRows.push(clonedRow);

    // Pre-aggregate inventory quantity and first location for O(1) lookups
    const partNo = cleanString(clonedRow[colTIdx]);
    if (partNo) {
      const qty = cleanNumber(clonedRow[colIIdx]);
      const location = cleanString(clonedRow[colEIdx]) || 'NOT FOUND';

      const existing = invAggMap.get(partNo);
      if (existing) {
        existing.totalQty += qty;
        if ((!existing.location || existing.location === 'NOT FOUND') && location !== 'NOT FOUND') {
          existing.location = location;
        }
      } else {
        invAggMap.set(partNo, {
          totalQty: qty,
          location: location,
        });
      }
    }
  }

  return { cleanedRows, invAggMap };
}

// ============================================================================
// Pre-process SKUSheet into fast Map
// Col A: Sales Part No
// Col K (idx 10): Global Style Code
// Col E (idx 4): Inventory Gtin No
// Col O (idx 14): Fgm Size
// ============================================================================

export interface SKUInfo {
  globalStyleCode: string;
  inventoryGtinNo: string;
  fgmSize: string;
  description?: string;
  brandCode?: string;
  colorDescription?: string;
  mrpWithTax?: number;
}

export function buildSKUMap(skuSheet: string[][]): Map<string, SKUInfo> {
  const map = new Map<string, SKUInfo>();
  if (!skuSheet || skuSheet.length === 0) return map;

  // Detect header row
  let headerRow = 0;
  for (let r = 0; r < Math.min(5, skuSheet.length); r++) {
    const rowStr = skuSheet[r].join(' ').toLowerCase();
    if (rowStr.includes('sales part') || rowStr.includes('style') || rowStr.includes('gtin') || rowStr.includes('description')) {
      headerRow = r;
      break;
    }
  }

  // Default indices matching exact columns from Amante SKUSheet:
  // Col A=0: Sales Part No
  // Col E=4: Inventory Gtin No (fallback Col C=2 Sales Gtin No)
  // Col K=10: Global Style Code (fallback Col J=9 Global Sku Code)
  // Col O=14: Fgm Size (fallback Col P=15 Size Description)
  const headers = skuSheet[headerRow] || [];
  let partIdx = 0;
  let gtinIdx = 4;
  let styleIdx = 10;
  let sizeIdx = 14;
  let sizeDescIdx = 15;
  let descIdx = 1;
  let brandIdx = 11;
  let colorIdx = 13;
  let mrpIdx = 17;

  headers.forEach((h, idx) => {
    const headerLower = cleanString(h).toLowerCase().replace(/[^a-z0-9]/g, '');
    if (headerLower.includes('salespartno') || headerLower === 'partno' || headerLower === 'sku') partIdx = idx;
    if (headerLower.includes('inventorygtinno') || headerLower === 'gtin' || headerLower.includes('salesgtinno')) gtinIdx = idx;
    if (headerLower.includes('globalstylecode') || headerLower === 'stylecode' || headerLower.includes('slstyle') || headerLower.includes('globalskucode')) styleIdx = idx;
    // Strictly prioritize Fgm Size (Col 14) over Size Description (Col 15)!
    if (headerLower === 'fgmsize' || headerLower === 'fgmsizes') sizeIdx = idx;
    else if (headerLower === 'size' && sizeIdx === 14) sizeIdx = idx;
    else if (headerLower.includes('sizedescription') || headerLower === 'sizedesc') sizeDescIdx = idx;
    if (headerLower.includes('description') && !headerLower.includes('size')) descIdx = idx;
    if (headerLower.includes('brandcode')) brandIdx = idx;
    if (headerLower.includes('colordescription')) colorIdx = idx;
    if (headerLower.includes('mrpwithtax') || headerLower === 'mrp') mrpIdx = idx;
  });

  for (let r = headerRow + 1; r < skuSheet.length; r++) {
    const row = skuSheet[r];
    if (!row) continue;
    const partNo = cleanString(row[partIdx]);
    if (!partNo) continue;

    // Prefer Col 14 (Fgm Size) first, clean with cleanFgmSize. Fallback to Col 15 (Size Description) cleaned.
    const rawFgm = cleanString(row[sizeIdx]);
    const rawDesc = sizeDescIdx >= 0 ? cleanString(row[sizeDescIdx]) : '';
    const cleanSize = cleanFgmSize(rawFgm) || cleanFgmSize(rawDesc) || rawFgm || 'NA';

    map.set(partNo, {
      globalStyleCode: cleanString(row[styleIdx]) || 'NA',
      inventoryGtinNo: cleanString(row[gtinIdx]) || '0',
      fgmSize: cleanSize,
      description: cleanString(row[descIdx]),
      brandCode: cleanString(row[brandIdx]),
      colorDescription: cleanString(row[colorIdx]),
      mrpWithTax: cleanNumber(row[mrpIdx]),
    });
  }

  return map;
}

// ============================================================================
// Core Batching Algorithms: Classic & New Process
// ============================================================================

export function processBlockClassic(
  items: Array<{
    rowIdx: number;
    salesPartNo: string;
    globalStyleCode: string;
    reservedQty: number;
    inventoryGtinNo: string;
    fgmSize: string;
    originalPO: string;
    newPO: string;
  }>,
  thisPO: string,
  isMRP: boolean,
  mrpSet: Set<string>,
  originalPOMap: Map<string, string>
) {
  let currentStyleNormal = '';
  let currentPONormal = '';
  let currentQtyNormal = 0;
  let normalBatchCounter = 0;

  let currentStyleMRP = '';
  let currentPOMRP = '';
  let currentQtyMRP = 0;
  let mrpBatchCounter = 0;

  for (const item of items) {
    const thisStyle = item.globalStyleCode;
    const thisQty = item.reservedQty;
    const thisPart = item.salesPartNo;

    const isThisMRP = isMRP && mrpSet.has(thisPart);

    let newPONumber = '';

    if (isThisMRP) {
      if (thisPO !== currentPOMRP || thisStyle !== currentStyleMRP) {
        mrpBatchCounter++;
        currentPOMRP = thisPO;
        currentStyleMRP = thisStyle;
        currentQtyMRP = thisQty;
      } else {
        if (currentQtyMRP + thisQty <= 150) {
          currentQtyMRP += thisQty;
        } else {
          mrpBatchCounter++;
          currentQtyMRP = thisQty;
        }
      }
      newPONumber = generatePONumber(thisPO, true, mrpBatchCounter);
    } else {
      if (thisPO !== currentPONormal || thisStyle !== currentStyleNormal) {
        normalBatchCounter++;
        currentPONormal = thisPO;
        currentStyleNormal = thisStyle;
        currentQtyNormal = thisQty;
      } else {
        if (currentQtyNormal + thisQty <= 150) {
          currentQtyNormal += thisQty;
        } else {
          normalBatchCounter++;
          currentQtyNormal = thisQty;
        }
      }
      newPONumber = generatePONumber(thisPO, false, normalBatchCounter);
    }

    item.newPO = newPONumber;
    if (!originalPOMap.has(newPONumber)) {
      originalPOMap.set(newPONumber, thisPO);
    }
  }
}

export function processBlockNewProcess(
  items: Array<{
    rowIdx: number;
    salesPartNo: string;
    globalStyleCode: string;
    reservedQty: number;
    inventoryGtinNo: string;
    fgmSize: string;
    originalPO: string;
    newPO: string;
  }>,
  thisPO: string,
  isMRP: boolean,
  mrpSet: Set<string>,
  originalPOMap: Map<string, string>
) {
  const mrpItems: typeof items = [];
  const normalItems: typeof items = [];

  // 1. Separate into MRP and Normal
  for (const it of items) {
    if (isMRP && mrpSet.has(it.salesPartNo)) {
      mrpItems.push(it);
    } else {
      normalItems.push(it);
    }
  }

  // 2. Process both groups (MRP first, then Normal)
  const groups: Array<{ isGroupMRP: boolean; groupItems: typeof items }> = [
    { isGroupMRP: true, groupItems: mrpItems },
    { isGroupMRP: false, groupItems: normalItems },
  ];

  for (const group of groups) {
    if (group.groupItems.length === 0) continue;

    // 2a. Calculate total qty per style
    const styleTotals = new Map<string, number>();
    for (const it of group.groupItems) {
      styleTotals.set(
        it.globalStyleCode,
        (styleTotals.get(it.globalStyleCode) || 0) + it.reservedQty
      );
    }

    // 2b. Divide into High Qty (>= 15) and Low Qty (< 15)
    const highStyles = new Set<string>();
    const lowStyles = new Map<string, number>();

    styleTotals.forEach((total, style) => {
      if (total >= 15) {
        highStyles.add(style);
      } else {
        lowStyles.set(style, total);
      }
    });

    let batchCounter = 0;

    // 2c. Process High Qty Styles
    // Group items by style
    const highStyleItems = new Map<string, typeof items>();
    for (const it of group.groupItems) {
      if (highStyles.has(it.globalStyleCode)) {
        if (!highStyleItems.has(it.globalStyleCode)) {
          highStyleItems.set(it.globalStyleCode, []);
        }
        highStyleItems.get(it.globalStyleCode)!.push(it);
      }
    }

    // Sort high qty styles alphabetically
    const sortedHighStyles = Array.from(highStyles).sort();

    for (const style of sortedHighStyles) {
      const itemsList = highStyleItems.get(style) || [];
      if (itemsList.length === 0) continue;

      batchCounter++;
      let currentPO = generatePONumber(thisPO, group.isGroupMRP, batchCounter);
      let currentBatchQty = 0;

      for (const it of itemsList) {
        if (currentBatchQty + it.reservedQty <= 150) {
          currentBatchQty += it.reservedQty;
        } else {
          batchCounter++;
          currentPO = generatePONumber(thisPO, group.isGroupMRP, batchCounter);
          currentBatchQty = it.reservedQty;
        }

        it.newPO = currentPO;
        if (!originalPOMap.has(currentPO)) {
          originalPOMap.set(currentPO, thisPO);
        }
      }
    }

    // 2d. Process Low Qty Styles (< 15) with Bin Packing (capacity 20)
    const lowStyleItems = new Map<string, typeof items>();
    for (const it of group.groupItems) {
      if (lowStyles.has(it.globalStyleCode)) {
        if (!lowStyleItems.has(it.globalStyleCode)) {
          lowStyleItems.set(it.globalStyleCode, []);
        }
        lowStyleItems.get(it.globalStyleCode)!.push(it);
      }
    }

    // Sort low qty styles alphabetically
    const sortedLowStyles = Array.from(lowStyles.keys()).sort();

    interface Bin {
      sum: number;
      styles: Set<string>;
      po: string;
    }
    const bins: Bin[] = [];

    for (const style of sortedLowStyles) {
      const styleTotal = lowStyles.get(style) || 0;
      const itemsList = lowStyleItems.get(style) || [];
      if (itemsList.length === 0) continue;

      // Find existing bin where bin.sum + styleTotal <= 20
      let placed = false;
      for (const b of bins) {
        if (b.sum + styleTotal <= 20) {
          b.sum += styleTotal;
          b.styles.add(style);
          for (const it of itemsList) {
            it.newPO = b.po;
            if (!originalPOMap.has(b.po)) {
              originalPOMap.set(b.po, thisPO);
            }
          }
          placed = true;
          break;
        }
      }

      if (!placed) {
        // Create new bin
        batchCounter++;
        const newPO = generatePONumber(thisPO, group.isGroupMRP, batchCounter);
        const newBin: Bin = {
          sum: styleTotal,
          styles: new Set([style]),
          po: newPO,
        };
        bins.push(newBin);

        for (const it of itemsList) {
          it.newPO = newPO;
          if (!originalPOMap.has(newPO)) {
            originalPOMap.set(newPO, thisPO);
          }
        }
      }
    }
  }
}

// ============================================================================
// Main Processing Engine: ProcessSalesData
// Matches VBA Sub ProcessSalesData(isMRP, isNewProcess)
// ============================================================================

export function runBulkMacroProcess(
  rawCustomerOrders: string[][],
  rawInventory: string[][],
  rawSkuSheet: string[][],
  masterMrpRows: string[][],
  options: {
    isMRP: boolean;
    isNewProcess: boolean;
    defaultPONo?: string;
    isMRN?: boolean;
  }
): BulkWorkbookState {
  const { isMRP, isNewProcess, defaultPONo = 'NO_ORDER', isMRN = false } = options;

  // 1. Clean Inventory Data and pre-aggregate lookups
  const { cleanedRows: cleanedInventory, invAggMap } = cleanInventoryData(rawInventory);

  // 2. Pre-build Master MRP Set (Col A is Sales Part No)
  const mrpSet = new Set<string>();
  if (isMRP && masterMrpRows && masterMrpRows.length > 1) {
    for (let r = 1; r < masterMrpRows.length; r++) {
      const part = cleanString(masterMrpRows[r][0]);
      if (part) {
        mrpSet.add(part);
      }
    }
  }

  // 3. Pre-build SKU Sheet Map
  const skuMap = buildSKUMap(rawSkuSheet);

  // 4. Parse Customer Orders / MRN Pick Report into intermediate list
  let orderHeaderRow = 0;
  for (let r = 0; r < Math.min(10, rawCustomerOrders.length); r++) {
    const rowStr = (rawCustomerOrders[r] || []).join(' ').toLowerCase();
    if (
      rowStr.includes('part no') ||
      rowStr.includes('part description') ||
      rowStr.includes('reserved qty') ||
      rowStr.includes('sales part') ||
      rowStr.includes('due qty') ||
      rowStr.includes('order')
    ) {
      orderHeaderRow = r;
      break;
    }
  }

  const orderHeaders = rawCustomerOrders[orderHeaderRow] || [];
  let partColIdx = -1;
  let qtyColIdx = -1;
  let fullPOColIdx = -1;
  let styleColIdx = -1;
  let sizeColIdx = -1;

  // Auto-detect MRN format vs Customer Order format
  const hasReservedQty = orderHeaders.some((h) => cleanString(h).toLowerCase() === 'reserved qty');
  const hasDueQty = orderHeaders.some((h) => cleanString(h).toLowerCase() === 'due qty');
  const hasPartNo = orderHeaders.some((h) => cleanString(h).toLowerCase() === 'part no');
  const hasSalesPartNo = orderHeaders.some((h) => {
    const s = cleanString(h).toLowerCase();
    return s.includes('sales part') || s === 'salespartno';
  });
  const hasCustomerPO = orderHeaders.some((h) => {
    const s = cleanString(h).toLowerCase();
    return s.includes('customer po') || s === 'customerpo';
  });

  // Only consider MRN mode if explicitly requested (isMRN === true), OR if file lacks Customer Order traits ('sales part no' / 'customer po') and has MRN traits ('due qty' + 'part no')
  const isMRNMode = isMRN || (!hasSalesPartNo && !hasCustomerPO && hasDueQty && hasPartNo);

  orderHeaders.forEach((h, idx) => {
    const hLower = cleanString(h).toLowerCase().trim();
    const hClean = hLower.replace(/[^a-z0-9]/g, '');

    if (isMRNMode) {
      if (
        hLower === 'part no' ||
        hLower === 'part number' ||
        hLower === 'sales part no' ||
        hLower === 'sku' ||
        hClean === 'partno'
      ) {
        if (partColIdx === -1) partColIdx = idx;
      }
      if (hLower === 'reserved qty' || hLower === 'reserved quantity' || hClean === 'reservedqty') {
        qtyColIdx = idx;
      }
      if (hLower === 'style') {
        styleColIdx = idx;
      }
      if (hLower === 'size') {
        sizeColIdx = idx;
      }
      if (
        hLower === 'full po' ||
        hLower === 'po number' ||
        hLower === 'order number' ||
        hLower === 'order no' ||
        hLower === 'po' ||
        hLower === 'purchase order' ||
        hLower.includes('customer po') ||
        hClean === 'customerpo' ||
        hClean === 'fullpo' ||
        hClean === 'ponumber'
      ) {
        fullPOColIdx = idx;
      }
    } else {
      if (
        hLower === 'sales part no' ||
        hLower === 'sales part' ||
        hLower === 'part no' ||
        hLower === 'sku' ||
        hClean === 'salespartno' ||
        hClean === 'partno'
      ) {
        if (partColIdx === -1) partColIdx = idx;
      }
      if (
        hLower === 'reserved qty' ||
        hLower === 'pick qty' ||
        hLower === 'order qty' ||
        hLower === 'qty' ||
        hClean === 'reservedqty'
      ) {
        qtyColIdx = idx;
      }
      if (
        hLower === 'customer po' ||
        hLower === "customer's po" ||
        hLower === 'customer po no' ||
        hLower === 'customer po number' ||
        hLower === 'customer order no' ||
        hLower === 'customer order number' ||
        hLower === 'full po' ||
        hLower === 'po number' ||
        hLower === 'order number' ||
        hLower === 'order no' ||
        hLower === 'po' ||
        hLower === 'purchase order' ||
        hLower.includes('customer po') ||
        hClean === 'customerpo' ||
        hClean === 'customerspo' ||
        hClean === 'customerpono' ||
        hClean === 'customerponumber' ||
        hClean === 'customerorderno' ||
        hClean === 'fullpo' ||
        hClean === 'ponumber' ||
        hClean === 'ordernumber'
      ) {
        fullPOColIdx = idx;
      }
      if (hLower === 'style') {
        styleColIdx = idx;
      }
      if (hLower === 'size') {
        sizeColIdx = idx;
      }
    }
  });

  // Safe fallbacks if not resolved from header strings
  if (isMRNMode) {
    if (partColIdx === -1) partColIdx = 2; // Col C
    if (qtyColIdx === -1) qtyColIdx = 11;  // Col L: Reserved Qty
  } else {
    if (partColIdx === -1) partColIdx = 7; // Col H
    if (qtyColIdx === -1) qtyColIdx = 6;   // Col G
    if (fullPOColIdx === -1) fullPOColIdx = 161; // Col FF (162nd column, 0-indexed)
  }

  const rawMatchedItems: Array<{
    rowIdx: number;
    salesPartNo: string;
    globalStyleCode: string;
    reservedQty: number;
    inventoryGtinNo: string;
    fgmSize: string;
    originalPO: string;
    newPO: string;
  }> = [];

  let rowCounter = 0;
  for (let r = orderHeaderRow + 1; r < rawCustomerOrders.length; r++) {
    const row = rawCustomerOrders[r];
    if (!row) continue;

    const salesPartNo = cleanString(row[partColIdx]);
    if (!salesPartNo) continue;

    // Skip repeated header rows from merged multi-file uploads
    const sLower = salesPartNo.toLowerCase();
    if (sLower === 'sales part no' || sLower === 'sales part' || sLower === 'part no' || sLower === 'sku') {
      continue;
    }

    const reservedQty = cleanNumber(row[qtyColIdx]);
    if (reservedQty <= 0) continue;

    // Lookup in SKU sheet (or fallback to row columns)
    const skuInfo = skuMap.get(salesPartNo);
    const globalStyleCode =
      skuInfo?.globalStyleCode ||
      (styleColIdx >= 0 && cleanString(row[styleColIdx]) ? cleanString(row[styleColIdx]) : '') ||
      cleanString(row[1]) ||
      salesPartNo.split('-')[0] ||
      'NA';
    const inventoryGtinNo =
      skuInfo?.inventoryGtinNo ||
      cleanString(row[3]) ||
      '0';
    const fgmSize =
      skuInfo?.fgmSize ||
      (sizeColIdx >= 0 && cleanString(row[sizeColIdx]) ? cleanFgmSize(row[sizeColIdx]) : '') ||
      cleanFgmSize(row[4]) ||
      'NA';

    // Extract PO: check fullPOColIdx, then Col 161 (Col FF), fallback to defaultPONo only if empty
    let rawPO = '';
    if (fullPOColIdx >= 0 && row[fullPOColIdx] !== undefined) {
      rawPO = cleanString(row[fullPOColIdx]);
    }
    if (!rawPO && row[161] !== undefined) {
      rawPO = cleanString(row[161]);
    }

    const originalPO = extractCleanPONumber(rawPO, defaultPONo);

    rawMatchedItems.push({
      rowIdx: rowCounter++,
      salesPartNo,
      globalStyleCode,
      reservedQty,
      inventoryGtinNo,
      fgmSize,
      originalPO,
      newPO: '',
    });
  }

  // 5. Initial Sort by Original PO (asc) and Style (asc)
  rawMatchedItems.sort((a, b) => {
    if (a.originalPO !== b.originalPO) {
      return a.originalPO.localeCompare(b.originalPO);
    }
    return a.globalStyleCode.localeCompare(b.globalStyleCode);
  });

  // 6. Batching Logic by Original PO Block
  const originalPOMap = new Map<string, string>();
  let blockStart = 0;

  while (blockStart < rawMatchedItems.length) {
    const currentPOVal = rawMatchedItems[blockStart].originalPO;
    let blockEnd = blockStart;

    while (
      blockEnd + 1 < rawMatchedItems.length &&
      rawMatchedItems[blockEnd + 1].originalPO === currentPOVal
    ) {
      blockEnd++;
    }

    const blockSlice = rawMatchedItems.slice(blockStart, blockEnd + 1);

    if (isNewProcess) {
      processBlockNewProcess(blockSlice, currentPOVal, isMRP, mrpSet, originalPOMap);
    } else {
      processBlockClassic(blockSlice, currentPOVal, isMRP, mrpSet, originalPOMap);
    }

    blockStart = blockEnd + 1;
  }

  // 7. Sort by New PO (asc) and Style (asc)
  rawMatchedItems.sort((a, b) => {
    if (a.newPO !== b.newPO) {
      return a.newPO.localeCompare(b.newPO);
    }
    return a.globalStyleCode.localeCompare(b.globalStyleCode);
  });

  // 8. Assign PO Serial Numbers sequentially per New PO
  const newCustomerOrder: NewCustomerOrderRow[] = [];
  let currentSerial = 1;
  let lastNewPO = '';

  for (let i = 0; i < rawMatchedItems.length; i++) {
    const item = rawMatchedItems[i];
    if (i === 0 || item.newPO !== lastNewPO) {
      currentSerial = 1;
      lastNewPO = item.newPO;
    } else {
      currentSerial++;
    }

    newCustomerOrder.push({
      salesPartNo: item.salesPartNo,
      globalStyleCode: item.globalStyleCode,
      reservedQty: item.reservedQty,
      inventoryGtinNo: item.inventoryGtinNo,
      fgmSize: item.fgmSize,
      originalPONo: item.originalPO,
      newPONo: item.newPO,
      poSerialNo: currentSerial,
    });
  }

  // 9. Generate OutBound Detail (39 columns)
  const outboundDetail: (string | number | null)[][] = [OUTBOUND_DETAIL_HEADERS];
  for (const item of newCustomerOrder) {
    const row: (string | number | null)[] = new Array(39).fill(null);
    row[4] = 'NEW';
    row[5] = 'NUGE';
    row[6] = 'AMANTE';
    row[8] = item.newPONo;
    row[9] = item.poSerialNo;
    row[11] = item.inventoryGtinNo; // Display item number (GTIN)
    row[15] = item.reservedQty;
    row[23] = 'EA';
    row[27] = item.salesPartNo;
    row[28] = item.fgmSize;
    row[29] = item.globalStyleCode;
    row[30] = 'NA';
    row[31] = 'NA';
    row[32] = item.salesPartNo;
    row[33] = 1;
    row[34] = 'NA';
    row[35] = 'NA';
    row[36] = 'NA';
    row[37] = 'NA';
    outboundDetail.push(row);
  }

  // 10. Generate OutBound MASTER (101 columns)
  const outboundMaster: (string | number | null)[][] = [OUTBOUND_MASTER_HEADERS];
  const seenMasterPOs = new Set<string>();

  for (const item of newCustomerOrder) {
    if (!seenMasterPOs.has(item.newPONo)) {
      seenMasterPOs.add(item.newPONo);

      const mRow: (string | number | null)[] = new Array(101).fill(null);
      mRow[3] = 'NEW';
      mRow[4] = 'NUGE';
      mRow[5] = 'AMANTE';
      mRow[7] = item.newPONo;
      mRow[8] = item.newPONo;
      mRow[9] = 'Sales Orders';
      mRow[11] = item.newPONo;
      mRow[13] = originalPOMap.get(item.newPONo) || item.originalPONo;

      // Col CC (idx 80): 'Y'
      const ccIdx = colLetterToIndex('CC');
      if (ccIdx < mRow.length) mRow[ccIdx] = 'Y';

      // Cols AD, CL..CT: 'N'
      const nCols = ['AD', 'CL', 'CM', 'CN', 'CO', 'CP', 'CQ', 'CR', 'CT'];
      for (const colLetter of nCols) {
        const idx = colLetterToIndex(colLetter);
        if (idx < mRow.length) mRow[idx] = 'N';
      }

      outboundMaster.push(mRow);
    }
  }

  // 11. Generate Summery Sheet
  const summary: BulkSummaryRow[] = [];
  let mrpFoundCount = 0;

  for (const item of newCustomerOrder) {
    if (isMRP && mrpSet.has(item.salesPartNo)) {
      mrpFoundCount++;
    }

    const invInfo = invAggMap.get(item.salesPartNo);
    const invQty = invInfo?.totalQty || 0;
    const location = invInfo?.location || 'NOT FOUND';
    const variance = invQty - item.reservedQty;
    const status: 'NO ISSUE' | 'ISSUE' = variance < 0 ? 'ISSUE' : 'NO ISSUE';

    summary.push({
      poNo: item.newPONo,
      gtin: item.inventoryGtinNo,
      salesPartNo: item.salesPartNo,
      fgmSize: item.fgmSize,
      globalStyleCode: item.globalStyleCode,
      reservedQty: item.reservedQty,
      inventoryQty: invQty,
      variance: variance,
      status: status,
      location: location,
    });
  }

  // 12. Create Button Sheet Summary
  const buttonSummary = createBulkButtonSummary(summary);

  // Compute High/Low Styles count for KPI metrics
  const styleSums = new Map<string, number>();
  for (const item of newCustomerOrder) {
    styleSums.set(
      item.globalStyleCode,
      (styleSums.get(item.globalStyleCode) || 0) + item.reservedQty
    );
  }
  let highStyleCount = 0;
  let lowStyleCount = 0;
  styleSums.forEach((qty) => {
    if (qty >= 15) highStyleCount++;
    else lowStyleCount++;
  });

  return {
    customerOrder: rawCustomerOrders,
    inventory: rawInventory,
    skuSheet: rawSkuSheet,
    cleanedInventory: cleanedInventory,
    newCustomerOrder: newCustomerOrder,
    outboundMaster: outboundMaster,
    outboundDetail: outboundDetail,
    summary: summary,
    buttonSummary: buttonSummary,
    defaultPONo: defaultPONo,
    processMode: isNewProcess ? 'new_process' : isMRP ? 'mrp' : 'normal',
    mrpFoundCount: mrpFoundCount,
    highStyleCount: highStyleCount,
    lowStyleCount: lowStyleCount,
  };
}

// ============================================================================
// Button Sheet Summary Logic (VBA: Sub CreateButtonSheetSummary)
// ============================================================================

export function createBulkButtonSummary(summary: BulkSummaryRow[]): BulkButtonSummary {
  if (!summary || summary.length === 0) {
    return {
      rows: [],
      grandTotalQty: 0,
      grandTotalGtin: 0,
      basePOGroupsCount: 0,
      totalPOsCount: 0,
    };
  }

  interface POData {
    totalQty: number;
    gtinSet: Set<string>;
    styleSet: Set<string>;
  }

  const poMap = new Map<string, POData>();

  for (const row of summary) {
    if (!row.poNo) continue;
    let data = poMap.get(row.poNo);
    if (!data) {
      data = {
        totalQty: 0,
        gtinSet: new Set<string>(),
        styleSet: new Set<string>(),
      };
      poMap.set(row.poNo, data);
    }

    data.totalQty += row.reservedQty;
    if (row.gtin) data.gtinSet.add(row.gtin);
    if (row.globalStyleCode) data.styleSet.add(row.globalStyleCode);
  }

  // Assign color palette based on Base PO
  const basePOColorMap = new Map<string, string>();
  let colorIdx = 0;

  poMap.forEach((_, poNo) => {
    const base = getBasePO(poNo);
    if (!basePOColorMap.has(base)) {
      basePOColorMap.set(
        base,
        BASE_PO_COLOR_PALETTE[colorIdx % BASE_PO_COLOR_PALETTE.length]
      );
      colorIdx++;
    }
  });

  const rows: BulkButtonRow[] = [];
  let grandTotalQty = 0;
  let grandTotalGtin = 0;

  poMap.forEach((data, poNo) => {
    const base = getBasePO(poNo);
    const color = basePOColorMap.get(base) || '#DBEAFE';
    const styleList = Array.from(data.styleSet).join(', ');

    rows.push({
      pickId: poNo,
      pickQty: data.totalQty,
      gtinCount: data.gtinSet.size,
      styleList: styleList,
      basePO: base,
      bgColor: color,
    });

    grandTotalQty += data.totalQty;
    grandTotalGtin += data.gtinSet.size;
  });

  return {
    rows,
    grandTotalQty,
    grandTotalGtin,
    basePOGroupsCount: basePOColorMap.size,
    totalPOsCount: poMap.size,
  };
}

// ============================================================================
// High-Speed ExcelJS Export
// Method 1: ExportToExcel (Split files per Original PO + separate MRP workbooks)
// Method 2: ExportToExcel2 (Single combined file + separate MRP workbooks)
// ============================================================================

export async function exportBulkWorkbooksZip(
  state: BulkWorkbookState,
  masterMrpRows: string[][],
  mode: 'split_pos' | 'combined_pos'
): Promise<Blob> {
  const zip = new JSZip();

  // 1. Identify Original PO to New PO mapping
  const origToNewMap = new Map<string, Set<string>>();
  const mrpNewPOs = new Set<string>();

  for (const row of state.newCustomerOrder) {
    if (!origToNewMap.has(row.originalPONo)) {
      origToNewMap.set(row.originalPONo, new Set());
    }
    origToNewMap.get(row.originalPONo)!.add(row.newPONo);

    if (row.newPONo.toUpperCase().includes('MRP')) {
      mrpNewPOs.add(row.newPONo);
    }
  }

  // 2. Export MRP Files (Duplicating matching MRP master rows by reservedQty)
  if (state.processMode !== 'normal' && mrpNewPOs.size > 0 && masterMrpRows.length > 1) {
    const mrpHeaderRow = masterMrpRows[0];
    const mrpDataMap = new Map<string, string[]>();

    for (let r = 1; r < masterMrpRows.length; r++) {
      const part = cleanString(masterMrpRows[r][0]);
      if (part && !mrpDataMap.has(part)) {
        mrpDataMap.set(part, masterMrpRows[r]);
      }
    }

    // Group items by MRP New PO
    const mrpGroupItems = new Map<string, Map<string, number>>();
    for (const item of state.newCustomerOrder) {
      if (item.newPONo.toUpperCase().includes('MRP')) {
        if (!mrpGroupItems.has(item.newPONo)) {
          mrpGroupItems.set(item.newPONo, new Map());
        }
        const g = mrpGroupItems.get(item.newPONo)!;
        g.set(item.salesPartNo, (g.get(item.salesPartNo) || 0) + item.reservedQty);
      }
    }

    for (const [mrpPO, partMap] of mrpGroupItems.entries()) {
      const mrpWb = new ExcelJS.Workbook();
      const wsMrp = mrpWb.addWorksheet('MRP Export');

      // Add Headers
      const hRow = wsMrp.addRow(mrpHeaderRow);
      hRow.font = { bold: true };
      hRow.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFDCDCDC' },
      };

      for (const [part, qty] of partMap.entries()) {
        const mrpRowData = mrpDataMap.get(part);
        if (mrpRowData) {
          // Duplicate row qty times matching VBA: For k = 1 To qtyToExport: wsMRP.Rows(mrpFindRow).Copy
          for (let k = 0; k < qty; k++) {
            wsMrp.addRow(mrpRowData);
          }
        }
      }

      wsMrp.columns.forEach((col) => {
        col.alignment = { horizontal: 'center' };
      });

      const buffer = await mrpWb.xlsx.writeBuffer();
      zip.file(`${sanitizeFileName(mrpPO)}.xlsx`, buffer);
    }
  }

  // 3. Export Pick Generator Files
  if (mode === 'split_pos') {
    // Export one workbook per Original PO
    for (const [origPO, newPOSet] of origToNewMap.entries()) {
      const wb = new ExcelJS.Workbook();

      // Filter rows for this Original PO
      const filteredMaster = [
        state.outboundMaster[0],
        ...state.outboundMaster.slice(1).filter((r) => newPOSet.has(String(r[7]))),
      ];
      const filteredDetail = [
        state.outboundDetail[0],
        ...state.outboundDetail.slice(1).filter((r) => newPOSet.has(String(r[8]))),
      ];
      const filteredSummary = state.summary.filter((r) => newPOSet.has(r.poNo));

      // Sheet 1: OutBound MASTER
      const wsM = wb.addWorksheet('OutBound MASTER');
      filteredMaster.forEach((r, idx) => {
        const cleanRow = idx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
        const row = wsM.addRow(cleanRow);
        if (idx === 0) row.font = { bold: true };
      });

      // Sheet 2: OutBound Detail
      const wsD = wb.addWorksheet('OutBound Detail');
      filteredDetail.forEach((r, idx) => {
        const cleanRow = idx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
        const row = wsD.addRow(cleanRow);
        if (idx === 0) row.font = { bold: true };
      });

      // Sheet 3: Summery
      const wsS = wb.addWorksheet('Summery');
      const sH = wsS.addRow(BULK_SUMMARY_HEADERS);
      sH.font = { bold: true };
      sH.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFDCDCDC' },
      };

      for (const item of filteredSummary) {
        const sRow = wsS.addRow([
          item.poNo,
          item.gtin,
          item.salesPartNo,
          item.fgmSize,
          item.globalStyleCode,
          item.reservedQty,
          item.inventoryQty,
          item.variance,
          item.status,
          item.location,
        ]);

        if (item.variance < 0) {
          sRow.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFFFC8C8' },
          };
          sRow.getCell(9).font = { color: { argb: 'FFFF0000' }, bold: true };
        } else {
          sRow.getCell(9).font = { color: { argb: 'FF008000' }, bold: true };
        }
      }

      // Sheet 4: Button Summary
      addStyledButtonSheet(wb, state.buttonSummary);

      const fileName = `${sanitizeFileName(origPO)} - AMANTE PICK.xlsx`;
      const buf = await wb.xlsx.writeBuffer();
      zip.file(fileName, buf);
    }
  } else {
    // Combined single file
    const wb = new ExcelJS.Workbook();

    // Sheet 1: OutBound MASTER
    const wsM = wb.addWorksheet('OutBound MASTER');
    state.outboundMaster.forEach((r, idx) => {
      const cleanRow = idx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
      const row = wsM.addRow(cleanRow);
      if (idx === 0) row.font = { bold: true };
    });

    // Sheet 2: OutBound Detail
    const wsD = wb.addWorksheet('OutBound Detail');
    state.outboundDetail.forEach((r, idx) => {
      const cleanRow = idx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
      const row = wsD.addRow(cleanRow);
      if (idx === 0) row.font = { bold: true };
    });

    // Sheet 3: Summery
    const wsS = wb.addWorksheet('Summery');
    const sH = wsS.addRow(BULK_SUMMARY_HEADERS);
    sH.font = { bold: true };
    sH.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFDCDCDC' },
    };

    for (const item of state.summary) {
      const sRow = wsS.addRow([
        item.poNo,
        item.gtin,
        item.salesPartNo,
        item.fgmSize,
        item.globalStyleCode,
        item.reservedQty,
        item.inventoryQty,
        item.variance,
        item.status,
        item.location,
      ]);

      if (item.variance < 0) {
        sRow.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFC8C8' },
        };
        sRow.getCell(9).font = { color: { argb: 'FFFF0000' }, bold: true };
      } else {
        sRow.getCell(9).font = { color: { argb: 'FF008000' }, bold: true };
      }
    }

    // Sheet 4: Button Summary
    addStyledButtonSheet(wb, state.buttonSummary);

    const firstPO = state.newCustomerOrder[0]?.originalPONo || 'COMBINED_ORDERS';
    const fileName = `${sanitizeFileName(firstPO)} - AMANTE PICK.xlsx`;
    const buf = await wb.xlsx.writeBuffer();
    zip.file(fileName, buf);
  }

  return await zip.generateAsync({ type: 'blob' });
}

export function addStyledButtonSheet(wb: ExcelJS.Workbook, summary: BulkButtonSummary | null) {
  if (!summary || summary.rows.length === 0) return;

  const ws = wb.addWorksheet('Button');

  // Row 4: Headers
  ws.getRow(1).values = [];
  ws.getRow(2).values = [];
  ws.getRow(3).values = [];

  const hRow = ws.getRow(4);
  hRow.values = BUTTON_SUMMARY_HEADERS;
  hRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
  hRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF1E40AF' }, // Modern Tailwind Blue-800 header
  };
  hRow.alignment = { horizontal: 'center' };

  let currentR = 5;
  for (const r of summary.rows) {
    const row = ws.getRow(currentR++);
    row.values = [r.pickId, r.pickQty, r.gtinCount, r.styleList];
    row.font = { bold: true, size: 10, color: { argb: 'FF0F172A' } };
    row.alignment = { horizontal: 'center' };

    // Hex to ARGB without #
    const argb = 'FF' + (r.bgColor || '#DBEAFE').replace('#', '').toUpperCase();
    row.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: argb },
    };
  }

  // Grand Total row
  const gtRow = ws.getRow(currentR);
  gtRow.values = ['GRAND TOTAL', summary.grandTotalQty, summary.grandTotalGtin, ''];
  gtRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
  gtRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF047857' }, // Modern Tailwind Emerald-700
  };
  gtRow.alignment = { horizontal: 'center' };

  ws.columns = [
    { width: 22 },
    { width: 14 },
    { width: 14 },
    { width: 45 },
  ];
}

// ============================================================================
// Clipboard Rich HTML Table Copy Helpers (Pastes with FULL colors in Email & Excel)
// ============================================================================

export async function copyBulkButtonTableForEmail(summary: BulkButtonSummary): Promise<void> {
  if (!summary || summary.rows.length === 0) {
    throw new Error('No Button Summary data to copy.');
  }

  const htmlRows = summary.rows
    .map((r) => {
      const bg = r.bgColor || '#DBEAFE';
      return `<tr style="background-color:${bg};color:#0F172A;">
        <td style="background-color:${bg};border:1px solid #CBD5E1;padding:7px 12px;text-align:center;font-weight:800;font-family:Consolas,monospace;font-size:11pt;color:#0F172A;">${r.pickId}</td>
        <td style="background-color:${bg};border:1px solid #CBD5E1;padding:7px 12px;text-align:center;font-weight:700;font-size:11pt;color:#0F172A;">${r.pickQty.toLocaleString()}</td>
        <td style="background-color:${bg};border:1px solid #CBD5E1;padding:7px 12px;text-align:center;font-weight:700;font-size:11pt;color:#0F172A;">${r.gtinCount}</td>
        <td style="background-color:${bg};border:1px solid #CBD5E1;padding:7px 12px;text-align:left;font-weight:500;font-size:10pt;color:#0F172A;">${r.styleList}</td>
      </tr>`;
    })
    .join('');

  const html = `<table style="border-collapse:collapse;width:100%;max-width:850px;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;font-size:11pt;border:2px solid #1E40AF;box-shadow:0 4px 6px -1px rgba(0,0,0,0.1);">
    <thead>
      <tr style="background-color:#1E40AF;color:#FFFFFF;font-weight:800;text-align:center;font-size:11pt;">
        <th style="background-color:#1E40AF;border:1px solid #1D4ED8;padding:9px 12px;text-align:center;color:#FFFFFF;font-weight:800;letter-spacing:0.5px;">PICK ID</th>
        <th style="background-color:#1E40AF;border:1px solid #1D4ED8;padding:9px 12px;text-align:center;color:#FFFFFF;font-weight:800;letter-spacing:0.5px;">PICK QTY</th>
        <th style="background-color:#1E40AF;border:1px solid #1D4ED8;padding:9px 12px;text-align:center;color:#FFFFFF;font-weight:800;letter-spacing:0.5px;">GTIN</th>
        <th style="background-color:#1E40AF;border:1px solid #1D4ED8;padding:9px 12px;text-align:left;color:#FFFFFF;font-weight:800;letter-spacing:0.5px;">STYLE</th>
      </tr>
    </thead>
    <tbody>
      ${htmlRows}
    </tbody>
    <tfoot>
      <tr style="background-color:#047857;color:#FFFFFF;font-weight:800;font-size:11.5pt;">
        <td style="background-color:#047857;border:1px solid #065F46;padding:9px 12px;text-align:center;color:#FFFFFF;font-weight:800;letter-spacing:0.5px;">GRAND TOTAL</td>
        <td style="background-color:#047857;border:1px solid #065F46;padding:9px 12px;text-align:center;color:#FFFFFF;font-weight:800;">${summary.grandTotalQty.toLocaleString()}</td>
        <td style="background-color:#047857;border:1px solid #065F46;padding:9px 12px;text-align:center;color:#FFFFFF;font-weight:800;">${summary.grandTotalGtin.toLocaleString()}</td>
        <td style="background-color:#047857;border:1px solid #065F46;padding:9px 12px;text-align:left;font-style:italic;color:#FFFFFF;font-size:10pt;opacity:0.95;">
          ${summary.rows.length} Total Batches Across ${summary.basePOGroupsCount} Groups
        </td>
      </tr>
    </tfoot>
  </table>`;

  const plainLines: string[] = [
    ['PICK ID', 'PICK QTY', 'GTIN', 'STYLE'].join('\t'),
  ];
  for (const r of summary.rows) {
    plainLines.push([r.pickId, String(r.pickQty), String(r.gtinCount), r.styleList].join('\t'));
  }
  plainLines.push(['GRAND TOTAL', String(summary.grandTotalQty), String(summary.grandTotalGtin), ''].join('\t'));
  const plainText = plainLines.join('\n');

  if (navigator.clipboard && window.ClipboardItem) {
    try {
      const item = new ClipboardItem({
        'text/html': new Blob([html], { type: 'text/html' }),
        'text/plain': new Blob([plainText], { type: 'text/plain' }),
      });
      await navigator.clipboard.write([item]);
      return;
    } catch {
      // fallback
    }
  }

  // Fallback using temporary container
  const div = document.createElement('div');
  div.innerHTML = html;
  div.style.position = 'fixed';
  div.style.opacity = '0';
  div.style.pointerEvents = 'none';
  document.body.appendChild(div);
  const range = document.createRange();
  range.selectNode(div);
  const sel = window.getSelection();
  if (sel) {
    sel.removeAllRanges();
    sel.addRange(range);
    document.execCommand('copy');
    sel.removeAllRanges();
  }
  document.body.removeChild(div);
}

export async function copyBulkSummaryTableForEmail(rows: BulkSummaryRow[]): Promise<void> {
  if (!rows || rows.length === 0) {
    throw new Error('No Summary data to copy.');
  }

  const htmlRows = rows
    .map((r, idx) => {
      const isEven = idx % 2 === 0;
      const rowBg = isEven ? '#FFFFFF' : '#F8FAFC';
      const statusBg = r.status === 'ISSUE' ? '#FFE4E6' : '#D1FAE5';
      const statusColor = r.status === 'ISSUE' ? '#9F1239' : '#065F46';

      return `<tr style="background-color:${rowBg};color:#0F172A;">
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;font-weight:700;">${r.poNo}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;font-family:Consolas,monospace;">${r.gtin}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;font-weight:600;">${r.salesPartNo}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;">${r.fgmSize}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;">${r.globalStyleCode}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;font-weight:700;">${r.reservedQty}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;">${r.inventoryQty}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;">${r.variance}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;background-color:${statusBg};color:${statusColor};font-weight:800;">${r.status}</td>
        <td style="border:1px solid #CBD5E1;padding:5px 8px;text-align:center;">${r.location}</td>
      </tr>`;
    })
    .join('');

  const html = `<table style="border-collapse:collapse;width:100%;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;font-size:10pt;border:2px solid #1E40AF;">
    <thead>
      <tr style="background-color:#1E40AF;color:#FFFFFF;font-weight:800;text-align:center;font-size:10pt;">
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">PO No</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">GTIN</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">Sales Part No</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">FGM Size</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">Global Style</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">Reserved Qty</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">Inventory Qty</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">Variance</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">Status</th>
        <th style="border:1px solid #1D4ED8;padding:7px 8px;color:#FFFFFF;">Location</th>
      </tr>
    </thead>
    <tbody>
      ${htmlRows}
    </tbody>
  </table>`;

  const plainLines: string[] = [
    BULK_SUMMARY_HEADERS.join('\t'),
  ];
  for (const r of rows) {
    plainLines.push([
      r.poNo,
      r.gtin,
      r.salesPartNo,
      r.fgmSize,
      r.globalStyleCode,
      String(r.reservedQty),
      String(r.inventoryQty),
      String(r.variance),
      r.status,
      r.location,
    ].join('\t'));
  }
  const plainText = plainLines.join('\n');

  if (navigator.clipboard && window.ClipboardItem) {
    try {
      const item = new ClipboardItem({
        'text/html': new Blob([html], { type: 'text/html' }),
        'text/plain': new Blob([plainText], { type: 'text/plain' }),
      });
      await navigator.clipboard.write([item]);
      return;
    } catch {}
  }

  await navigator.clipboard.writeText(plainText);
}
