/**
 * ============================================================================
 * MODULE: AMANTE ASN & Inbound Middleware Automation Engine
 * PURPOSE: Consolidates Customer Packing List (Bulk or ADV), matches Master SKU,
 *          generates sequential Cartons & HU IDs, builds Middleware Upload files
 *          (ASN Details, Inbound Orders, Item Master with 63/67 cols), and exports
 *          standardized PL and Mail Share reports.
 * ============================================================================
 */

import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';

// ----------------------------------------------------------------------------
// Interfaces & Types
// ----------------------------------------------------------------------------

export interface AsnConfig {
  invoiceNumber: string;
  startingCtnNumber: number;
  huIdPrefix: string; // e.g. "AMNT12032026"
  clientCode: string; // "AMANTE"
  whId: string; // "NUGE"
  inventoryType: string; // "FG"
  classId: string; // "NGCLAMANTE"
}

export interface PlLineItem {
  poNo: string;
  ctnNo: number;
  ctnFrom: number;
  ctnTo: number;
  ctnCount: number;
  style: string;
  color: string;
  size: string;
  qty: number;
  partNo: string;
  description: string;
  gtin: string;
  invoiceNo: string;
  supplierHu: string;
  mailSupplierHu?: string;
  huId: string;
  cbmFactor: number;
}

export interface AsnProcessResult {
  advPlRows: PlLineItem[];
  asnMasterRows: any[][];
  asnDetailRows: any[][];
  asnMailDetailRows?: any[][];
  poMasterRows: any[][];
  poDetailRows: any[][];
  skuMasterRows: any[][];
  skuUomRows: any[][];
  distinctOrders?: string[];
  kpis: {
    totalPieces: number;
    totalCartons: number;
    totalCbm: number;
    uniqueStyles: number;
    uniqueSkus: number;
    newItemMasterCount: number;
  };
  sequence: {
    startingCarton: number;
    lastCartonNo: number;
    lastHuId: string;
    nextStartingCarton: number;
    prefix: string;
  };
  invoiceNumber: string;
  timestamp: string;
}

export interface SkuLookupRecord {
  partNo: string;
  gtin: string;
  description: string;
  style: string;
  color: string;
  size: string;
}

export interface RawItemRecord {
  warehouseId: string;
  clientCode: string;
  rawItemNumber: string;
  cleanGtin: string;
  inventoryType: string;
  description: string;
  uom: string;
  classId: string;
  alternateItemNumber?: string;
  style?: string;
  color?: string;
  size?: string;
}

// ----------------------------------------------------------------------------
// Header Definitions (Exact match to Middleware System templates)
// ----------------------------------------------------------------------------

export const ASN_MASTER_HEADERS = [
  'HOST_SUP_PK_LST_MASTER_ID',
  'HOST_GROUP_ID',
  'RECORD_CREATE_DATE',
  'PROCESSING_CODE',
  'WH_ID',
  'CLIENT_CODE',
  'SPL_NUMBER',
  'DISPLAY_SPL_NUMBER',
  'VENDOR_CODE',
  'STATUS',
  'CARRIER_SCAC',
  'DELIVERY_DATE',
  'SHIP_FROM_NAME',
  'SHIP_FROM_PHONE',
  'SHIP_FROM_ADDR1',
  'SHIP_FROM_ADDR2',
  'SHIP_FROM_CITY',
  'SHIP_FROM_STATE',
  'SHIP_FROM_POSTAL_CODE',
  'SHIP_FROM_COUNTRY_CODE',
  'SHIP_FROM_ATTENTION',
];

export const ASN_DETAIL_HEADERS = [
  'HOST_ASN_DETAIL_ID',
  'HOST_GROUP_ID',
  'RECORD_CREATE_DATE',
  'PROCESSING_CODE',
  'WH_ID',
  'CLIENT_CODE',
  'ASN_NUMBER',
  'DISPLAY_ASN_NUMBER',
  'ASN_LINE_NUMBER',
  'ITEM_NUMBER',
  'DISPLAY_ITEM_NUMBER',
  'SCHEDULE_NUMBER',
  'HU_ID',
  'SUPPLIER_HU',
  'LOT_NUMBER',
  'QUANTITY',
  'PO_LINE_NUMBER',
  'PO_NUMBER',
  'DISPLY_PO_NUMBER',
  'GEN_ATTRIBUTE_VALUE1',
  'GEN_ATTRIBUTE_VALUE2',
  'GEN_ATTRIBUTE_VALUE3',
  'GEN_ATTRIBUTE_VALUE4',
  'GEN_ATTRIBUTE_VALUE5',
  'GEN_ATTRIBUTE_VALUE6',
  'GEN_ATTRIBUTE_VALUE7',
  'GEN_ATTRIBUTE_VALUE8',
  'GEN_ATTRIBUTE_VALUE9',
  'GEN_ATTRIBUTE_VALUE10',
  'GEN_ATTRIBUTE_VALUE11',
  'TYPE_QC',
  'UOM',
  'S_UOM',
  'S_QTY',
  'PACKAGE_TYPE',
  'GROSS_WEIGHT',
  'NET_WEIGHT',
  'SUPPLIER_DESC',
];

export const PO_MASTER_HEADERS = [
  'HOST_PO_MASTER_ID',
  'HOST_GROUP_ID',
  'RECORD_CREATE_DATE',
  'PROCESSING_CODE',
  'WH_ID',
  'CLIENT_CODE',
  'PO_NUMBER',
  'DISPLAY_PO_NUMBER',
  'PO_TYPE',
  'VENDOR_CODE',
  'STATUS',
  'TEMP_LINK_ID',
  'RESIDENTIAL_FLAG',
  'SHIP_FROM_NAME',
  'SHIP_FROM_ADDR1',
  'SHIP_FROM_ADDR2',
  'SHIP_FROM_CITY',
  'SHIP_FROM_STATE',
  'SHIP_FROM_POSTAL_CODE',
  'SHIP_FROM_COUNTRY_CODE',
  'SHIP_FROM_ATTENTION',
  'SHIP_FROM_PHONE',
  'SHIP_FROM_FAX',
  'CARRIER_SCAC',
  'CARRIER_MODE',
  'SERVICE_LEVEL',
  'FREIGHT_TERMS',
];

export const PO_DETAILS_HEADERS = [
  'HOST_PO_DETAIL_ID',
  'HOST_PO_MASTER_ID',
  'HOST_GROUP_ID',
  'RECORD_CREATE_DATE',
  'PROCESSING_CODE',
  'WH_ID',
  'CLIENT_CODE',
  'PO_NUMBER',
  'DISPLY_PO_NUMBER',
  'LINE_NUMBER',
  'ITEM_NUMBER',
  'DISPLAY_ITEM_NUMBER',
  'SCHEDULE_NUMBER',
  'QUANTITY',
  'VENDOR_ITEM_NUMBER',
  'DELIVERY_DATE',
  'ORIGINATOR',
  'ORDER_UOM',
  'SPECIAL_PROCESSING',
  'SPECIAL_PROC_LOCATION_ID',
  'DISTRO_PROCESS',
  'CARRIER_ID',
  'TEMP_LINK_ID',
  'VAS_PROFILE_CODE',
  'GEN_ATTRIBUTE_VALUE1',
  'GEN_ATTRIBUTE_VALUE2',
  'GEN_ATTRIBUTE_VALUE3',
  'GEN_ATTRIBUTE_VALUE4',
  'GEN_ATTRIBUTE_VALUE5',
  'GEN_ATTRIBUTE_VALUE6',
  'GEN_ATTRIBUTE_VALUE7',
  'GEN_ATTRIBUTE_VALUE8',
  'GEN_ATTRIBUTE_VALUE9',
  'GEN_ATTRIBUTE_VALUE10',
  'GEN_ATTRIBUTE_VALUE11',
  'EARLIEST_SHIP_DATE',
  'LATEST_SHIP_DATE',
  'EARLIEST_DELIVERY_DATE',
  'LATEST_DELIVERY_DATE',
];

export const SKU_MASTER_HEADERS = [
  'HOST_ITEM_MASTER_ID',
  'HOST_GROUP_ID',
  'RECORD_CREATE_DATE',
  'PROCESSING_CODE',
  'WH_ID',
  'CLIENT_CODE',
  'ITEM_NUMBER',
  'DISPLAY_ITEM_NUMBER',
  'DESCRIPTION',
  'UOM',
  'INVENTORY_TYPE',
  'SHELF_LIFE',
  'ALT_ITEM_NUMBER',
  'STD_HAND_QTY',
  'INSPECTION_CODE',
  'SERIALIZED',
  'LOT_CONTROL',
  'REORDER_POINT',
  'REORDER_QTY',
  'CYCLE_COUNT_CLASS',
  'CLASS_ID',
  'PICK_LOCATION',
  'STACKING_SEQ',
  'VER_FLAG',
  'UPC',
  'UNIT_WEIGHT',
  'UNIT_VOLUME',
  'TARE_WEIGHT',
  'HAZ_MATERIAL',
  'PICK_PUT_ID',
  'SUGGESTED_DISPOSITION',
  'COMPATIBILITY_NAME',
  'LO',
  'FREIGHT_CLASS_CODE',
  'TEMP_LINK_ID',
  'GEN_ATTRIBUTE_CONTROL1',
  'GEN_ATTRIBUTE_CONTROL2',
  'GEN_ATTRIBUTE_CONTROL3',
  'GEN_ATTRIBUTE_CONTROL4',
  'GEN_ATTRIBUTE_CONTROL5',
  'GEN_ATTRIBUTE_CONTROL6',
  'GEN_ATTRIBUTE_CONTROL7',
  'GEN_ATTRIBUTE_CONTROL8',
  'GEN_ATTRIBUTE_CONTROL9',
  'GEN_ATTRIBUTE_CONTROL10',
  'GEN_ATTRIBUTE_CONTROL11',
  'AUTO_GEN_SERIAL',
  'CREATED_BY',
  'CREATED_DATE',
  'UPDATED_BY',
  'UPDATED_DATE',
  'USER_VCH1',
  'USER_VCH2',
  'USER_VCH3',
  'USER_VCH4',
  'USER_VCH5',
  'USER_VCH6',
  'USER_NUM1',
  'USER_NUM2',
  'USER_NUM3',
  'USER_NUM4',
  'PACKAGE_TYPE',
  'EXPIRATION_DATE_CONTROL',
];

export const SKU_UOM_HEADERS = [
  'HOST_ITEM_UOM_ID',
  'HOST_ITEM_MASTER_ID',
  'HOST_GROUP_ID',
  'RECORD_CREATE_DATE',
  'PROCESSING_CODE',
  'ITEM_NUMBER',
  'DISPLAY_ITEM_NUMBER',
  'WH_ID',
  'CLIENT_CODE',
  'UOM',
  'CONVERSION_FACTOR',
  'PACKAGE_WEIGHT',
  'UNITS_PER_LAYER',
  'LAYERS_PER_UOM',
  'UOM_WEIGHT',
  'PICKABLE',
  'BOX_TYPE',
  'LENGTH',
  'WIDTH',
  'HEIGHT',
  'NO_OVERHANG_ON_TOP',
  'STACK_CODE',
  'BATCH',
  'USE_ORIENTATION_DATA',
  'TURNABLE',
  'ON_BOTTOM_OK',
  'ON_SIDE_OK',
  'ON_END_OK',
  'BOTTOM_ONLY',
  'TOP_ONLY',
  'MAX_IN_LAYER',
  'MAX_SUPPORT_WEIGHT',
  'STACK_INDEX',
  'CONTAINER_VALUE',
  'LOAD_SEPARATELY',
  'NESTING_HEIGHT_INCREASE',
  'NESTED_VOLUME',
  'UNIT_VOLUME',
  'PATTERN',
  'PRIORITY',
  'STATUS',
  'UOM_PROMPT',
  'DEFAULT_RECEIPT_UOM',
  'DEFAULT_PICK_UOM',
  'CLASS_ID',
  'PICK_PUT_ID',
  'CONVEYABLE',
  'STD_HAND_QTY',
  'MIN_HAND_QTY',
  'MAX_HAND_QTY',
  'DEFAULT_PICK_AREA',
  'GTIN',
  'SHIPPABLE_UOM',
  'CREATED_BY',
  'CREATED_DATE',
  'UPDATED_BY',
  'UPDATED_DATE',
  'USER_VCH1',
  'USER_VCH2',
  'USER_VCH3',
  'USER_VCH4',
  'USER_VCH5',
  'USER_VCH6',
  'USER_NUM1',
  'USER_NUM2',
  'USER_NUM3',
  'USER_NUM4',
];

export const ADV_PL_HEADERS = [
  'PO No',
  'Ctn No',
  'Description',
  'Part No',
  'Size',
  'Qty',
  'GTIN NO',
  'INVOICE',
];

// ----------------------------------------------------------------------------
// Helper Utilities
// ----------------------------------------------------------------------------

export function cleanText(val: any): string {
  if (val === undefined || val === null) return '';
  return String(val).trim();
}

export function cleanNumeric(val: any): number {
  if (val === undefined || val === null || val === '') return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val).replace(/,/g, '').trim();
  const n = parseFloat(cleaned);
  return isNaN(n) ? 0 : n;
}

/**
 * Remove "AMANTE-" prefix if present and handle scientific notation
 */
export function cleanGtinString(val: any): string {
  let s = cleanText(val);
  if (s.toUpperCase().startsWith('AMANTE-')) {
    s = s.substring(7).trim();
  } else if (s.toUpperCase().startsWith('AMANTE_')) {
    s = s.substring(7).trim();
  } else if (s.toUpperCase().startsWith('AMANTE')) {
    s = s.substring(6).trim();
    if (s.startsWith('-') || s.startsWith('_')) s = s.substring(1).trim();
  }
  // Check for scientific notation like 8.903129461627E12
  if (s.includes('e') || s.includes('E')) {
    const num = Number(s);
    if (!isNaN(num) && num > 0) {
      // BigInt or fixed string to avoid precision loss
      try {
        s = BigInt(Math.round(num)).toString();
      } catch {
        s = num.toFixed(0);
      }
    }
  }
  // Strip trailing .0
  if (s.endsWith('.0')) {
    s = s.substring(0, s.length - 2);
  }
  return s.trim();
}

/**
 * Strips client prefix (e.g. AMANTE-, AMANTE_) if already attached to order number
 */
export function cleanOrderNumber(ord: any, clientPrefix: string = 'AMANTE'): string {
  let s = cleanText(ord);
  if (!s) return '';
  const prefixDash = `${clientPrefix.toUpperCase()}-`;
  const prefixUnderscore = `${clientPrefix.toUpperCase()}_`;
  if (s.toUpperCase().startsWith(prefixDash)) {
    s = s.substring(prefixDash.length).trim();
  } else if (s.toUpperCase().startsWith(prefixUnderscore)) {
    s = s.substring(prefixUnderscore.length).trim();
  }
  return s;
}

/**
 * Accurately parse style code, color description, and garment size from Amante item descriptions.
 * Examples:
 * - "E SHIMMERING WHISPER NON WIRED BRA BRA123401(BRA123401_) WINDSOR WINE 32B" -> { style: "BRA123401", color: "WINDSOR WINE", size: "32B" }
 * - "E AMORE DEMI BRA BRA09301(BRA09301_) COPPER COIN 34C" -> { style: "BRA09301", color: "COPPER COIN", size: "34C" }
 * - "E FLORAL ROMANCE BRA10301(BCFR31_S1030) BLACK 38D" -> { style: "BRA10301", color: "BLACK", size: "38D" }
 * - "E CASUAL CHIC PAN10901(PGCC01_S1009) BLACK L" -> { style: "PAN10901", color: "BLACK", size: "L" }
 */
export function parseStyleColorSizeFromDesc(desc: string): {
  style: string;
  color: string;
  size: string;
} {
  let style = '';
  let color = '';
  let size = '';
  if (!desc) return { style, color, size };

  // 1. Extract style code: usually before/inside parentheses, e.g. BRA123401(BRA123401_)
  const parenMatch = desc.match(/\b([A-Z0-9_-]{5,15})\s*\(([^)]+)\)/i);
  if (parenMatch) {
    style = parenMatch[1];
  } else {
    const singleParen = desc.match(/\(([^)]+)\)/);
    if (singleParen) style = singleParen[1].replace(/_+$/, '');
  }

  // 2. Extract after closing parenthesis ')'
  const parenIdx = desc.lastIndexOf(')');
  const suffix = parenIdx !== -1 ? desc.substring(parenIdx + 1).trim() : desc.trim();

  // 3. Match size at end of suffix
  // Sizes: cup sizes (32B, 34C, 36DD, 40B, 42C), alpha (XS, S, M, L, XL, XXL, 2XL, 3XL, 4XL, FREE, FS), numeric (28, 30, 32, 34, 36)
  const sizeRegex = /\b([0-9]{2}[A-Z]{1,2}|X{0,2}[SML]|XXL|[2-4]XL|FREE|FS|[0-9]{2,3})\b$/i;
  const sizeMatch = suffix.match(sizeRegex);
  if (sizeMatch) {
    size = sizeMatch[1].toUpperCase();
    const colorPart = suffix.substring(0, sizeMatch.index).trim();
    if (colorPart) {
      color = colorPart;
    }
  }

  return { style, color, size };
}

/**
 * Builds Middleware Supplier HU with a max character limit of 30.
 * Format: {order}-{color}-{ctnNum}{suffix}
 * Only shortens/abbreviates color if the total length exceeds 30 characters.
 */
export function buildSupplierHu(
  orderNo: string,
  color: string,
  ctnNum: number | string,
  suffix: string
): string {
  const ord = cleanText(orderNo);
  const rawCol = cleanText(color).toUpperCase();
  const ctnStr = `${ctnNum}${suffix}`;

  // Strip spaces from color name (e.g. WINDSOR WINE -> WINDSORWINE)
  const colCompact = rawCol.replace(/\s+/g, '') || 'CMB4';

  // Try full unshortened name first
  const fullHu = `${ord}-${colCompact}-${ctnStr}`;
  if (fullHu.length <= 30) {
    return fullHu;
  }

  // If length > 30, abbreviate common words first
  let abbrCol = rawCol
    .replace(/\bWATER\b/g, 'WTR')
    .replace(/\bCOLOUR\b/g, 'CLR')
    .replace(/\bCOLOR\b/g, 'CLR')
    .replace(/\bFLORAL\b/g, 'FLRL')
    .replace(/\bPRINT\b/g, 'PRT')
    .replace(/\bSANDALWOOD\b/g, 'SNDLWD')
    .replace(/\bBLOSSOM\b/g, 'BLSM')
    .replace(/\s+/g, '');

  const huWithAbbr = `${ord}-${abbrCol}-${ctnStr}`;
  if (huWithAbbr.length <= 30) {
    return huWithAbbr;
  }

  // If still > 30, truncate color to fit within exactly 30 characters
  const fixedLen = ord.length + 1 + 1 + ctnStr.length; // `${ord}-${...}-${ctnStr}`
  const maxColorLen = Math.max(3, 30 - fixedLen);
  abbrCol = abbrCol.substring(0, maxColorLen);

  const finalHu = `${ord}-${abbrCol}-${ctnStr}`;
  return finalHu.substring(0, 30);
}

/**
 * Suffix generator matching VBA GetSuffix: 0->A, 1->B, 25->Z, 26->AA, etc.
 */
export function getLetterSuffix(idx: number): string {
  const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
  let result = '';
  let n = idx + 1; // 1-based
  while (n > 0) {
    result = letters[(n - 1) % 26] + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

/**
 * Weight factor lookup based on piece count in carton (from VBA HUID_08A)
 */
export function getWeightFactor(itemCountInCtn: number): number {
  switch (itemCountInCtn) {
    case 1:
      return 0.033;
    case 2:
      return 0.015;
    case 3:
      return 0.011;
    case 4:
      return 0.008;
    case 5:
      return 0.006;
    case 6:
      return 0.005;
    case 7:
    case 8:
    case 9:
      return 0.004;
    case 10:
    case 11:
      return 0.003;
    default:
      return itemCountInCtn >= 12 ? 0.003 : 0.002;
  }
}

export function formatTimestamp(d: Date = new Date()): string {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  const ss = String(d.getSeconds()).padStart(2, '0');
  return `${y}${m}${day}_${hh}${mm}${ss}`;
}

export function getDefaultHuIdPrefix(d: Date = new Date()): string {
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `AMNT${dd}${mm}${yyyy}`;
}

// ----------------------------------------------------------------------------
// File Parsing Functions
// ----------------------------------------------------------------------------

export async function parseExcelTo2D(file: File): Promise<any[][]> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true, raw: false });
  // Find first sheet that actually has rows
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (ws && ws['!ref']) {
      const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }) as any[][];
      if (data && data.length > 1) {
        return data;
      }
    }
  }
  const firstSheetName = wb.SheetNames[0];
  if (!firstSheetName) return [];
  const ws = wb.Sheets[firstSheetName];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }) as any[][];
}

/**
 * Parse Items.xlsx (as shown in user image)
 * Col A: Warehouse ID, Col B: Client Code, Col C: Item Number (AMANTE-gtin),
 * Col D: Inventory Type, Col E: Description, Col F: UOM, Col H: Class ID
 */
export function parseItemsMasterReport(rawRows: any[][]): RawItemRecord[] {
  const records: RawItemRecord[] = [];
  if (!rawRows || rawRows.length < 2) return records;

  // Find header row (check first 5 rows for 'item number' or 'warehouse')
  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(rawRows.length, 5); i++) {
    const rowStr = (rawRows[i] || []).map((c) => cleanText(c).toLowerCase()).join(' ');
    if (rowStr.includes('item number') || (rowStr.includes('warehouse') && rowStr.includes('client'))) {
      headerRowIdx = i;
      break;
    }
  }

  let colWh = -1;
  let colClient = -1;
  let colItem = -1;
  let colInvType = -1;
  let colDesc = -1;
  let colUom = -1;
  let colClass = -1;
  let colAlt = -1;

  const headers = (rawRows[headerRowIdx] || []).map((h) => cleanText(h).toLowerCase());

  // Pass 1: Exact matches (avoids 'alternate item number' collision)
  headers.forEach((h, idx) => {
    if (h === 'item number' || h === 'item_number' || h === 'item no' || h === 'item' || h === 'display_item_number' || h === 'display item number') {
      colItem = idx;
    } else if (h === 'warehouse id' || h === 'warehouse' || h === 'wh_id' || h === 'wh id') {
      colWh = idx;
    } else if (h === 'client code' || h === 'client' || h === 'client_code') {
      colClient = idx;
    } else if (h === 'inventory type' || h === 'inventory_type' || h === 'inv type') {
      colInvType = idx;
    } else if (h === 'description' || h === 'item description' || h === 'item_description' || h === 'desc') {
      colDesc = idx;
    } else if (h === 'uom' || h === 'unit' || h === 'uon') {
      colUom = idx;
    } else if (h === 'class id' || h === 'class_id' || h === 'class') {
      colClass = idx;
    } else if (h === 'alternate_item_number' || h === 'alternate item number' || h === 'alt item number' || h === 'part no' || h === 'part_no') {
      colAlt = idx;
    }
  });

  // Pass 2: Fallback searches (strictly ignoring 'alternate')
  if (colItem === -1) {
    headers.forEach((h, idx) => {
      if (!h.includes('alternate') && (h.includes('item number') || h.includes('item_no') || h.includes('item'))) {
        colItem = idx;
      }
    });
  }
  if (colWh === -1) {
    headers.forEach((h, idx) => {
      if (h.includes('warehouse') || h.includes('wh')) colWh = idx;
    });
  }
  if (colClient === -1) {
    headers.forEach((h, idx) => {
      if (h.includes('client')) colClient = idx;
    });
  }
  if (colInvType === -1) {
    headers.forEach((h, idx) => {
      if (h.includes('inventory') || h.includes('inv')) colInvType = idx;
    });
  }
  if (colDesc === -1) {
    headers.forEach((h, idx) => {
      if (h.includes('desc')) colDesc = idx;
    });
  }
  if (colUom === -1) {
    headers.forEach((h, idx) => {
      if (h === 'uom' || h === 'uon' || h.startsWith('uom')) colUom = idx;
    });
  }
  if (colClass === -1) {
    headers.forEach((h, idx) => {
      if (h.includes('class')) colClass = idx;
    });
  }
  if (colAlt === -1) {
    headers.forEach((h, idx) => {
      if (h.includes('alternate') || h.includes('alt_item')) colAlt = idx;
    });
  }

  // Pass 3: Positional fallbacks based on standard template
  if (colItem === -1) colItem = 2; // Column C
  if (colWh === -1) colWh = 0;     // Column A
  if (colClient === -1) colClient = 1; // Column B
  if (colInvType === -1) colInvType = 3; // Column D
  if (colDesc === -1) colDesc = 4; // Column E
  if (colUom === -1) colUom = 5;   // Column F
  if (colClass === -1) colClass = 7; // Column H

  for (let r = headerRowIdx + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row) continue;
    const rawItem = cleanText(row[colItem]);
    if (!rawItem) continue;

    const cleanGtin = cleanGtinString(rawItem);
    const desc = cleanText(row[colDesc]);
    const altItem = colAlt !== -1 ? cleanText(row[colAlt]) : '';
    const parsed = parseStyleColorSizeFromDesc(desc);

    records.push({
      warehouseId: cleanText(row[colWh]) || 'NUGE',
      clientCode: cleanText(row[colClient]) || 'AMANTE',
      rawItemNumber: rawItem,
      cleanGtin,
      inventoryType: cleanText(row[colInvType]) || 'FG',
      description: desc,
      uom: cleanText(row[colUom]) || 'PCS',
      classId: cleanText(row[colClass]) || 'NGCLAMANTE',
      alternateItemNumber: altItem,
      style: parsed.style,
      color: parsed.color,
      size: parsed.size,
    });
  }

  return records;
}

// ----------------------------------------------------------------------------
// Core Packing List Unpivoting & Standardization
// ----------------------------------------------------------------------------

/**
 * Standardize customer packing list:
 * Supports Bulk format (size matrix across columns F to AF) OR ADV format.
 */
export function standardizeCustomerPl(
  rawPlRows: any[][],
  skuLookupMap: Map<string, SkuLookupRecord>,
  detectedInvoice: string = 'EMRTN31226',
  itemRecordsMap?: Map<string, RawItemRecord>
): PlLineItem[] {
  if (!rawPlRows || rawPlRows.length === 0) return [];

  // 1. Check if this is a Matrix / Bulk format (Format 2 or Format 3)
  // Has "From" / "To" columns and horizontal size columns (Col F to AG, etc.)
  let isMatrix = false;
  for (let r = 0; r < Math.min(rawPlRows.length, 35); r++) {
    const colA = cleanText(rawPlRows[r]?.[0]).toLowerCase();
    const colB = cleanText(rawPlRows[r]?.[1]).toLowerCase();
    if (
      colA === 'from' ||
      colA === 'ctn from' ||
      colA === 'carton from' ||
      colB === 'to' ||
      (colA.includes('from') && colB.includes('to'))
    ) {
      isMatrix = true;
      break;
    }
  }

  if (isMatrix) {
    return parseBulkPlGrid(rawPlRows, skuLookupMap, detectedInvoice, itemRecordsMap);
  }

  // 2. Check if this is an ADV format across first 10 rows
  let isAdv = false;
  let advHeaderIdx = 0;

  for (let r = 0; r < Math.min(rawPlRows.length, 10); r++) {
    const rowStr = (rawPlRows[r] || []).map((c) => cleanText(c).toLowerCase()).join(' ');
    const hasOrder = rowStr.includes('po no') || rowStr.includes('order no') || rowStr.includes('po') || rowStr.includes('order');
    const hasCtn = rowStr.includes('ctn no') || rowStr.includes('carton') || rowStr.includes('ctn');
    const hasGtin = rowStr.includes('gtin no') || rowStr.includes('gtin') || rowStr.includes('barcode') || rowStr.includes('sku') || rowStr.includes('part no');
    const hasQty = rowStr.includes('qty') || rowStr.includes('quantity') || rowStr.includes('pcs');
    if ((hasOrder || hasCtn) && hasGtin && (hasQty || rowStr.includes('part no') || rowStr.includes('sku') || rowStr.includes('gtin'))) {
      isAdv = true;
      advHeaderIdx = r;
      break;
    }
  }

  if (isAdv) {
    return parseAlreadyAdvPl(rawPlRows, detectedInvoice, advHeaderIdx, skuLookupMap, itemRecordsMap);
  }

  // Default fallback: process as Bulk / Matrix Format
  return parseBulkPlGrid(rawPlRows, skuLookupMap, detectedInvoice, itemRecordsMap);
}

function parseAlreadyAdvPl(
  rawRows: any[][],
  invoiceNo: string,
  headerRowIdx: number = 0,
  skuLookupMap?: Map<string, SkuLookupRecord>,
  itemRecordsMap?: Map<string, RawItemRecord>
): PlLineItem[] {
  const items: PlLineItem[] = [];
  const headers = (rawRows[headerRowIdx] || []).map((h) => cleanText(h).toLowerCase());

  let colPo = -1;
  let colCtn = -1;
  let colDesc = -1;
  let colPart = -1;
  let colSize = -1;
  let colQty = -1;
  let colGtin = -1;
  let colInv = -1;
  let colColor = -1;
  let colStyle = -1;

  headers.forEach((h, idx) => {
    if (h === 'po no' || h === 'order no' || h === 'po' || h === 'order' || h === 'order_no' || h === 'po_no') colPo = idx;
    else if (h === 'ctn no' || h === 'carton no' || h === 'ctn' || h === 'carton' || h === 'box' || h === 'ctn_no') colCtn = idx;
    else if (h === 'description' || h === 'desc' || h === 'part description' || h === 'item description') colDesc = idx;
    else if (h === 'part no' || h === 'part' || h === 'sku' || h === 'item no' || h === 'part_no') colPart = idx;
    else if (h === 'size') colSize = idx;
    else if (h === 'qty' || h === 'quantity' || h === 'pcs') colQty = idx;
    else if (h === 'gtin no' || h === 'gtin' || h === 'barcode' || h === 'sales gtin no' || h === 'ean' || h === 'upc') colGtin = idx;
    else if (h === 'invoice' || h === 'invoice no' || h === 'inv' || h === 'invoice_no') colInv = idx;
    else if (h === 'color' || h === 'colour') colColor = idx;
    else if (h === 'style' || h === 'style no' || h === 'style code') colStyle = idx;
  });

  if (colPo === -1) colPo = 0;
  if (colCtn === -1) colCtn = 1;

  for (let r = headerRowIdx + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row || row.length === 0) continue;

    let gtin = colGtin !== -1 ? cleanGtinString(row[colGtin]) : '';
    let part = colPart !== -1 ? cleanText(row[colPart]) : '';
    const qty = colQty !== -1 ? cleanNumeric(row[colQty]) : 1;
    if (!gtin && !part && qty <= 0) continue;

    const rawPo = colPo !== -1 ? cleanText(row[colPo]) : '';
    const rawInv = colInv !== -1 ? cleanText(row[colInv]) : '';
    const po = cleanOrderNumber(rawPo || invoiceNo);
    const inv = cleanOrderNumber(rawInv || invoiceNo || rawPo);
    const ctn = colCtn !== -1 ? cleanNumeric(row[colCtn]) || 1 : 1;
    let size = colSize !== -1 ? cleanText(row[colSize]) : '';
    let desc = colDesc !== -1 ? cleanText(row[colDesc]) : '';
    let color = colColor !== -1 ? cleanText(row[colColor]) : '';
    let style = colStyle !== -1 ? cleanText(row[colStyle]) : '';

    // Enrich from skuLookupMap (GTIN or Part No)
    const skuRec = (gtin && skuLookupMap ? skuLookupMap.get(gtin) : undefined)
                || (part && skuLookupMap ? skuLookupMap.get(part) : undefined);

    // Also check itemRecordsMap (Items.xlsx)
    const itemRec = gtin && itemRecordsMap ? itemRecordsMap.get(gtin) : undefined;

    if (skuRec) {
      if (!part && skuRec.partNo) part = skuRec.partNo;
      if (!gtin && skuRec.gtin) gtin = skuRec.gtin;
      if (skuRec.description && (!desc || desc.length < skuRec.description.length)) {
        desc = skuRec.description;
      }
      if (!style && skuRec.style) style = skuRec.style;
      if (!color && skuRec.color) color = skuRec.color;
      if (!size && skuRec.size) size = skuRec.size;
    }

    if (itemRec) {
      if (!desc && itemRec.description) desc = itemRec.description;
      else if (itemRec.description && desc && desc.length < itemRec.description.length) {
        desc = itemRec.description;
      }
      if (!part && itemRec.alternateItemNumber) part = itemRec.alternateItemNumber;
      if (!style && itemRec.style) style = itemRec.style;
      if (!color && itemRec.color) color = itemRec.color;
      if (!size && itemRec.size) size = itemRec.size;
    }

    // Fallback parsing from description if style, color, or size are still missing
    if (desc && (!style || !color || !size)) {
      const parsed = parseStyleColorSizeFromDesc(desc);
      if (!style && parsed.style) style = parsed.style;
      if (!color && parsed.color) color = parsed.color;
      if (!size && parsed.size) size = parsed.size;
    }

    if (!style) style = part || 'UNKNOWN';
    if (!color) color = 'CMB4';

    items.push({
      poNo: po,
      ctnNo: ctn,
      ctnFrom: ctn,
      ctnTo: ctn,
      ctnCount: 1,
      style,
      color,
      size,
      qty: qty > 0 ? qty : 1, // Quantity is the piece count, NEVER the GTIN!
      partNo: part,
      description: desc,
      gtin, // GTIN is the barcode string!
      invoiceNo: inv,
      supplierHu: '',
      huId: '',
      cbmFactor: 0.003,
    });
  }

  return items;
}

function parseBulkPlGrid(
  rawRows: any[][],
  skuLookupMap: Map<string, SkuLookupRecord>,
  invoiceNo: string,
  itemRecordsMap?: Map<string, RawItemRecord>
): PlLineItem[] {
  const norm = (s: string) => String(s || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();

  // Step 1: Detect invoice no in top rows if present (e.g. Row 2 Col 20 "Invoice No: 2026050701")
  let detectedInvoice = '';
  for (let r = 0; r < Math.min(rawRows.length, 25); r++) {
    const row = rawRows[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = cleanText(row[c]).toLowerCase();
      if (cell === 'invoice no' || cell === 'invoice no.' || cell === 'invoice' || cell === 'inv no') {
        for (let nextC = c + 1; nextC < Math.min(row.length, c + 6); nextC++) {
          const val = cleanText(row[nextC]);
          if (val && val !== ':') {
            detectedInvoice = val;
            break;
          }
        }
      }
    }
    if (detectedInvoice) break;
  }

  // Step 2: Find the "From" header row (e.g. Row 22 in supplier matrix PLs, or Row 0 in trimmed files)
  let headerRowIdx = -1;
  for (let r = 0; r < Math.min(rawRows.length, 40); r++) {
    const colA = cleanText((rawRows[r] || [])[0]).toLowerCase();
    const colB = cleanText((rawRows[r] || [])[1]).toLowerCase();
    if (
      colA === 'from' ||
      colA === 'ctn from' ||
      colA === 'carton from' ||
      colB === 'to' ||
      (colA.includes('from') && colB.includes('to'))
    ) {
      headerRowIdx = r;
      break;
    }
  }

  if (headerRowIdx === -1) {
    headerRowIdx = 0; // Fallback
  }

  // Step 3: Check if size headers are in headerRowIdx or headerRowIdx + 1 (2-row header support)
  let sizeRowIdx = headerRowIdx;
  let firstDataRowIdx = headerRowIdx + 1;

  if (headerRowIdx + 1 < rawRows.length) {
    const nextRow = rawRows[headerRowIdx + 1] || [];
    let nextRowHasSizes = false;
    for (let c = 5; c < nextRow.length; c++) {
      const v = cleanText(nextRow[c]).toUpperCase();
      if (
        v &&
        (/^[0-9]{2}[A-Z]{1,2}$|^[XSLM]+$|^[0-9]+$/i.test(v) ||
          v.includes('32') ||
          v.includes('34') ||
          v.includes('36') ||
          v.includes('38') ||
          v.includes('40'))
      ) {
        nextRowHasSizes = true;
        break;
      }
    }
    if (nextRowHasSizes) {
      sizeRowIdx = headerRowIdx + 1;
      firstDataRowIdx = headerRowIdx + 2;
    }
  }

  // Step 4: Detect special columns (Order No / PO No, Invoice No, Total Pcs, Style, Color)
  let colOrderNo = -1;
  let colInvoiceNo = -1;
  let colTotalPcs = -1;
  let colStyle = 3;
  let colColor = 4;

  for (const rIdx of [headerRowIdx, sizeRowIdx]) {
    const r = rawRows[rIdx] || [];
    r.forEach((h, idx) => {
      const hStr = cleanText(h).toLowerCase();
      if (
        hStr === 'order no' ||
        hStr === 'order' ||
        hStr === 'po no' ||
        hStr === 'po' ||
        hStr === 'order_no' ||
        hStr === 'po_no'
      ) {
        colOrderNo = idx;
      } else if (
        hStr === 'invoice no' ||
        hStr === 'invoice' ||
        hStr === 'inv no' ||
        hStr === 'invoice_no'
      ) {
        colInvoiceNo = idx;
      } else if (
        hStr === '(pcs)' ||
        hStr === 'total' ||
        hStr === '(pcs) total' ||
        hStr === 'total pcs' ||
        hStr === 'total (pcs)'
      ) {
        colTotalPcs = idx;
      } else if (hStr === 'style' || hStr === 'style no' || hStr === 'style code') {
        colStyle = idx;
      } else if (hStr === 'colour' || hStr === 'color' || hStr === 'shade') {
        colColor = idx;
      }
    });
  }

  // Step 5: Collect Size Headers (Columns 5 through AG or end of row)
  const sizeHeaders: { col: number; size: string }[] = [];
  const sRow = rawRows[sizeRowIdx] || [];
  const hRow = rawRows[headerRowIdx] || [];
  const maxCols = Math.max(sRow.length, hRow.length);

  for (let c = 5; c < maxCols; c++) {
    if (c === colOrderNo || c === colInvoiceNo || c === colTotalPcs) continue;
    const sVal = cleanText(sRow[c]);
    const hVal = cleanText(hRow[c]);
    const candidate = sVal || hVal;
    const candUpper = candidate.toUpperCase();

    if (
      candUpper &&
      candUpper !== 'TOTAL' &&
      candUpper !== '(PCS)' &&
      candUpper !== 'PCS' &&
      candUpper !== 'KGS' &&
      candUpper !== '(KGS)' &&
      !candUpper.includes('WEIGHT') &&
      !candUpper.includes('CBM') &&
      !candUpper.includes('ORDER') &&
      !candUpper.includes('INVOICE') &&
      !candUpper.includes('GROSS') &&
      !candUpper.includes('NETT')
    ) {
      sizeHeaders.push({ col: c, size: candidate.trim() });
    }
  }

  // Step 6: Parse Data Rows
  const items: PlLineItem[] = [];

  for (let r = firstDataRowIdx; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row || row.length === 0) continue;

    // Protection against summary table at bottom (stops at Total / Sales Order summary)
    const colAStr = cleanText(row[0]).toLowerCase();
    const colDStr = cleanText(row[colStyle]).toLowerCase();
    if (
      colAStr.includes('total') ||
      colAStr.includes('sales') ||
      colAStr.includes('summary') ||
      colAStr.includes('grand') ||
      colDStr.includes('total')
    ) {
      break;
    }

    const fromVal = cleanNumeric(row[0]);
    const toVal = cleanNumeric(row[1]);
    const style = cleanText(row[colStyle]);
    const color = cleanText(row[colColor]);

    // A valid carton row MUST have fromVal > 0, toVal >= fromVal, and non-empty style
    if (fromVal <= 0 || toVal <= 0 || toVal < fromVal || !style) continue;

    const ctnTotal = cleanNumeric(row[2]) || (toVal - fromVal + 1);
    const rowOrderNo = colOrderNo !== -1 ? cleanText(row[colOrderNo]) : '';
    const rowInvoiceNo = colInvoiceNo !== -1 ? cleanText(row[colInvoiceNo]) : '';

    const effectivePo = rowOrderNo || detectedInvoice || invoiceNo;
    const effectiveInv = rowInvoiceNo || detectedInvoice || invoiceNo;

    sizeHeaders.forEach((sh) => {
      const qVal = cleanNumeric(row[sh.col]);
      if (qVal > 0) {
        // qVal is quantity PER CARTON. Replicate for each carton in range fromVal..toVal
        for (let ctn = fromVal; ctn <= toVal; ctn++) {
          // Lookup SKU by Style + Color + Size (all 3 together)
          const normKey = `${norm(style)}_${norm(color)}_${norm(sh.size)}`;
          const key1 = `${style}-${color}-${sh.size}`.toUpperCase();
          const key2 = `${style}_${color}_${sh.size}`.toUpperCase();
          const lookup = skuLookupMap.get(normKey) || skuLookupMap.get(key1) || skuLookupMap.get(key2);

          let partNo = style;
          let gtin = '';
          let desc = `E ${style} ${color} ${sh.size}`;

          if (lookup) {
            partNo = lookup.partNo || style;
            gtin = lookup.gtin || '';
            desc = lookup.description || desc;
          } else if (itemRecordsMap) {
            for (const rec of itemRecordsMap.values()) {
              if (
                rec.style &&
                rec.color &&
                rec.size &&
                norm(rec.style) === norm(style) &&
                norm(rec.color) === norm(color) &&
                norm(rec.size) === norm(sh.size)
              ) {
                partNo = rec.alternateItemNumber || rec.rawItemNumber || style;
                gtin = rec.cleanGtin || '';
                desc = rec.description || desc;
                break;
              }
            }
          }

          items.push({
            poNo: effectivePo,
            ctnNo: ctn,
            ctnFrom: fromVal,
            ctnTo: toVal,
            ctnCount: ctnTotal,
            style,
            color,
            size: sh.size,
            qty: qVal, // Per carton quantity
            partNo,
            description: desc,
            gtin,
            invoiceNo: effectiveInv,
            supplierHu: '',
            huId: '',
            cbmFactor: 0.003,
          });
        }
      }
    });
  }

  // Sort items by Carton No
  items.sort((a, b) => a.ctnNo - b.ctnNo);
  return items;
}

// ----------------------------------------------------------------------------
// Core ASN & Inbound Processing Pipeline
// ----------------------------------------------------------------------------

export function executeAsnPipeline(
  rawPlRows: any[][],
  rawSkuRows: string[][],
  rawItemsReportRows?: any[][] | RawItemRecord[],
  config?: Partial<AsnConfig>
): AsnProcessResult {
  const invoiceNo = cleanText(config?.invoiceNumber) || 'EMRTN31226';
  const startCtn = config?.startingCtnNumber || 1;
  const huPrefix = config?.huIdPrefix || getDefaultHuIdPrefix();
  const clientCode = config?.clientCode || 'AMANTE';
  const whId = config?.whId || 'NUGE';

  // 1. Build SKU Lookup Map (Style - Color - Size, GTIN, PartNo, ItemKey -> SkuLookupRecord)
  const skuLookupMap = new Map<string, SkuLookupRecord>();
  if (rawSkuRows && rawSkuRows.length > 1) {
    const headers = rawSkuRows[0].map((h) => cleanText(h).toLowerCase());
    const colPart = headers.indexOf('sales part no') !== -1 ? headers.indexOf('sales part no') : 0;
    const colDesc = headers.indexOf('description') !== -1 ? headers.indexOf('description') : 1;
    const colGtin = headers.indexOf('sales gtin no') !== -1 ? headers.indexOf('sales gtin no') : 2;
    const colStyle = headers.indexOf('global style code') !== -1 ? headers.indexOf('global style code') : 10;
    const colColor = headers.indexOf('color description') !== -1 ? headers.indexOf('color description') : 13;
    const colSize = headers.indexOf('fgm size') !== -1 ? headers.indexOf('fgm size') : 14;
    const colKey = headers.indexOf('item key') !== -1 ? headers.indexOf('item key') : 21;

    for (let r = 1; r < rawSkuRows.length; r++) {
      const row = rawSkuRows[r];
      if (!row) continue;
      const partNo = cleanText(row[colPart]);
      const desc = cleanText(row[colDesc]);
      const gtin = cleanGtinString(row[colGtin]);
      const style = cleanText(row[colStyle]);
      const color = cleanText(row[colColor]);
      const size = cleanText(row[colSize]);
      const itemKey = colKey !== -1 ? cleanText(row[colKey]) : '';

      const entry: SkuLookupRecord = { partNo, gtin, description: desc, style, color, size };
      if (gtin) skuLookupMap.set(gtin, entry);
      if (partNo) skuLookupMap.set(partNo, entry);
      if (itemKey) skuLookupMap.set(itemKey.toUpperCase(), entry);
      const norm = (s: string) => String(s || '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
      if (style && color && size) {
        skuLookupMap.set(`${norm(style)}_${norm(color)}_${norm(size)}`, entry);
        skuLookupMap.set(`${style}-${color}-${size}`.toUpperCase(), entry);
        skuLookupMap.set(`${style}_${color}_${size}`.toUpperCase(), entry);
      }
      if ((!style || !color || !size) && desc) {
        const parsed = parseStyleColorSizeFromDesc(desc);
        if (parsed.style && parsed.color && parsed.size) {
          const parsedKey = `${norm(parsed.style)}_${norm(parsed.color)}_${norm(parsed.size)}`;
          if (!skuLookupMap.has(parsedKey)) {
            skuLookupMap.set(parsedKey, entry);
          }
        }
      }
    }
  }

  // 2. Parse Items Master Report if provided (with AMANTE- stripping)
  const itemRecordsMap = new Map<string, RawItemRecord>();
  const existingGtinsInItems = new Set<string>();
  const existingPartNosInItems = new Set<string>();

  const registerItemRecord = (rec: RawItemRecord) => {
    if (rec.cleanGtin) {
      itemRecordsMap.set(rec.cleanGtin, rec);
      const cleanUpper = rec.cleanGtin.trim().toUpperCase();
      existingGtinsInItems.add(cleanUpper);
      const noZeroes = cleanUpper.replace(/^0+/, '');
      if (noZeroes) existingGtinsInItems.add(noZeroes);
    }
    if (rec.rawItemNumber) {
      const c = cleanGtinString(rec.rawItemNumber).trim().toUpperCase();
      if (c) {
        existingGtinsInItems.add(c);
        const noZ = c.replace(/^0+/, '');
        if (noZ) existingGtinsInItems.add(noZ);
      }
    }
    if (rec.alternateItemNumber) {
      const alt = cleanText(rec.alternateItemNumber).trim().toUpperCase();
      if (alt) existingPartNosInItems.add(alt);
    }
  };

  if (Array.isArray(rawItemsReportRows) && rawItemsReportRows.length > 0) {
    if (typeof rawItemsReportRows[0] === 'object' && !Array.isArray(rawItemsReportRows[0])) {
      (rawItemsReportRows as RawItemRecord[]).forEach(registerItemRecord);
    } else if (rawItemsReportRows.length > 1) {
      const records = parseItemsMasterReport(rawItemsReportRows as any[][]);
      records.forEach(registerItemRecord);
    }
  }

  // 3. Standardize Packing List
  const plItems = standardizeCustomerPl(rawPlRows, skuLookupMap, invoiceNo, itemRecordsMap);
  if (plItems.length === 0) {
    throw new Error('No valid packing list items could be parsed. Check your PL sheet format.');
  }

  // 4. Group items by carton to compute HU IDs and weight factors
  const ctnGroups = new Map<number, PlLineItem[]>();
  plItems.forEach((item) => {
    const list = ctnGroups.get(item.ctnNo) || [];
    list.push(item);
    ctnGroups.set(item.ctnNo, list);
  });

  // Assign sequential HU IDs and Supplier HUs (VBA HUID_01 -> HUID_11A)
  let ctnCounter = startCtn;
  let lastAssignedHuId = '';

  ctnGroups.forEach((groupItems, ctnNum) => {
    const itemCount = groupItems.reduce((acc, it) => acc + it.qty, 0);
    const weightFactor = getWeightFactor(itemCount);

    const ctnStr = String(ctnCounter).padStart(2, '0');
    const isMultiItem = groupItems.length > 1;

    groupItems.forEach((item, itemIdx) => {
      item.cbmFactor = weightFactor;
      const suffix = isMultiItem ? getLetterSuffix(itemIdx) : '';
      item.huId = `${huPrefix}-${ctnStr}${suffix}`;
      lastAssignedHuId = item.huId;
      const colorClean = item.color ? item.color.trim() : 'CMB4';

      // Middleware: full supplier HU (max 30 chars, unshortened if <= 30)
      // SUPPLIER_HU uses the PL Order No! (e.g. T3759-WINDSORWINE-1)
      const orderForHu = cleanOrderNumber(item.poNo || invoiceNo, clientCode);
      item.supplierHu = buildSupplierHu(orderForHu, colorClean, ctnNum, suffix);

      // Mail Share: carton + suffix only (e.g. 1, 1A, 2A)
      item.mailSupplierHu = isMultiItem ? `${ctnNum}${suffix}` : `${ctnNum}`;
    });

    ctnCounter++;
  });

  // 5. Collect distinct Invoices for ASN Master & PO_MASTER (order of appearance)
  const distinctInvoices: string[] = [];
  const seenInvoices = new Set<string>();

  plItems.forEach((item) => {
    const rawInv = cleanText(item.invoiceNo || invoiceNo);
    const inv = cleanOrderNumber(rawInv, clientCode);
    if (inv && !seenInvoices.has(inv)) {
      seenInvoices.add(inv);
      distinctInvoices.push(inv);
    }
  });

  if (distinctInvoices.length === 0 && invoiceNo) {
    const cleanInv = cleanOrderNumber(invoiceNo, clientCode);
    if (cleanInv) distinctInvoices.push(cleanInv);
  }

  // 5. Build ASN Master, ASN DETAIL & Mail Share ASN DETAIL Rows
  const asnMasterRows: any[][] = [ASN_MASTER_HEADERS];
  distinctInvoices.forEach((inv) => {
    const asnMasterRow = new Array(ASN_MASTER_HEADERS.length).fill(null);
    asnMasterRow[3] = 'NEW';
    asnMasterRow[4] = whId;
    asnMasterRow[5] = clientCode;
    asnMasterRow[7] = `${clientCode}-${inv}`; // DISPLAY_SPL_NUMBER uses INVOICE
    asnMasterRow[8] = clientCode;
    asnMasterRow[9] = 'O';
    asnMasterRow[11] = 46093; // Excel date serial or current date
    asnMasterRows.push(asnMasterRow);
  });

  const asnDetailRows: any[][] = [ASN_DETAIL_HEADERS];
  const asnMailDetailRows: any[][] = [ASN_DETAIL_HEADERS];

  plItems.forEach((item, idx) => {
    const lineNum = idx + 1;
    const inv = cleanOrderNumber(item.invoiceNo || invoiceNo, clientCode);
    const ord = cleanOrderNumber(item.poNo || invoiceNo, clientCode);
    const displayItemNum = item.gtin ? String(item.gtin) : item.partNo;

    // 1. Middleware Upload ASN DETAIL row (Matches ASN Details_20261030_133701 u.xlsx)
    const row = new Array(ASN_DETAIL_HEADERS.length).fill(null);
    row[3] = 'NEW';
    row[4] = whId;
    row[5] = clientCode;
    row[7] = `${clientCode}-${inv}`; // DISPLAY_ASN_NUMBER uses INVOICE
    row[8] = lineNum;
    row[10] = displayItemNum; // String format GTIN (no scientific notation)
    row[11] = 0;
    row[12] = item.huId;
    row[13] = item.supplierHu; // Full supplier HU (e.g. T3759-WINDSORWINE-1)
    row[14] = ''; // LOT_NUMBER empty in Middleware
    row[15] = item.qty; // QUANTITY
    row[16] = lineNum;
    row[18] = `${clientCode}-${inv}`; // DISPLY_PO_NUMBER uses INVOICE
    row[19] = item.partNo; // GEN_ATTRIBUTE_VALUE1 = Part No
    row[20] = item.size;   // GEN_ATTRIBUTE_VALUE2 = Size (e.g. 32B)
    row[21] = item.style;  // GEN_ATTRIBUTE_VALUE3 = Style (e.g. BRA123401)
    row[22] = 'NA';        // GEN_ATTRIBUTE_VALUE4 = NA
    row[23] = 'NA';        // GEN_ATTRIBUTE_VALUE5 = NA
    row[24] = item.partNo; // GEN_ATTRIBUTE_VALUE6 = Part No
    row[25] = 1;           // GEN_ATTRIBUTE_VALUE7 = 1
    row[26] = 'NA';        // GEN_ATTRIBUTE_VALUE8 = NA
    row[27] = 'NA';        // GEN_ATTRIBUTE_VALUE9 = NA
    row[28] = 'NA';        // GEN_ATTRIBUTE_VALUE10 = NA
    row[29] = 'NA';        // GEN_ATTRIBUTE_VALUE11 = NA
    row[30] = 'N';
    row[31] = 'PCS';
    row[32] = 'CTN';
    row[33] = 1;
    row[34] = item.cbmFactor;
    asnDetailRows.push(row);

    // 2. Mail Share ASN DETAIL row (Matches ASN_DETAIL_20261030_133706 m.xlsx)
    const mailRow = new Array(ASN_DETAIL_HEADERS.length).fill(null);
    mailRow[3] = 'NEW';
    mailRow[4] = whId;
    mailRow[5] = clientCode;
    mailRow[7] = `${clientCode}-${inv}`; // DISPLAY_ASN_NUMBER uses INVOICE
    mailRow[8] = lineNum;
    mailRow[10] = displayItemNum;
    mailRow[11] = 0;
    mailRow[12] = item.huId;
    mailRow[13] = item.mailSupplierHu || `${item.ctnNo}`; // SUPPLIER_HU is Carton+Suffix (e.g. 1, 1A)
    mailRow[14] = ord; // LOT_NUMBER has the Order Number (e.g. T3759)
    mailRow[15] = item.qty; // QUANTITY
    mailRow[16] = lineNum;
    mailRow[18] = `${clientCode}-${inv}`; // DISPLY_PO_NUMBER uses INVOICE
    mailRow[19] = item.color || 'CMB4'; // GEN_ATTRIBUTE_VALUE1 is Color (WINDSOR WINE)
    mailRow[20] = item.size;   // GEN_ATTRIBUTE_VALUE2 is Size (32B)
    mailRow[21] = item.style;  // GEN_ATTRIBUTE_VALUE3 is Style (BRA123401)
    mailRow[22] = 'NA';        // GEN_ATTRIBUTE_VALUE4 = NA
    mailRow[23] = 'NA';        // GEN_ATTRIBUTE_VALUE5 = NA
    mailRow[24] = item.partNo; // GEN_ATTRIBUTE_VALUE6 = Part No
    mailRow[25] = 1;           // GEN_ATTRIBUTE_VALUE7 = 1
    mailRow[26] = 'NA';        // GEN_ATTRIBUTE_VALUE8 = NA
    mailRow[27] = 'NA';        // GEN_ATTRIBUTE_VALUE9 = NA
    mailRow[28] = 'NA';        // GEN_ATTRIBUTE_VALUE10 = NA
    mailRow[29] = 'NA';        // GEN_ATTRIBUTE_VALUE11 = NA
    mailRow[30] = 'N';
    mailRow[31] = 'PCS';
    mailRow[32] = 'CTN';
    mailRow[33] = 1;
    mailRow[34] = item.cbmFactor;
    asnMailDetailRows.push(mailRow);
  });

  // 6. Build PO_MASTER & PO_DETAILS Rows (Matches Inbound Orders_20261030_133701 u.xlsx)
  const poMasterRows: any[][] = [PO_MASTER_HEADERS];
  distinctInvoices.forEach((inv) => {
    const poMasterRow = new Array(PO_MASTER_HEADERS.length).fill(null);
    poMasterRow[3] = 'NEW';
    poMasterRow[4] = whId;
    poMasterRow[5] = clientCode;
    poMasterRow[7] = `${clientCode}-${inv}`; // DISPLAY_PO_NUMBER uses INVOICE
    poMasterRow[8] = 'Purchase Orders';
    poMasterRow[9] = clientCode;
    poMasterRow[10] = 'O';
    poMasterRow[12] = 'N';
    poMasterRow[26] = 'Prepaid'; // FREIGHT_TERMS: Must match "Prepaid|Collect|thirdparty"
    poMasterRows.push(poMasterRow);
  });

  const poDetailRows: any[][] = [PO_DETAILS_HEADERS];
  plItems.forEach((item, idx) => {
    const lineNum = idx + 1;
    const inv = cleanOrderNumber(item.invoiceNo || invoiceNo, clientCode);
    const displayItemNum = item.gtin ? String(item.gtin) : item.partNo;

    const row = new Array(PO_DETAILS_HEADERS.length).fill(null);
    row[4] = 'NEW';
    row[5] = whId;
    row[6] = clientCode;
    row[8] = `${clientCode}-${inv}`; // DISPLY_PO_NUMBER uses INVOICE
    row[9] = lineNum;
    row[11] = displayItemNum; // String format GTIN (no scientific notation)
    row[12] = 0;
    row[13] = item.qty; // QUANTITY
    row[17] = 'PCS';
    row[24] = item.partNo; // GEN_ATTRIBUTE_VALUE1 = Part No
    row[25] = item.size;   // GEN_ATTRIBUTE_VALUE2 = Size (32B)
    row[26] = item.style;  // GEN_ATTRIBUTE_VALUE3 = Style (BRA123401)
    row[27] = 'NA';        // GEN_ATTRIBUTE_VALUE4 = NA
    row[28] = 'NA';        // GEN_ATTRIBUTE_VALUE5 = NA
    row[29] = item.partNo; // GEN_ATTRIBUTE_VALUE6 = Part No
    row[30] = 1;           // GEN_ATTRIBUTE_VALUE7 = 1
    row[31] = 'NA';        // GEN_ATTRIBUTE_VALUE8 = NA
    row[32] = 'NA';        // GEN_ATTRIBUTE_VALUE9 = NA
    row[33] = 'NA';        // GEN_ATTRIBUTE_VALUE10 = NA
    row[34] = 'NA';        // GEN_ATTRIBUTE_VALUE11 = NA
    poDetailRows.push(row);
  });

  // 7. Build SKU Master (63 cols) & SKU UOM (67 cols) - Exact match to Item Master_20260617_141919.xlsx
  // IMPORTANT: Only include SKUs present in the Packing List that DO NOT exist in Items.xlsx (Items Master Report).
  // Warehouse operators upload Item Master to Middleware only to create new / missing items in the system.
  const skuMasterRows: any[][] = [SKU_MASTER_HEADERS];
  const skuUomRows: any[][] = [SKU_UOM_HEADERS];

  // Distinct GTINs from Packing List
  const distinctGtins = new Set<string>();
  plItems.forEach((it) => {
    if (it.gtin) distinctGtins.add(it.gtin);
  });

  // Filter for SKUs that are MISSING in Items.xlsx (new SKUs to be created)
  const newGtinsToCreate: string[] = [];
  distinctGtins.forEach((gtin) => {
    const cleanG = cleanGtinString(gtin).trim().toUpperCase();
    const noZG = cleanG.replace(/^0+/, '');

    const existsInItemsReport =
      itemRecordsMap.has(gtin) ||
      (cleanG && itemRecordsMap.has(cleanG)) ||
      (cleanG && existingGtinsInItems.has(cleanG)) ||
      (noZG && existingGtinsInItems.has(noZG));

    // Also check if any PL item with this GTIN has a partNo that exists in Items.xlsx
    let existsByPart = false;
    if (!existsInItemsReport && existingPartNosInItems.size > 0) {
      const plItem = plItems.find((it) => it.gtin === gtin);
      if (plItem?.partNo) {
        const cleanP = cleanText(plItem.partNo).trim().toUpperCase();
        if (cleanP && existingPartNosInItems.has(cleanP)) {
          existsByPart = true;
        }
      }
    }

    const alreadyExists = existsInItemsReport || existsByPart;

    // If Items.xlsx was provided (itemRecordsMap.size > 0), ONLY include missing SKUs
    if (itemRecordsMap.size > 0) {
      if (!alreadyExists) {
        newGtinsToCreate.push(gtin);
      }
    } else {
      // Fallback: If no Items.xlsx was uploaded, include all distinct GTINs
      newGtinsToCreate.push(gtin);
    }
  });

  newGtinsToCreate.forEach((gtin) => {
    const matchedItem = itemRecordsMap.get(gtin);
    const skuRec = skuLookupMap.get(gtin);
    const plItem = plItems.find((it) => it.gtin === gtin);
    const desc =
      skuRec?.description ||
      matchedItem?.description ||
      plItem?.description ||
      '';

    // SKU Master row (63 columns)
    const smRow = new Array(SKU_MASTER_HEADERS.length).fill(null);
    smRow[3] = 'NEW';
    smRow[4] = matchedItem?.warehouseId || whId;
    smRow[5] = matchedItem?.clientCode || clientCode;
    smRow[7] = String(gtin); // Full string barcode
    smRow[8] = desc;
    smRow[9] = matchedItem?.uom || 'PCS';
    smRow[10] = matchedItem?.inventoryType || 'FG';
    smRow[15] = 'N';
    smRow[16] = 'N';
    smRow[17] = 0;
    smRow[18] = 0;
    smRow[20] = matchedItem?.classId || 'NGCLAMANTE';
    smRow[23] = 'N';
    smRow[25] = 1;
    smRow[29] = 'AMANTE_Default';
    // GEN_ATTRIBUTE_CONTROL1 to 11 = "F"
    for (let c = 35; c <= 45; c++) {
      smRow[c] = 'F';
    }
    smRow[51] = 'N';
    smRow[61] = 'UOM';
    smRow[62] = 'N';
    skuMasterRows.push(smRow);

    // SKU UOM row (67 columns)
    const suRow = new Array(SKU_UOM_HEADERS.length).fill(null);
    suRow[4] = 'NEW';
    suRow[6] = String(gtin); // Full string barcode
    suRow[7] = matchedItem?.warehouseId || whId;
    suRow[8] = matchedItem?.clientCode || clientCode;
    suRow[9] = matchedItem?.uom || 'PCS';
    suRow[10] = 1;
    suRow[15] = 'Y';
    suRow[32] = 'K';
    suRow[38] = 'STANDARD';
    suRow[39] = 1;
    suRow[41] = 'PCS';
    suRow[42] = 'PCS';
    suRow[43] = 'PCS';
    suRow[44] = matchedItem?.classId || 'NGCLAMANTE';
    suRow[45] = 'AMANTE_Default';
    suRow[46] = 'YES';
    suRow[50] = 'PKFNG';
    suRow[52] = 'Y';
    skuUomRows.push(suRow);
  });

  // Calculate KPIs
  const totalPieces = plItems.reduce((acc, it) => acc + it.qty, 0);
  const totalCartons = ctnGroups.size;
  const totalCbm = plItems.reduce((acc, it) => acc + (it.cbmFactor || 0.003), 0);
  const uniqueStyles = new Set(plItems.map((it) => it.style)).size;

  const actualLastCtn = totalCartons > 0 ? (startCtn + totalCartons - 1) : 0;
  const actualNextCtn = totalCartons > 0 ? (actualLastCtn + 1) : startCtn;

  return {
    advPlRows: plItems,
    asnMasterRows,
    asnDetailRows,
    asnMailDetailRows,
    poMasterRows,
    poDetailRows,
    skuMasterRows,
    skuUomRows,
    distinctOrders: distinctInvoices,
    kpis: {
      totalPieces,
      totalCartons,
      totalCbm: parseFloat(totalCbm.toFixed(3)),
      uniqueStyles,
      uniqueSkus: distinctGtins.size,
      newItemMasterCount: newGtinsToCreate.length,
    },
    sequence: {
      startingCarton: startCtn,
      lastCartonNo: actualLastCtn,
      lastHuId: lastAssignedHuId,
      nextStartingCarton: actualNextCtn,
      prefix: huPrefix,
    },
    invoiceNumber: distinctInvoices.length > 0 ? distinctInvoices.join('_') : invoiceNo,
    timestamp: formatTimestamp(),
  };
}

// ----------------------------------------------------------------------------
// ExcelJS Export Functions (Exact sheet names & column schemas)
// ----------------------------------------------------------------------------

export async function exportAsnDetailsWorkbook(result: AsnProcessResult): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL AMANTE Automation Engine';

  // Sheet 1: ASN Master
  const wsMaster = wb.addWorksheet('ASN Master');
  result.asnMasterRows.forEach((r, idx) => {
    const cleanRow = idx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    wsMaster.addRow(cleanRow);
  });

  // Sheet 2: ASN DETAIL
  const wsDetail = wb.addWorksheet('ASN DETAIL');
  result.asnDetailRows.forEach((r, rowIdx) => {
    const cleanRow = rowIdx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    const row = wsDetail.addRow(cleanRow);
    if (rowIdx > 0) {
      row.getCell(11).numFmt = '@'; // Col K: DISPLAY_ITEM_NUMBER as text
      row.getCell(16).numFmt = '0.00'; // Col P: QUANTITY with two decimals
    }
  });
  wsDetail.getColumn(11).numFmt = '@';
  wsDetail.getColumn(16).numFmt = '0.00';

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportInboundOrdersWorkbook(result: AsnProcessResult): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL AMANTE Automation Engine';

  // Sheet 1: PO_MASTER
  const wsMaster = wb.addWorksheet('PO_MASTER');
  result.poMasterRows.forEach((r, idx) => {
    const cleanRow = idx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    wsMaster.addRow(cleanRow);
  });

  // Sheet 2: PO_DETAILS
  const wsDetail = wb.addWorksheet('PO_DETAILS');
  result.poDetailRows.forEach((r, rowIdx) => {
    const cleanRow = rowIdx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    const row = wsDetail.addRow(cleanRow);
    if (rowIdx > 0) {
      row.getCell(12).numFmt = '@'; // Col L: DISPLAY_ITEM_NUMBER as text
      row.getCell(14).numFmt = '0.00'; // Col N: QUANTITY with two decimals
    }
  });
  wsDetail.getColumn(12).numFmt = '@';
  wsDetail.getColumn(14).numFmt = '0.00';

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportItemMasterWorkbook(result: AsnProcessResult): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL AMANTE Automation Engine';

  // Sheet 1: SKU Master (63 cols)
  const wsMaster = wb.addWorksheet('SKU Master');
  result.skuMasterRows.forEach((r, rowIdx) => {
    const cleanRow = rowIdx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    const row = wsMaster.addRow(cleanRow);
    if (rowIdx > 0) {
      row.getCell(8).numFmt = '@'; // Col H: DISPLAY_ITEM_NUMBER as text
    }
  });
  wsMaster.getColumn(8).numFmt = '@';

  // Sheet 2: SKU UOM (67 cols)
  const wsUom = wb.addWorksheet('SKU UOM');
  result.skuUomRows.forEach((r, rowIdx) => {
    const cleanRow = rowIdx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    const row = wsUom.addRow(cleanRow);
    if (rowIdx > 0) {
      row.getCell(7).numFmt = '@'; // Col G: DISPLAY_ITEM_NUMBER as text
    }
  });
  wsUom.getColumn(7).numFmt = '@';

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportAdvPackingListWorkbook(result: AsnProcessResult): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL AMANTE Automation Engine';

  const ws = wb.addWorksheet('ADV');
  ws.addRow(ADV_PL_HEADERS);

  result.advPlRows.forEach((it) => {
    ws.addRow([
      it.poNo,
      it.ctnNo,
      it.description,
      it.partNo,
      it.size,
      it.qty,
      it.gtin ? `'${it.gtin}` : '',
      it.invoiceNo,
    ]);
  });

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export async function exportMailShareAsnWorkbook(result: AsnProcessResult): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL AMANTE Automation Engine';

  const wsMaster = wb.addWorksheet('ASN Master');
  result.asnMasterRows.forEach((r, idx) => {
    const cleanRow = idx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    wsMaster.addRow(cleanRow);
  });

  const wsDetail = wb.addWorksheet('ASN DETAIL');
  const detailRows = result.asnMailDetailRows || result.asnDetailRows;
  detailRows.forEach((r, rowIdx) => {
    const cleanRow = rowIdx === 0 ? r : r.map((v) => (v === '' || v === undefined ? null : v));
    const row = wsDetail.addRow(cleanRow);
    if (rowIdx > 0) {
      row.getCell(11).numFmt = '@'; // Col K: DISPLAY_ITEM_NUMBER as text
      row.getCell(16).numFmt = '0.00'; // Col P: QUANTITY with two decimals
    }
  });
  wsDetail.getColumn(11).numFmt = '@';
  wsDetail.getColumn(16).numFmt = '0.00';

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/**
 * Export All Middleware Upload Files + Standardized PL into a single ZIP package
 */
export async function exportCompleteAsnZip(result: AsnProcessResult): Promise<Blob> {
  const zip = new JSZip();
  const ts = result.timestamp;

  const [blobAsn, blobPo, blobItem, blobAdv, blobMail] = await Promise.all([
    exportAsnDetailsWorkbook(result),
    exportInboundOrdersWorkbook(result),
    exportItemMasterWorkbook(result),
    exportAdvPackingListWorkbook(result),
    exportMailShareAsnWorkbook(result),
  ]);

  // Folder 1: Middleware Upload file
  const folderMw = zip.folder('Middleware Upload file');
  folderMw?.file(`ASN Details_${ts}.xlsx`, blobAsn);
  folderMw?.file(`Inbound Orders_${ts}.xlsx`, blobPo);
  folderMw?.file(`Item Master_${ts}.xlsx`, blobItem);

  // Folder 2: Mail Share ASN & PL
  const folderMail = zip.folder('Mail Share ASN & PL');
  folderMail?.file(`ASN_DETAIL_${ts}.xlsx`, blobMail);
  folderMail?.file(`BULK TO ADV PL CONVERTER_${ts}.xlsx`, blobAdv);

  return await zip.generateAsync({ type: 'blob' });
}

/**
 * Copy Formatted Email Table with full colors, borders & summary stats
 */
export async function copyAsnEmailTable(result: AsnProcessResult): Promise<void> {
  const { kpis, invoiceNumber, distinctOrders } = result;
  const ordersDisplay = distinctOrders && distinctOrders.length > 0 ? distinctOrders.join(', ') : invoiceNumber;

  const html = `<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:10pt;width:320px;">
    <thead>
      <tr style="background-color:#F1F5F9;font-weight:bold;text-align:center;">
        <th style="border:1px solid #CBD5E1;padding:6px 10px;">AMANTE</th>
        <th style="border:1px solid #CBD5E1;padding:6px 10px;">INBOUND</th>
      </tr>
    </thead>
    <tbody>
      <tr style="background-color:#1E293B;color:#FFFFFF;text-align:center;font-weight:bold;">
        <td colspan="2" style="border:1px solid #0F172A;padding:8px 10px;">AMANTE-${ordersDisplay}</td>
      </tr>
      <tr>
        <td style="border:1px solid #CBD5E1;padding:6px 10px;font-weight:bold;">PCS QTY:</td>
        <td style="border:1px solid #CBD5E1;padding:6px 10px;text-align:right;font-weight:bold;">${kpis.totalPieces.toLocaleString()}</td>
      </tr>
      <tr style="background-color:#F8FAFC;">
        <td style="border:1px solid #CBD5E1;padding:6px 10px;font-weight:bold;">CTN:</td>
        <td style="border:1px solid #CBD5E1;padding:6px 10px;text-align:right;font-weight:bold;">${kpis.totalCartons.toLocaleString()}</td>
      </tr>
      <tr>
        <td style="border:1px solid #CBD5E1;padding:6px 10px;font-weight:bold;">CBM:</td>
        <td style="border:1px solid #CBD5E1;padding:6px 10px;text-align:right;font-weight:bold;">${kpis.totalCbm.toFixed(3)}</td>
      </tr>
      <tr style="background-color:#DCFCE7;color:#166534;text-align:center;font-weight:bold;">
        <td colspan="2" style="border:1px solid #86EFAC;padding:6px 10px;">ASN UPLOAD READY</td>
      </tr>
    </tbody>
  </table>`;

  const plainText = `AMANTE INBOUND DETAILS:
Invoice: AMANTE-${ordersDisplay}
PCS QTY: ${kpis.totalPieces}
CTN: ${kpis.totalCartons}
CBM: ${kpis.totalCbm.toFixed(3)}
Status: ASN UPLOAD READY`;

  const blobHtml = new Blob([html], { type: 'text/html' });
  const blobText = new Blob([plainText], { type: 'text/plain' });

  const item = new ClipboardItem({
    'text/html': blobHtml,
    'text/plain': blobText,
  });

  await navigator.clipboard.write([item]);
}
