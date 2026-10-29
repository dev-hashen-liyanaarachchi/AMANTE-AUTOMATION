import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

// ============================================================================
// Types & Interfaces for CityPak Creator Macro
// ============================================================================

export interface CitypakSenderConfig {
  senderName: string;
  senderAddress: string;
  senderCity: string;
  senderContact: string;
  senderPhone: string;
  weight: number;
  senderAccount: string;
  parcelType: string;
  pieces: number;
  description: string;
}

export const DEFAULT_SENDER_CONFIG: CitypakSenderConfig = {
  senderName: 'Amante Lanka Pvt. LTD',
  senderAddress: '81/1, 3rd Lane, New Nuge Road, Peliyagoda, Sri Lanka.',
  senderCity: 'Colombo',
  senderContact: 'Minuri',
  senderPhone: '076 567 6694',
  weight: 1,
  senderAccount: 'SENDER ACCOUNT',
  parcelType: 'PARCEL',
  pieces: 1,
  description: 'Amante Brands',
};

export interface CitypakRow {
  rowIndex: number;
  pickNo: string;
  orderNo: string;        // Col B (Report Col B)
  senderName: string;     // Col C ("Amante Lanka Pvt. LTD")
  senderAddress: string;  // Col D ("81/1, 3rd Lane, New Nuge Road, Peliyagoda, Sri Lanka.")
  senderCity: string;     // Col G ("Colombo")
  senderContact: string;  // Col H ("Minuri")
  senderPhone: string;    // Col I ("076 567 6694")
  receiverName: string;   // Col K (Report Col C)
  receiverAddress: string;// Col L (Report Col J)
  receiverCity: string;   // Col O (Report Col K)
  receiverPhone: string;  // Col P (Report Col E)
  weight: number;         // Col S (1)
  senderAccount: string;  // Col T ("SENDER ACCOUNT")
  parcelType: string;     // Col U ("PARCEL")
  pieces: number;         // Col V (1)
  description: string;    // Col W ("Amante Brands")
  isCod: 'YES' | 'NO';    // Col X (Report Col G or calculated: amount > 0 ? YES : NO)
  codAmount: number;      // Col Y (Report Col H)
}

export interface CitypakSummary {
  pickNo: string;
  totalOrders: number;
  codOrdersCount: number;
  prepaidOrdersCount: number;
  totalCodAmount: number;
  totalWeight: number;
  citiesCount: number;
  topCities: { city: string; count: number }[];
}

export interface CitypakProcessResult {
  summary: CitypakSummary;
  rows: CitypakRow[];
  allAvailablePicks: { pickNo: string; count: number }[];
}

// ============================================================================
// Helpers
// ============================================================================

function cleanString(val: any): string {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

/**
 * Strips single quotes (udu koma / apostrophes: ', ’, ‘, `) and double quotes (", “, ”)
 * from text fields (Address, Name, City, etc.) because CityPak's courier upload portal
 * breaks or throws validation errors when quotes are present in bulk consignment uploads.
 * e.g. "marry's lane" -> "marrys lane", "O'Connor" -> "OConnor", "\"Lotus Villa\"" -> "Lotus Villa"
 */
export function sanitizeCpText(val: any): string {
  if (val === null || val === undefined) return '';
  return String(val)
    .replace(/['’‘`]/g, '')     // remove single quotes / apostrophes / udu koma
    .replace(/["“”]/g, '')     // remove double quotes / double koma
    .replace(/\s+/g, ' ')      // normalize any extra whitespace
    .trim();
}

function cleanNumber(val: any): number {
  if (val === null || val === undefined) return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val).replace(/,/g, '').trim();
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

// Standard Citypak 25-Column Headers (Columns A to Y)
export const CITYPAK_TIER1_HEADERS: { range: string; text: string; fill: string }[] = [
  { range: 'A1:A2', text: 'CITYPAK TRACKING', fill: 'FF000000' },
  { range: 'B1:B2', text: 'YOUR REFERENCE', fill: 'FF2F5597' },
  { range: 'C1:G1', text: "SENDER'S ADDRESS (FROM)", fill: 'FFC00000' },
  { range: 'H1:J1', text: "SENDER'S CONTACT DETAILS", fill: 'FF375623' },
  { range: 'K1:O1', text: "RECEIVER'S ADDRESS (TO)", fill: 'FFC65911' },
  { range: 'P1:R1', text: "RECEIVER'S CONTACT DETAILS", fill: 'FF375623' },
  { range: 'S1:S1', text: 'WEIGHT', fill: 'FFC65911' },
  { range: 'T1:T2', text: 'BILLING TYPE*', fill: 'FF2F5597' },
  { range: 'U1:W1', text: 'ITEM DETAILS', fill: 'FFB28900' },
  { range: 'X1:Y1', text: 'CASH ON DELIVERY', fill: 'FF1F4E79' },
];

export const CITYPAK_TIER2_COLUMNS: { col: string; text: string; fill: string }[] = [
  { col: 'C', text: 'NAME*', fill: 'FFFF0000' },
  { col: 'D', text: 'ADDRESS LINE 1*', fill: 'FFFF0000' },
  { col: 'E', text: 'ADDRESS LINE 2', fill: 'FFFF0000' },
  { col: 'F', text: 'ADDRESS LINE 3', fill: 'FFFF0000' },
  { col: 'G', text: 'ADDRESS LINE 4 - CITY*', fill: 'FFFF0000' },
  { col: 'H', text: 'CONTACT NAME', fill: 'FF548235' },
  { col: 'I', text: 'CONTACT NUMBER 1', fill: 'FF548235' },
  { col: 'J', text: 'CONTACT NUMBER 2', fill: 'FF548235' },
  { col: 'K', text: 'NAME*', fill: 'FFC65911' },
  { col: 'L', text: 'ADDRESS LINE 1*', fill: 'FFC65911' },
  { col: 'M', text: 'ADDRESS LINE 2', fill: 'FFC65911' },
  { col: 'N', text: 'ADDRESS LINE 3', fill: 'FFC65911' },
  { col: 'O', text: 'ADDRESS LINE 4 - CITY*', fill: 'FFC65911' },
  { col: 'P', text: 'CONTACT NUMBER 1*', fill: 'FF548235' },
  { col: 'Q', text: 'CONTACT NUMBER 2', fill: 'FF548235' },
  { col: 'R', text: 'NIC', fill: 'FF548235' },
  { col: 'S', text: 'g', fill: 'FFC65911' },
  { col: 'U', text: 'ITEM TYPE*', fill: 'FFB28900' },
  { col: 'V', text: 'NUMBER OF PIECES*', fill: 'FFB28900' },
  { col: 'W', text: 'DESCRIPTION', fill: 'FFB28900' },
  { col: 'X', text: 'IS CASH ON DELIVERY?*', fill: 'FF1F4E79' },
  { col: 'Y', text: 'COLLECTION AMOUNT', fill: 'FF1F4E79' },
];

// ============================================================================
// 1. PARSE REPORT FILE & DETECT AVAILABLE PICK NUMBERS
// ============================================================================

export function parseReportData(
  source: ArrayBuffer | any[][]
): {
  rawRows: any[][];
  headers: string[];
  pickCounts: { pickNo: string; count: number }[];
} {
  let rawRows: any[][] = [];

  if (source instanceof ArrayBuffer) {
    const wb = XLSX.read(source, { type: 'array', cellDates: true, raw: true });
    // Look for sheet named "Report" (case-insensitive) or first sheet
    let targetSheetName = wb.SheetNames.find(
      (n) => n.trim().toLowerCase() === 'report'
    );
    if (!targetSheetName) targetSheetName = wb.SheetNames[0];

    const ws = wb.Sheets[targetSheetName];
    rawRows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
  } else {
    rawRows = source;
  }

  if (!rawRows || rawRows.length === 0) {
    return { rawRows: [], headers: [], pickCounts: [] };
  }

  const headers = rawRows[0].map((h) => cleanString(h));
  const dataRows = rawRows.slice(1);

  // Detect Pick Numbers from Column A (Col 0) or header containing "pick"
  let pickColIdx = 0;
  for (let i = 0; i < headers.length; i++) {
    const h = headers[i].toLowerCase();
    if (h.includes('pick') || h === 'pk' || h === 'pick no' || h === 'picklist') {
      pickColIdx = i;
      break;
    }
  }

  const countsMap = new Map<string, number>();

  for (const r of dataRows) {
    if (!r || r.length === 0) continue;
    const rawVal = cleanString(r[pickColIdx]);
    if (!rawVal) continue;

    // Normalize pick numbers: e.g. "PK1637-CP" -> "PK1637" or full "PK1637-CP"
    countsMap.set(rawVal, (countsMap.get(rawVal) || 0) + 1);

    // Also track base "PK1637" if hyphenated
    const hyphenIdx = rawVal.indexOf('-');
    if (hyphenIdx > 0) {
      const base = rawVal.substring(0, hyphenIdx).trim();
      if (base !== rawVal) {
        countsMap.set(base, (countsMap.get(base) || 0) + 1);
      }
    }
  }

  const pickCounts = Array.from(countsMap.entries())
    .map(([pickNo, count]) => ({ pickNo, count }))
    .sort((a, b) => b.count - a.count);

  return { rawRows, headers, pickCounts };
}

// ============================================================================
// 2. GENERATE CITYPAK CONSIGNMENT MANIFEST BY PICK NUMBER
// ============================================================================

export function generateCitypakRows(
  rawRows: any[][],
  selectedPickNo: string,
  senderConfig: CitypakSenderConfig = DEFAULT_SENDER_CONFIG
): CitypakProcessResult {
  if (!rawRows || rawRows.length < 2) {
    return {
      summary: {
        pickNo: selectedPickNo,
        totalOrders: 0,
        codOrdersCount: 0,
        prepaidOrdersCount: 0,
        totalCodAmount: 0,
        totalWeight: 0,
        citiesCount: 0,
        topCities: [],
      },
      rows: [],
      allAvailablePicks: [],
    };
  }

  const rawHeaders = rawRows[0];
  const headers = rawHeaders.map((h) => cleanString(h).toLowerCase());
  const dataRows = rawRows.slice(1);

  // Column Index Discovery from Report Sheet
  let pickCol = 0;
  let orderCol = 1;
  let nameCol = 2;
  let emailCol = 3;
  let phoneCol = 4;
  let totalPriceCol = 5;
  let deliveryTotalCol = 6;
  let paymentGatewayCol = -1;
  let codCol = -1;
  let addrCol = -1;
  let cityCol = -1;

  for (let i = 0; i < headers.length; i++) {
    const h = headers[i].trim();
    if (h.includes('pick') || h === 'pk') {
      pickCol = i;
    } else if (h.includes('#order') || h === 'order' || h.includes('order no') || h === 'order_number' || h === 'order id') {
      orderCol = i;
    } else if (h.includes('shipping fullname') || h.includes('customer name') || h === 'name' || h.includes('recipient')) {
      nameCol = i;
    } else if (h.includes('e-mail') || h.includes('email')) {
      emailCol = i;
    } else if (h.includes('phone') || h.includes('mobile') || h.includes('contact')) {
      phoneCol = i;
    } else if (
      h.includes('payment gateway') ||
      h.includes('payment method') ||
      h.includes('payment mode') ||
      h === 'payment gateways' ||
      h === 'gateway'
    ) {
      paymentGatewayCol = i;
    } else if (
      h.includes('delivery total') ||
      h.includes('cod amount') ||
      h.includes('collection amount') ||
      h === 'delivery fee'
    ) {
      deliveryTotalCol = i;
    } else if (h.includes('total price') || h === 'total' || h === 'order total' || h === 'price') {
      totalPriceCol = i;
    } else if (h.includes('cash on del') || h.includes('is_cod') || h === 'is cod' || h === 'cod') {
      codCol = i;
    } else if (
      h.includes('shipping address') ||
      h.includes('address line 1') ||
      h === 'address' ||
      h.includes('delivery address') ||
      h.includes('receiver address')
    ) {
      addrCol = i;
    } else if (
      h.includes('shipping city') ||
      h === 'city' ||
      h === 'destination' ||
      h === 'town' ||
      h.includes('address line 4')
    ) {
      cityCol = i;
    }
  }

  // Fallbacks based on standard Amante report structure (VBA format)
  if (addrCol === -1) {
    addrCol = headers.length > 8 ? 8 : (headers.length > 9 ? 9 : 2);
  }
  if (cityCol === -1) {
    cityCol = headers.length > 10 ? 10 : -1;
  }
  if (paymentGatewayCol === -1) {
    // Scan sample rows to detect if any column contains "Prepaid" or "COD"
    for (let c = 0; c < headers.length; c++) {
      for (let r = 0; r < Math.min(dataRows.length, 5); r++) {
        const val = cleanString(dataRows[r][c]).toLowerCase();
        if (val === 'prepaid' || val.includes('cash on delivery') || val === 'cod') {
          paymentGatewayCol = c;
          break;
        }
      }
      if (paymentGatewayCol !== -1) break;
    }
  }
  if (deliveryTotalCol === -1 && headers.length > 6) {
    deliveryTotalCol = 6;
  }
  if (totalPriceCol === -1 && headers.length > 5) {
    totalPriceCol = 5;
  }

  // Normalize search query
  const cleanQuery = cleanString(selectedPickNo).toUpperCase();
  const normalizedQuery = cleanQuery.startsWith('PK') ? cleanQuery : `PK${cleanQuery}`;

  const filteredRows: any[][] = [];
  const pickCountsMap = new Map<string, number>();

  for (const r of dataRows) {
    if (!r || r.length === 0) continue;
    const rowPick = cleanString(r[pickCol]).toUpperCase();
    if (!rowPick) continue;

    pickCountsMap.set(rowPick, (pickCountsMap.get(rowPick) || 0) + 1);

    // Matching criteria matching VBA: Criteria1:="=PK" & pickNo & "*"
    if (
      !cleanQuery ||
      rowPick === cleanQuery ||
      rowPick === normalizedQuery ||
      rowPick.startsWith(cleanQuery) ||
      rowPick.startsWith(normalizedQuery) ||
      rowPick.includes(cleanQuery)
    ) {
      filteredRows.push(r);
    }
  }

  // Build Citypak Rows
  const citypakRows: CitypakRow[] = [];
  let codOrdersCount = 0;
  let prepaidOrdersCount = 0;
  let totalCodAmount = 0;
  const cityMap = new Map<string, number>();

  for (let idx = 0; idx < filteredRows.length; idx++) {
    const r = filteredRows[idx];
    const orderNo = cleanString(r[orderCol]);
    const pickNo = cleanString(r[pickCol]);
    const customerName = cleanString(r[nameCol]);
    const customerPhone = cleanString(r[phoneCol]);
    const customerAddress = addrCol !== -1 ? cleanString(r[addrCol]) : '';
    let customerCity = cityCol !== -1 ? cleanString(r[cityCol]) : '';

    // If city is empty, check fallback column 10 or extract from address
    if (!customerCity && r.length > 10 && cleanString(r[10])) {
      customerCity = cleanString(r[10]);
    }
    if (!customerCity && customerAddress) {
      const parts = customerAddress.split(',').map((p) => p.trim()).filter(Boolean);
      const candidates = parts.filter(
        (p) =>
          !/^\d{4,6}$/.test(p) &&
          !p.toLowerCase().includes('sri lanka') &&
          !p.toLowerCase().includes('district')
      );
      if (candidates.length > 0) {
        customerCity = candidates[candidates.length - 1];
      }
    }

    // Evaluate COD vs Prepaid:
    // Image 1: Payment Gateways = "Prepaid" -> Delivery Total = 0
    //          Payment Gateways = "Cash on Delivery (COD)" -> Delivery Total = 6088.75 etc.
    let isCod: 'YES' | 'NO' = 'NO';
    let codAmount = 0;

    const pgStr = paymentGatewayCol !== -1 ? cleanString(r[paymentGatewayCol]).toLowerCase() : '';
    const codFlagStr = codCol !== -1 ? cleanString(r[codCol]).toUpperCase() : '';
    const delTotal = cleanNumber(r[deliveryTotalCol]);
    const totPrice = cleanNumber(r[totalPriceCol]);

    if (pgStr) {
      if (pgStr.includes('prepaid')) {
        isCod = 'NO';
        codAmount = 0;
      } else if (pgStr.includes('cod') || pgStr.includes('cash on delivery') || pgStr.includes('cash')) {
        isCod = 'YES';
        codAmount = delTotal > 0 ? delTotal : totPrice;
      } else {
        if (delTotal > 0) {
          isCod = 'YES';
          codAmount = delTotal;
        } else {
          isCod = 'NO';
          codAmount = 0;
        }
      }
    } else if (codFlagStr) {
      if (codFlagStr === 'YES' || codFlagStr === 'Y' || codFlagStr === 'TRUE' || codFlagStr.includes('COD')) {
        isCod = 'YES';
        codAmount = delTotal > 0 ? delTotal : totPrice;
      } else {
        isCod = 'NO';
        codAmount = 0;
      }
    } else {
      if (delTotal > 0) {
        isCod = 'YES';
        codAmount = delTotal;
      } else {
        isCod = 'NO';
        codAmount = 0;
      }
    }

    if (isCod === 'YES') {
      codOrdersCount++;
      totalCodAmount += codAmount;
    } else {
      prepaidOrdersCount++;
    }

    if (customerCity) {
      const cityKey = customerCity.toUpperCase();
      cityMap.set(cityKey, (cityMap.get(cityKey) || 0) + 1);
    }

    citypakRows.push({
      rowIndex: idx + 1,
      pickNo: sanitizeCpText(pickNo),
      orderNo: sanitizeCpText(orderNo),
      senderName: sanitizeCpText(senderConfig.senderName),
      senderAddress: sanitizeCpText(senderConfig.senderAddress),
      senderCity: sanitizeCpText(senderConfig.senderCity),
      senderContact: sanitizeCpText(senderConfig.senderContact),
      senderPhone: sanitizeCpText(senderConfig.senderPhone),
      receiverName: sanitizeCpText(customerName),
      receiverAddress: sanitizeCpText(customerAddress),
      receiverCity: sanitizeCpText(customerCity),
      receiverPhone: sanitizeCpText(customerPhone),
      weight: senderConfig.weight,
      senderAccount: sanitizeCpText(senderConfig.senderAccount),
      parcelType: sanitizeCpText(senderConfig.parcelType),
      pieces: senderConfig.pieces,
      description: sanitizeCpText(senderConfig.description),
      isCod,
      codAmount: isCod === 'YES' ? codAmount : 0,
    });
  }

  const topCities = Array.from(cityMap.entries())
    .map(([city, count]) => ({ city, count }))
    .sort((a, b) => b.count - a.count)
    .slice(0, 5);

  const allAvailablePicks = Array.from(pickCountsMap.entries())
    .map(([pickNo, count]) => ({ pickNo, count }))
    .sort((a, b) => b.count - a.count);

  const summary: CitypakSummary = {
    pickNo: selectedPickNo || 'ALL',
    totalOrders: citypakRows.length,
    codOrdersCount,
    prepaidOrdersCount,
    totalCodAmount,
    totalWeight: citypakRows.length * (senderConfig.weight || 1),
    citiesCount: cityMap.size,
    topCities,
  };

  return { summary, rows: citypakRows, allAvailablePicks };
}

// ============================================================================
// 3. EXPORT CITYPAK WORKBOOK (EXACT 2-TIER OFFICIAL CP PORTAL FORMAT - IMAGES 3-5)
// ============================================================================

export async function exportCitypakExcel(
  result: CitypakProcessResult,
  filenamePrefix?: string
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL Amante Automation Engine';
  wb.lastModifiedBy = 'EFL 3PL Portal';
  wb.created = new Date();

  const { summary, rows } = result;

  // Single worksheet named "Upload Copy" - exact sheet name required by CityPak Courier Portal
  const ws = wb.addWorksheet('Upload Copy', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 2 }],
  });

  // Row heights matching original CityPak upload template
  ws.getRow(1).height = 28;
  ws.getRow(2).height = 24;

  // Column Widths (Columns A to Y)
  const colWidths: number[] = [
    18, // A: CITYPAK TRACKING
    18, // B: YOUR REFERENCE
    28, // C: SENDER NAME*
    48, // D: SENDER ADDRESS LINE 1*
    16, // E: SENDER ADDRESS LINE 2
    16, // F: SENDER ADDRESS LINE 3
    20, // G: SENDER ADDRESS LINE 4 - CITY*
    18, // H: CONTACT NAME
    18, // I: CONTACT NUMBER 1
    18, // J: CONTACT NUMBER 2
    28, // K: RECEIVER NAME*
    52, // L: RECEIVER ADDRESS LINE 1*
    16, // M: RECEIVER ADDRESS LINE 2
    16, // N: RECEIVER ADDRESS LINE 3
    20, // O: RECEIVER ADDRESS LINE 4 - CITY*
    18, // P: CONTACT NUMBER 1*
    18, // Q: CONTACT NUMBER 2
    16, // R: NIC
    10, // S: WEIGHT / g
    20, // T: BILLING TYPE*
    14, // U: ITEM TYPE*
    18, // V: NUMBER OF PIECES*
    20, // W: DESCRIPTION
    24, // X: IS CASH ON DELIVERY?*
    22, // Y: COLLECTION AMOUNT
  ];

  colWidths.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });

  // Borders
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    bottom: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    left: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    right: { style: 'thin', color: { argb: 'FFD3D3D3' } },
  };

  const headerBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
  };

  // Helper to style cells
  const styleCell = (
    cell: ExcelJS.Cell,
    val: any,
    fillArgb: string,
    fontColorArgb: string = 'FFFFFFFF',
    isBold: boolean = true,
    fontSize: number = 9,
    hAlign: 'center' | 'left' | 'right' = 'center'
  ) => {
    if (val !== undefined) cell.value = val;
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: fillArgb },
    };
    cell.font = {
      name: 'Calibri',
      size: fontSize,
      bold: isBold,
      color: { argb: fontColorArgb },
    };
    cell.alignment = {
      vertical: 'middle',
      horizontal: hAlign,
      wrapText: true,
    };
    cell.border = headerBorder;
  };

  // ==========================================================================
  // ROW 1: Tier 1 Group Category Headers (Matching Images 3, 4, 5)
  // ==========================================================================
  styleCell(ws.getCell('A1'), 'CITYPAK TRACKING', 'FF000000', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('B1'), 'YOUR REFERENCE', 'FF2F5597', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('C1'), "SENDER'S ADDRESS (FROM)", 'FFC00000', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('H1'), "SENDER'S CONTACT DETAILS", 'FF375623', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('K1'), "RECEIVER'S ADDRESS (TO)", 'FFC65911', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('P1'), "RECEIVER'S CONTACT DETAILS", 'FF375623', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('S1'), 'WEIGHT', 'FFC65911', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('T1'), 'BILLING TYPE*', 'FF2F5597', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('U1'), 'ITEM DETAILS', 'FFB28900', 'FFFFFFFF', true, 10, 'center');
  styleCell(ws.getCell('X1'), 'CASH ON DELIVERY', 'FF1F4E79', 'FFFFFFFF', true, 10, 'center');

  // Merging Row 1 Header Ranges
  ws.mergeCells('A1:A2');
  ws.mergeCells('B1:B2');
  ws.mergeCells('C1:G1');
  ws.mergeCells('H1:J1');
  ws.mergeCells('K1:O1');
  ws.mergeCells('P1:R1');
  // S1 is single cell
  ws.mergeCells('T1:T2');
  ws.mergeCells('U1:W1');
  ws.mergeCells('X1:Y1');

  // Slave cell fills for clean rendering
  ['D1', 'E1', 'F1', 'G1'].forEach((ref) => styleCell(ws.getCell(ref), undefined, 'FFC00000'));
  ['I1', 'J1'].forEach((ref) => styleCell(ws.getCell(ref), undefined, 'FF375623'));
  ['L1', 'M1', 'N1', 'O1'].forEach((ref) => styleCell(ws.getCell(ref), undefined, 'FFC65911'));
  ['Q1', 'R1'].forEach((ref) => styleCell(ws.getCell(ref), undefined, 'FF375623'));
  ['V1', 'W1'].forEach((ref) => styleCell(ws.getCell(ref), undefined, 'FFB28900'));
  ['Y1'].forEach((ref) => styleCell(ws.getCell(ref), undefined, 'FF1F4E79'));

  // Slaves of vertical merges in Row 2
  styleCell(ws.getCell('A2'), undefined, 'FF000000');
  styleCell(ws.getCell('B2'), undefined, 'FF2F5597');
  styleCell(ws.getCell('T2'), undefined, 'FF2F5597');

  // ==========================================================================
  // ROW 2: Tier 2 Field Sub-headers
  // ==========================================================================
  styleCell(ws.getCell('C2'), 'NAME*', 'FFFF0000', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('D2'), 'ADDRESS LINE 1*', 'FFFF0000', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('E2'), 'ADDRESS LINE 2', 'FFFF0000', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('F2'), 'ADDRESS LINE 3', 'FFFF0000', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('G2'), 'ADDRESS LINE 4 - CITY*', 'FFFF0000', 'FFFFFFFF', true, 9, 'center');

  styleCell(ws.getCell('H2'), 'CONTACT NAME', 'FF548235', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('I2'), 'CONTACT NUMBER 1', 'FF548235', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('J2'), 'CONTACT NUMBER 2', 'FF548235', 'FFFFFFFF', true, 9, 'center');

  styleCell(ws.getCell('K2'), 'NAME*', 'FFC65911', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('L2'), 'ADDRESS LINE 1*', 'FFC65911', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('M2'), 'ADDRESS LINE 2', 'FFC65911', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('N2'), 'ADDRESS LINE 3', 'FFC65911', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('O2'), 'ADDRESS LINE 4 - CITY*', 'FFC65911', 'FFFFFFFF', true, 9, 'center');

  styleCell(ws.getCell('P2'), 'CONTACT NUMBER 1*', 'FF548235', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('Q2'), 'CONTACT NUMBER 2', 'FF548235', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('R2'), 'NIC', 'FF548235', 'FFFFFFFF', true, 9, 'center');

  styleCell(ws.getCell('S2'), 'g', 'FFC65911', 'FFFFFFFF', true, 9, 'center');

  styleCell(ws.getCell('U2'), 'ITEM TYPE*', 'FFB28900', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('V2'), 'NUMBER OF PIECES*', 'FFB28900', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('W2'), 'DESCRIPTION', 'FFB28900', 'FFFFFFFF', true, 9, 'center');

  styleCell(ws.getCell('X2'), 'IS CASH ON DELIVERY?*', 'FF1F4E79', 'FFFFFFFF', true, 9, 'center');
  styleCell(ws.getCell('Y2'), 'COLLECTION AMOUNT', 'FF1F4E79', 'FFFFFFFF', true, 9, 'center');

  // ==========================================================================
  // ROW 3+: Data Rows (exact pastel colors matching Images 3, 4, 5)
  // ==========================================================================
  const PEACH_FILL = 'FFFCE4D6';  // Sender & Receiver Address (Cols C-G, K-O, S)
  const GREEN_FILL = 'FFE2EFDA';  // Sender & Receiver Contact (Cols H-J, P-R)
  const BLUE_FILL = 'FFD9E1F2';   // Billing Type (Col T)
  const YELLOW_FILL = 'FFFFF2CC'; // Item Details (Cols U-W)
  const WHITE_FILL = 'FFFFFFFF';  // Col A, Col B, Col X, Col Y

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const rIdx = i + 3;
    const r = ws.getRow(rIdx);
    r.height = 20;

    const rowData: {
      col: string;
      val: any;
      fill: string;
      align: 'left' | 'center' | 'right';
      numFmt?: string;
    }[] = [
      { col: 'A', val: '', fill: WHITE_FILL, align: 'center' },
      { col: 'B', val: row.orderNo, fill: WHITE_FILL, align: 'left' },
      { col: 'C', val: row.senderName, fill: PEACH_FILL, align: 'left' },
      { col: 'D', val: row.senderAddress, fill: PEACH_FILL, align: 'left' },
      { col: 'E', val: '', fill: PEACH_FILL, align: 'left' },
      { col: 'F', val: '', fill: PEACH_FILL, align: 'left' },
      { col: 'G', val: row.senderCity, fill: PEACH_FILL, align: 'left' },
      { col: 'H', val: row.senderContact, fill: GREEN_FILL, align: 'left' },
      { col: 'I', val: row.senderPhone, fill: GREEN_FILL, align: 'left' },
      { col: 'J', val: '', fill: GREEN_FILL, align: 'left' },
      { col: 'K', val: row.receiverName, fill: PEACH_FILL, align: 'left' },
      { col: 'L', val: row.receiverAddress, fill: PEACH_FILL, align: 'left' },
      { col: 'M', val: '', fill: PEACH_FILL, align: 'left' },
      { col: 'N', val: '', fill: PEACH_FILL, align: 'left' },
      { col: 'O', val: row.receiverCity, fill: PEACH_FILL, align: 'left' },
      { col: 'P', val: row.receiverPhone, fill: GREEN_FILL, align: 'left' },
      { col: 'Q', val: '', fill: GREEN_FILL, align: 'left' },
      { col: 'R', val: '', fill: GREEN_FILL, align: 'left' },
      { col: 'S', val: row.weight || 1, fill: PEACH_FILL, align: 'center' },
      { col: 'T', val: row.senderAccount || 'SENDER ACCOUNT', fill: BLUE_FILL, align: 'center' },
      { col: 'U', val: row.parcelType || 'PARCEL', fill: YELLOW_FILL, align: 'center' },
      { col: 'V', val: row.pieces || 1, fill: YELLOW_FILL, align: 'center' },
      { col: 'W', val: row.description || 'Amante Brands', fill: YELLOW_FILL, align: 'left' },
      { col: 'X', val: row.isCod, fill: WHITE_FILL, align: 'center' },
      {
        col: 'Y',
        val: row.isCod === 'YES' ? row.codAmount : 0,
        fill: WHITE_FILL,
        align: 'right',
        numFmt: '#,##0.00',
      },
    ];

    rowData.forEach((item) => {
      const c = ws.getCell(`${item.col}${rIdx}`);
      c.value = typeof item.val === 'string' ? sanitizeCpText(item.val) : item.val;
      c.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: item.fill },
      };
      c.font = {
        name: 'Calibri',
        size: 9.5,
        bold: item.col === 'X' || (item.col === 'Y' && row.isCod === 'YES'),
        color: { argb: 'FF000000' },
      };
      c.alignment = {
        vertical: 'middle',
        horizontal: item.align,
      };
      c.border = thinBorder;
      if (item.numFmt) {
        c.numFmt = item.numFmt;
      }
    });
  }

  // Generate buffer and trigger browser download
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;

  // Match VBA naming: first Order No in B3 or Pick No
  const baseName =
    filenamePrefix ||
    (rows.length > 0 && rows[0].orderNo ? rows[0].orderNo : summary.pickNo) ||
    'Upload_Copy';
  a.download = `${baseName}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ============================================================================
// 4. RICH HTML CLIPBOARD COPY (GMAIL / OUTLOOK / EXCEL READY)
// ============================================================================

export async function copyCitypakForEmail(
  result: CitypakProcessResult
): Promise<void> {
  const { summary, rows } = result;

  const html = `
<div style="font-family: Arial, sans-serif; font-size: 13px; color: #1e293b; max-width: 800px;">
  <div style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 16px; margin-bottom: 16px;">
    <h3 style="margin-top: 0; margin-bottom: 6px; color: #0f172a; font-size: 16px; font-weight: bold;">
      CityPak Dispatch Consignment Manifest — ${summary.pickNo}
    </h3>
    <p style="margin: 0 0 12px 0; color: #64748b; font-size: 12px;">
      Client: Amante Lanka Pvt. LTD | Sender: Peliyagoda Hub
    </p>

    <table style="width: 100%; border-collapse: collapse; margin-bottom: 12px; font-size: 12px;">
      <tr style="background-color: #f1f5f9; font-weight: bold;">
        <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: left;">Summary Metric</th>
        <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">Value</th>
      </tr>
      <tr>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1;">Selected Picklist (Pick No)</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold; color: #2563eb;">${summary.pickNo}</td>
      </tr>
      <tr style="background-color: #f8fafc;">
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1;">Total Consignments / Orders</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold;">${summary.totalOrders}</td>
      </tr>
      <tr style="background-color: #dcfce7;">
        <td style="padding: 6px 8px; border: 1px solid #86efac; font-weight: bold; color: #166534;">Cash On Delivery (COD) Orders</td>
        <td style="padding: 6px 8px; border: 1px solid #86efac; text-align: right; font-weight: bold; color: #166534;">${summary.codOrdersCount}</td>
      </tr>
      <tr style="background-color: #eff6ff;">
        <td style="padding: 6px 8px; border: 1px solid #bfdbfe; font-weight: bold; color: #1e40af;">Prepaid Orders</td>
        <td style="padding: 6px 8px; border: 1px solid #bfdbfe; text-align: right; font-weight: bold; color: #1e40af;">${summary.prepaidOrdersCount}</td>
      </tr>
      <tr style="background-color: #fefce8;">
        <td style="padding: 6px 8px; border: 1px solid #fde047; font-weight: bold; color: #854d0e;">Total COD Collection Value</td>
        <td style="padding: 6px 8px; border: 1px solid #fde047; text-align: right; font-weight: bold; color: #854d0e;">Rs. ${summary.totalCodAmount.toLocaleString('en-US', { minimumFractionDigits: 2 })}</td>
      </tr>
      <tr>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1;">Destination Cities</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right;">${summary.citiesCount} Cities</td>
      </tr>
    </table>
  </div>

  <h4 style="margin-bottom: 8px; color: #0f172a; font-size: 14px;">Consignment Orders (First 30 Rows)</h4>
  <table style="width: 100%; border-collapse: collapse; font-size: 11px;">
    <thead>
      <tr style="background-color: #0f172a; color: #ffffff; text-align: left;">
        <th style="padding: 6px; border: 1px solid #94a3b8;">Order No</th>
        <th style="padding: 6px; border: 1px solid #94a3b8;">Customer Name</th>
        <th style="padding: 6px; border: 1px solid #94a3b8;">Destination City</th>
        <th style="padding: 6px; border: 1px solid #94a3b8;">Phone</th>
        <th style="padding: 6px; border: 1px solid #94a3b8; text-align: center;">COD?</th>
        <th style="padding: 6px; border: 1px solid #94a3b8; text-align: right;">COD Amount</th>
      </tr>
    </thead>
    <tbody>
      ${rows
        .slice(0, 30)
        .map((row) => {
          const isCod = row.isCod === 'YES';
          const bg = isCod ? '#dcfce7' : '#ffffff';
          const txt = isCod ? '#166534' : '#1e293b';
          return `
          <tr style="background-color: ${bg}; color: ${txt};">
            <td style="padding: 5px; border: 1px solid #cbd5e1; font-weight: bold;">${row.orderNo}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1;">${row.receiverName}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1;">${row.receiverCity}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1;">${row.receiverPhone}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1; text-align: center; font-weight: bold;">${row.isCod}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold;">${row.isCod === 'YES' ? 'Rs. ' + row.codAmount.toLocaleString('en-US', { minimumFractionDigits: 2 }) : 'Rs. 0.00'}</td>
          </tr>`;
        })
        .join('')}
    </tbody>
  </table>
</div>
`;

  const plainText = `=== CITYPAK COURIER DISPATCH MANIFEST ===
Pick No: ${summary.pickNo}
Total Orders: ${summary.totalOrders}
COD Orders: ${summary.codOrdersCount}
Prepaid Orders: ${summary.prepaidOrdersCount}
Total COD Value: Rs. ${summary.totalCodAmount.toLocaleString('en-US', { minimumFractionDigits: 2 })}
Total Cities: ${summary.citiesCount}
`;

  if (navigator && navigator.clipboard && window.ClipboardItem) {
    const htmlBlob = new Blob([html], { type: 'text/html' });
    const textBlob = new Blob([plainText], { type: 'text/plain' });
    await navigator.clipboard.write([
      new window.ClipboardItem({
        'text/html': htmlBlob,
        'text/plain': textBlob,
      }),
    ]);
  } else if (navigator && navigator.clipboard) {
    await navigator.clipboard.writeText(plainText);
  }
}
