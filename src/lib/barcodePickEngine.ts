import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

// ============================================================================
// Types & Interfaces for Barcode Pick Module
// Replicating ModBulkPick VBA Logic for Customer AMANTE
// ============================================================================

export interface CustomerOrderItem {
  gtin: string;
  qty: number;
  rowIdx: number;
}

export interface AllocatedUploadRow {
  data: (string | number)[];
  isPartial: boolean;
  gtin: string;
  pickQty: number;
  sourceInvRowIndex: number;
}

export interface ShortageItem {
  gtin: string;
  requiredQty: number;
  allocatedQty: number;
  shortageQty: number;
}

export interface BarcodePickProcessResult {
  orderNo: string;
  orderDate: string;
  headers: string[];
  uploadRows: AllocatedUploadRow[];
  totalOrderLines: number;
  totalAllocatedQty: number;
  totalAllocatedRows: number;
  partialRowsCount: number;
  shortages: ShortageItem[];
  executionTimeSec: number;
}

// Clean text helper
export function cleanString(val: any): string {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

// Clean number helper
export function cleanNumber(val: any): number {
  if (val === null || val === undefined) return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val).replace(/,/g, '').trim();
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

// Extract Order Number from Filename using Regex: ([A-Za-z]\d{5,}[A-Za-z]?)
export function extractOrderNoFromFileName(fileName: string): string | null {
  const match = fileName.match(/([A-Za-z]\d{5,}[A-Za-z]?)/i);
  return match ? match[1].toUpperCase() : null;
}

// Format current date as YYYY-MM-DD
export function getFormattedCurrentDate(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

// ============================================================================
// 1. Parse Customer Order File
// ============================================================================

export async function parseCustomerOrderFile(
  file: File
): Promise<{
  items: CustomerOrderItem[];
  detectedOrderNo: string | null;
  rawRows: (string | number)[][];
}> {
  const arrayBuffer = await file.arrayBuffer();
  const wb = XLSX.read(arrayBuffer, { type: 'array', raw: false });

  // Locate "CUSTOMER ORDER" sheet or first sheet
  const targetSheetName =
    wb.SheetNames.find((s) => s.trim().toUpperCase() === 'CUSTOMER ORDER') ||
    wb.SheetNames[0];

  const ws = wb.Sheets[targetSheetName];
  if (!ws) {
    throw new Error('Could not find Customer Order sheet in the uploaded file.');
  }

  const rawRows: (string | number)[][] = XLSX.utils.sheet_to_json(ws, {
    header: 1,
    defval: '',
    blankrows: false,
  });

  if (!rawRows || rawRows.length < 2) {
    throw new Error('No customer order data found in the uploaded file.');
  }

  // Detect Columns in Header (Row 1)
  const headerRow = (rawRows[0] || []).map((h) => cleanString(h).toUpperCase());

  // Default: Col C (index 2) for GTIN, Col G (index 6) for Reserved Qty
  let colGTIN = 2; // Default Col C
  let colQty = 6;  // Default Col G

  for (let c = 0; c < headerRow.length; c++) {
    const hText = headerRow[c];
    if (hText === 'GTIN') {
      colGTIN = c;
    } else if (hText === 'RESERVED QTY') {
      colQty = c;
    } else if (hText === 'SALES QTY' && colQty === 6) {
      colQty = c;
    }
  }

  const items: CustomerOrderItem[] = [];

  for (let r = 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row) continue;

    const gtinVal = cleanString(row[colGTIN]);
    if (gtinVal && gtinVal.toUpperCase() !== 'GTIN') {
      let qVal = cleanNumber(row[colQty]);
      // Fallback check matching VBA: If colQty !== 4 and row[4] is numeric
      if (qVal <= 0 && colQty !== 4 && row[4] !== undefined) {
        const altQ = cleanNumber(row[4]);
        if (altQ > 0) qVal = altQ;
      }

      items.push({
        gtin: gtinVal,
        qty: qVal,
        rowIdx: r + 1,
      });
    }
  }

  if (items.length === 0) {
    throw new Error('No valid GTIN rows found in Customer Order sheet.');
  }

  const detectedOrderNo = extractOrderNoFromFileName(file.name);

  return {
    items,
    detectedOrderNo,
    rawRows,
  };
}

// ============================================================================
// 2. Parse Inventory File
// ============================================================================

export async function parseInventoryFile(
  file: File
): Promise<{
  headers: string[];
  rawRows: (string | number)[][];
  availableRowCount: number;
  totalAvailablePcs: number;
}> {
  const arrayBuffer = await file.arrayBuffer();
  const wb = XLSX.read(arrayBuffer, { type: 'array', raw: false });

  // Locate "INVENTORY" sheet or first sheet
  const targetSheetName =
    wb.SheetNames.find((s) => s.trim().toUpperCase() === 'INVENTORY') ||
    wb.SheetNames[0];

  const ws = wb.Sheets[targetSheetName];
  if (!ws) {
    throw new Error('Could not find INVENTORY sheet in the uploaded file.');
  }

  const rawRows: (string | number)[][] = XLSX.utils.sheet_to_json(ws, {
    header: 1,
    defval: '',
    blankrows: false,
  });

  if (!rawRows || rawRows.length < 2) {
    throw new Error('No inventory data found in INVENTORY sheet.');
  }

  // Ensure at least 62 columns matching VBA (invColsCount >= 62)
  const headerRaw = rawRows[0] || [];
  const maxCols = Math.max(headerRaw.length, 62);
  const headers: string[] = [];
  for (let c = 0; c < maxCols; c++) {
    headers.push(cleanString(headerRaw[c]) || `Column_${c + 1}`);
  }

  let availableRowCount = 0;
  let totalAvailablePcs = 0;

  // Scan available inventory
  for (let r = 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row) continue;

    const statusVal = cleanString(row[11]).toUpperCase(); // Col 12 (Col L)
    if (statusVal === 'AVAILABLE') {
      const pcs = cleanNumber(row[8]); // Col 9 (Col I)
      if (pcs > 0) {
        availableRowCount++;
        totalAvailablePcs += pcs;
      }
    }
  }

  return {
    headers,
    rawRows,
    availableRowCount,
    totalAvailablePcs,
  };
}

// ============================================================================
// 3. Sequential Allocation Engine (ModBulkPick VBA 1:1 Implementation)
// ============================================================================

export function runBarcodePickAllocation(params: {
  orderNo: string;
  orderDate?: string;
  customerOrders: CustomerOrderItem[];
  inventoryRawRows: (string | number)[][];
  headers: string[];
}): BarcodePickProcessResult {
  const tStart = performance.now();
  const {
    orderNo: rawOrderNo,
    orderDate = getFormattedCurrentDate(),
    customerOrders,
    inventoryRawRows,
    headers,
  } = params;

  const orderNo = cleanString(rawOrderNo) || 'M52200';
  const invColsCount = Math.max(headers.length, 62);

  // 1. Read inventory available quantities & index by GTIN
  // Preserving original top-to-bottom sequence
  const invAvailQty: number[] = new Array(inventoryRawRows.length).fill(0);
  const dictInvRows = new Map<string, number[]>();

  for (let r = 1; r < inventoryRawRows.length; r++) {
    const row = inventoryRawRows[r];
    if (!row) continue;

    const status = cleanString(row[11]).toUpperCase(); // Col 12 (Col L)
    if (status === 'AVAILABLE') {
      const q = cleanNumber(row[8]); // Col 9 (Col I)
      if (q > 0) {
        invAvailQty[r] = q;
        const gtin = cleanString(row[5]); // Col 6 (Col F)
        if (gtin) {
          if (!dictInvRows.has(gtin)) {
            dictInvRows.set(gtin, []);
          }
          dictInvRows.get(gtin)!.push(r);
        }
      }
    }
  }

  // 2. Sequential allocation matching customer orders in order
  const uploadRows: AllocatedUploadRow[] = [];
  let totalAllocatedQty = 0;
  let partialRowsCount = 0;
  const shortages: ShortageItem[] = [];

  for (let oIdx = 0; oIdx < customerOrders.length; oIdx++) {
    const ord = customerOrders[oIdx];
    const targetGTIN = ord.gtin;
    let needQty = ord.qty;
    let fulfilledQty = 0;

    const rowIndices = dictInvRows.get(targetGTIN);
    if (rowIndices && rowIndices.length > 0) {
      for (let k = 0; k < rowIndices.length; k++) {
        if (needQty <= 0) break;

        const rInv = rowIndices[k];
        const avail = invAvailQty[rInv];

        if (avail > 0) {
          // Clone entire inventory row
          const outData: (string | number)[] = new Array(invColsCount).fill('');
          const srcRow = inventoryRawRows[rInv] || [];
          for (let c = 0; c < invColsCount; c++) {
            outData[c] = srcRow[c] !== undefined ? srcRow[c] : '';
          }

          let pickQty = 0;
          let isPartial = false;

          if (avail <= needQty) {
            // Full row picked
            pickQty = avail;
            invAvailQty[rInv] = 0;
            needQty -= pickQty;
            isPartial = false;
          } else {
            // Partial row picked (Yellow Highlight!)
            pickQty = needQty;
            invAvailQty[rInv] = avail - pickQty;
            needQty = 0;
            isPartial = true;
            partialRowsCount++;
          }

          fulfilledQty += pickQty;
          totalAllocatedQty += pickQty;

          // Set specific allocated values matching VBA exactly:
          outData[8] = pickQty;               // Col 9 (Col I): Actual Qty
          outData[31] = 'Sample Orders';       // Col 32 (Col AF): Order Type
          outData[32] = orderNo;              // Col 33 (Col AG): Order Number
          outData[33] = orderNo;              // Col 34 (Col AH): Store Order Number
          outData[36] = orderDate;            // Col 37 (Col AK): Order Date
          outData[37] = orderNo;              // Col 38 (Col AL): Load Id

          uploadRows.push({
            data: outData,
            isPartial,
            gtin: targetGTIN,
            pickQty,
            sourceInvRowIndex: rInv,
          });
        }
      }
    }

    if (needQty > 0) {
      shortages.push({
        gtin: targetGTIN,
        requiredQty: ord.qty,
        allocatedQty: fulfilledQty,
        shortageQty: needQty,
      });
    }
  }

  const tEnd = performance.now();
  const executionTimeSec = Math.round(((tEnd - tStart) / 1000) * 100) / 100;

  return {
    orderNo,
    orderDate,
    headers,
    uploadRows,
    totalOrderLines: customerOrders.length,
    totalAllocatedQty,
    totalAllocatedRows: uploadRows.length,
    partialRowsCount,
    shortages,
    executionTimeSec,
  };
}

// ============================================================================
// 4. ExcelJS Export to UPLOAD_<OrderNo>_<Timestamp>.xlsx
// (Replicating ExportUploadFile in VBA with Yellow Highlights)
// ============================================================================

export async function exportUploadExcel(result: BarcodePickProcessResult): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL AMANTE Automation Engine';
  wb.created = new Date();

  const ws = wb.addWorksheet('UPLOAD', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 1 }],
  });

  // Write Headers (Row 1)
  const headerRow = ws.getRow(1);
  headerRow.height = 24;

  result.headers.forEach((h, idx) => {
    const cell = ws.getCell(1, idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFF1F5F9' }, // Light clean slate header
    };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF64748B' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  };

  const yellowPartialFill: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFFFF00' }, // Pure Yellow matching VBA RGB(255, 255, 0)
  };

  // Write Data Rows
  result.uploadRows.forEach((rowObj, rIdx) => {
    const excelRowIndex = rIdx + 2;
    const row = ws.getRow(excelRowIndex);
    row.height = 20;

    rowObj.data.forEach((val, cIdx) => {
      const cell = ws.getCell(excelRowIndex, cIdx + 1);
      cell.value = val;
      cell.font = { name: 'Calibri', size: 10 };
      cell.border = thinBorder;
      cell.alignment = { vertical: 'middle' };

      // Partial row highlighting (Yellow)
      if (rowObj.isPartial) {
        cell.fill = yellowPartialFill;
      }

      // Column F (index 5, 1-based 6): GTIN format as text '@'
      if (cIdx === 5) {
        cell.numFmt = '@';
        cell.alignment = { vertical: 'middle', horizontal: 'left' };
      }

      // Column I (index 8, 1-based 9): Actual Qty numeric format
      if (cIdx === 8) {
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      }

      // Column AK (index 36, 1-based 37): Order Date
      if (cIdx === 36) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      }
    });
  });

  // Auto-fit column widths (with reasonable defaults)
  result.headers.forEach((h, idx) => {
    const col = ws.getColumn(idx + 1);
    let maxLen = Math.max(String(h).length, 10);
    if (idx === 5) maxLen = 18; // GTIN
    if (idx === 8) maxLen = 12; // Actual Qty
    if (idx === 31) maxLen = 16; // Order Type
    if (idx === 32 || idx === 33 || idx === 37) maxLen = 16; // Order No / Load Id
    if (idx === 36) maxLen = 14; // Order Date
    col.width = Math.min(maxLen + 3, 35);
  });

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  // Timestamp format: YYYYMMDD_HHMMSS
  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  const timestamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
    now.getHours()
  )}${pad(now.getMinutes())}${pad(now.getSeconds())}`;

  const fileName = `UPLOAD_${result.orderNo}_${timestamp}.xlsx`;

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
