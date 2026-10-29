import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';

// ============================================================================
// Types & Interfaces for Amante Outbound Packing List (PL) Generator
// ============================================================================

export interface InventoryItem {
  rawRowIndex: number;
  palletCtn: string;      // Col C (Col 3) - Pallet / Ctn Detail (e.g. SL159673-1)
  gtin: string;           // Col F (Col 6) - Barcode / GTIN (cleaned of "AMANTE-")
  description: string;    // Col G (Col 7) - Product Description
  pcs: number;            // Col I (Col 9) - QTY / PCS
  partNo: string;         // Col T (Col 20) - Part No / SKU
  size: string;           // Col U (Col 21) - Size
  cleanOrderNo: string;   // Extracted base order no without "-1", "-2" suffix
}

export interface SummaryOrderInput {
  orderNo: string;
  expectedQty?: number;
}

export interface PackingListLineItem {
  orderNo: string;        // Col A: Order No
  ctnNo: string;          // Col B: Ctn No (e.g. SL159673-1)
  description: string;    // Col C: Description
  partNo: string;         // Col D: Part No
  size: string;           // Col E: Size
  pcs: number;            // Col F: QTY / PCS
  ctn: number;            // Col G: CTN (1)
  gtin: string;           // Col H: GTIN (text format)
}

export interface CartonGroupSpan {
  ctnNo: string;
  startRow: number;
  endRow: number;
  itemCount: number;
  totalPcs: number;
}

export interface PackingListResult {
  orderNo: string;
  timestamp: string;
  lines: PackingListLineItem[];
  cartonSpans: CartonGroupSpan[];
  plTotalQty: number;
  plTotalCtn: number;
}

export interface SummaryRowResult {
  orderNo: string;
  expectedQty: number;
  plQty: number;
  plCtn: number;
  variance: number;
  status: 'MATCH' | 'VARIANCE' | 'NOT FOUND';
}

export interface OutboundPlProcessResult {
  summaryRows: SummaryRowResult[];
  packingLists: Map<string, PackingListResult>;
  totalOrdersCount: number;
  matchedCount: number;
  varianceCount: number;
  notFoundCount: number;
  grandTotalPcs: number;
  grandTotalCtn: number;
  invRowCount: number;
}

// ============================================================================
// Helpers
// ============================================================================

export function sanitizeText(val: any): string {
  if (val === null || val === undefined) return '';
  return String(val)
    .replace(/['’‘`]/g, '')     // remove single quotes / apostrophes / udu koma
    .replace(/["“”]/g, '')     // remove double quotes / double koma
    .replace(/\s+/g, ' ')      // normalize extra spaces
    .trim();
}

function cleanString(val: any): string {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

function cleanNumber(val: any): number {
  if (val === null || val === undefined) return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val).replace(/,/g, '').trim();
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

/**
 * Extracts clean Order No by stripping trailing carton suffix like "-1", "-2", etc.
 * Matching VBA:
 * pos = InStrRev(palletCtn, "-")
 * If pos > 0 And IsNumeric(Mid(palletCtn, pos + 1)) Then
 *     orderNoClean = Left(palletCtn, pos - 1)
 */
export function extractCleanOrderNo(palletCtn: string): string {
  const s = sanitizeText(palletCtn);
  const lastHyphen = s.lastIndexOf('-');
  if (lastHyphen > 0) {
    const suffix = s.substring(lastHyphen + 1).trim();
    if (/^\d+$/.test(suffix)) {
      return s.substring(0, lastHyphen).trim();
    }
  }
  return s;
}

// ============================================================================
// 1. PARSE & CLEAN INVENTORY (HJ INVENTORY REPORT)
// ============================================================================

export function parseInventoryData(source: ArrayBuffer | any[][]): {
  items: InventoryItem[];
  rawRowCount: number;
  detectedOrders: string[];
} {
  let rawRows: any[][] = [];

  if (source instanceof ArrayBuffer) {
    const wb = XLSX.read(source, { type: 'array', cellDates: true, raw: true });
    // Look for sheet named "INV" or first sheet
    let targetSheetName = wb.SheetNames.find(
      (n) => n.trim().toUpperCase() === 'INV'
    );
    if (!targetSheetName) targetSheetName = wb.SheetNames[0];

    const ws = wb.Sheets[targetSheetName];
    rawRows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
  } else {
    rawRows = source;
  }

  if (!rawRows || rawRows.length === 0) {
    return { items: [], rawRowCount: 0, detectedOrders: [] };
  }

  // Delete 1st row if title banner (e.g. "Current Inventory Report" or "<p>")
  let startIndex = 0;
  const firstCell = cleanString(rawRows[0]?.[0]);
  if (
    firstCell.toLowerCase().includes('current inventory report') ||
    firstCell.toLowerCase().includes('<p>') ||
    firstCell.toLowerCase().includes('inventory report')
  ) {
    startIndex = 1;
  }

  if (rawRows.length <= startIndex) {
    return { items: [], rawRowCount: 0, detectedOrders: [] };
  }

  const headerRow = rawRows[startIndex].map((h) => cleanString(h).toLowerCase());
  const dataRows = rawRows.slice(startIndex + 1);

  // Column Index Discovery (Matching VBA positional defaults + intelligent name lookup)
  // VBA Reference from Generate_Packing_Lists:
  // Col C (Col 3 / index 2): Pallet / Ctn Detail -> vInv(i, 3)
  // Col F (Col 6 / index 5): Item Number (GTIN) -> vInv(i, 6)
  // Col G (Col 7 / index 6): Description -> vInv(i, 7)
  // Col I (Col 9 / index 8): Actual Qty (QTY / PCS) -> Val(vInv(i, 9))
  // Col T (Col 20 / index 19): Part No / Color -> vInv(i, 20)
  // Col U (Col 21 / index 20): Size -> vInv(i, 21)
  let ctnCol = 2;
  let gtinCol = 5;
  let descCol = 6;
  let qtyCol = 8;
  let partNoCol = 19;
  let sizeCol = 20;

  for (let i = 0; i < headerRow.length; i++) {
    const h = headerRow[i].trim();
    if (!h) continue;

    // Pallet / Carton (Col C)
    if (h === 'pallet' || h.startsWith('pallet') || h.includes('ctn detail') || h === 'carton' || h === 'ctn') {
      ctnCol = i;
    }
    // GTIN / Item Number (Col F)
    else if (h === 'item number' || h === 'item_number' || h === 'gtin' || h === 'barcode' || h === 'ean' || h === 'upc') {
      gtinCol = i;
    }
    // Description (Col G)
    else if (h === 'description' || h === 'desc' || h === 'item name' || h.startsWith('description')) {
      descCol = i;
    }
    // ACTUAL QTY / PCS (Col I / Col 9 in VBA: Val(vInv(i, 9)))
    // Strictly prioritize "Actual Qty" / "PCS" and NEVER match "Unavailable Qty", "S Qty", "Reserved Qty"!
    else if (
      h === 'actual qty' ||
      h === 'actual_qty' ||
      h === 'actual quantity' ||
      h === 'act qty' ||
      h === 'actual'
    ) {
      qtyCol = i;
    } else if (
      (h === 'pcs' || h === 'qty' || h === 'quantity' || h === 'units' || h.endsWith(' pcs')) &&
      !h.includes('unavailable') &&
      !h.includes('reserved') &&
      !h.includes('hold') &&
      !h.includes('allocated') &&
      !h.includes('damage') &&
      !h.includes('lost') &&
      !h.includes('s qty')
    ) {
      const currentH = headerRow[qtyCol] || '';
      if (!currentH.includes('actual')) {
        qtyCol = i;
      }
    }
    // Part No / Color (Col T / Col 20 in VBA)
    // NEVER match "partial order flag"!
    else if (
      h === 'part no' ||
      h === 'part_no' ||
      h === 'partno' ||
      h === 'color' ||
      (h.startsWith('part') && !h.includes('partial')) ||
      h === 'item code'
    ) {
      partNoCol = i;
    }
    // Size (Col U / Col 21 in VBA)
    else if (h === 'size' || h.startsWith('size')) {
      sizeCol = i;
    }
  }

  // Safety fallback: If qtyCol was mistakenly pointed to "unavailable qty" or "s qty", force to Col I (index 8)
  if (headerRow[qtyCol] && (headerRow[qtyCol].includes('unavailable') || headerRow[qtyCol].includes('s qty'))) {
    qtyCol = 8;
  }

  const items: InventoryItem[] = [];
  const orderSet = new Set<string>();

  for (let idx = 0; idx < dataRows.length; idx++) {
    const r = dataRows[idx];
    if (!r || r.length === 0) continue;

    const rawPallet = sanitizeText(r[ctnCol]);
    if (!rawPallet) continue;

    // Clean GTIN: Strip "AMANTE-" prefix matching VBA
    let rawGtin = cleanString(r[gtinCol]);
    if (rawGtin.toUpperCase().startsWith('AMANTE-')) {
      rawGtin = rawGtin.substring(7).trim();
    }
    rawGtin = sanitizeText(rawGtin);

    const desc = sanitizeText(r[descCol]);
    const pcs = cleanNumber(r[qtyCol]);
    const partNo = sanitizeText(r[partNoCol]);
    const size = sanitizeText(r[sizeCol]);
    const cleanOrder = extractCleanOrderNo(rawPallet);

    if (cleanOrder) {
      orderSet.add(cleanOrder);
    }

    items.push({
      rawRowIndex: idx + startIndex + 2,
      palletCtn: rawPallet,
      gtin: rawGtin,
      description: desc,
      pcs,
      partNo,
      size,
      cleanOrderNo: cleanOrder,
    });
  }

  const detectedOrders = Array.from(orderSet.values()).sort();

  return {
    items,
    rawRowCount: dataRows.length,
    detectedOrders,
  };
}

// ============================================================================
// 2. PARSE SUMMARY ORDERS LIST
// ============================================================================

export function parseSummaryOrders(
  source: ArrayBuffer | string | any[][]
): SummaryOrderInput[] {
  const result: SummaryOrderInput[] = [];

  if (typeof source === 'string') {
    const lines = source.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    for (const line of lines) {
      const lower = line.toLowerCase();
      // Skip header row if copied from Excel
      if (
        lower.startsWith('order no') ||
        lower.startsWith('order') ||
        lower.startsWith('#order') ||
        lower.startsWith('order_no')
      ) {
        continue;
      }

      let orderNo = '';
      let qty: number | undefined = undefined;

      if (line.includes('\t')) {
        // Tab-delimited (Standard direct copy from Excel sheet)
        const parts = line.split('\t').map((p) => p.trim()).filter(Boolean);
        orderNo = sanitizeText(parts[0]);
        if (parts.length > 1) qty = cleanNumber(parts[1]);
      } else if (line.includes(',')) {
        // Comma-delimited
        const parts = line.split(',').map((p) => p.trim()).filter(Boolean);
        orderNo = sanitizeText(parts[0]);
        if (parts.length > 1) qty = cleanNumber(parts[1]);
      } else {
        // Space-separated: e.g. "SL159673 150"
        const parts = line.split(/\s+/).filter(Boolean);
        if (parts.length >= 2 && !isNaN(parseFloat(parts[parts.length - 1]))) {
          qty = cleanNumber(parts[parts.length - 1]);
          orderNo = sanitizeText(parts.slice(0, parts.length - 1).join(' '));
        } else {
          orderNo = sanitizeText(line);
        }
      }

      if (orderNo) {
        result.push({ orderNo, expectedQty: qty });
      }
    }
  } else if (source instanceof ArrayBuffer) {
    const wb = XLSX.read(source, { type: 'array', cellDates: true, raw: true });
    // Look for sheet named "SUMMARY" or first sheet
    let targetSheetName = wb.SheetNames.find(
      (n) => n.trim().toUpperCase() === 'SUMMARY'
    );
    if (!targetSheetName) targetSheetName = wb.SheetNames[0];

    const ws = wb.Sheets[targetSheetName];
    const rows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });

    if (rows && rows.length > 1) {
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r || r.length === 0) continue;
        const orderNo = sanitizeText(r[0]);
        if (orderNo && orderNo.toLowerCase() !== 'order no') {
          const qty = r[1] !== undefined ? cleanNumber(r[1]) : undefined;
          result.push({ orderNo, expectedQty: qty });
        }
      }
    }
  } else if (Array.isArray(source)) {
    for (let i = 0; i < source.length; i++) {
      const r = source[i];
      if (!r || r.length === 0) continue;
      const orderNo = sanitizeText(r[0]);
      if (orderNo && orderNo.toLowerCase() !== 'order no') {
        const qty = r[1] !== undefined ? cleanNumber(r[1]) : undefined;
        result.push({ orderNo, expectedQty: qty });
      }
    }
  }

  return result;
}

// ============================================================================
// 3. EXECUTE OUTBOUND PACKING LIST GENERATION & SUMMARY CALCULATION
// ============================================================================

export function executeOutboundPlProcess(
  inventoryItems: InventoryItem[],
  ordersToProcess: SummaryOrderInput[]
): OutboundPlProcessResult {
  const packingLists = new Map<string, PackingListResult>();
  const summaryRows: SummaryRowResult[] = [];

  let matchedCount = 0;
  let varianceCount = 0;
  let notFoundCount = 0;
  let grandTotalPcs = 0;
  let grandTotalCtn = 0;

  const nowFormatted = new Intl.DateTimeFormat('en-GB', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  })
    .format(new Date())
    .replace(',', '');

  for (const orderInput of ordersToProcess) {
    const targetOrderNo = sanitizeText(orderInput.orderNo);
    if (!targetOrderNo) continue;

    // Filter matching inventory rows matching VBA:
    // If palletCtn Like orderNo & "*" Then
    const matchingItems = inventoryItems.filter((item) =>
      item.palletCtn.toUpperCase().startsWith(targetOrderNo.toUpperCase()) ||
      item.cleanOrderNo.toUpperCase() === targetOrderNo.toUpperCase()
    );

    if (matchingItems.length === 0) {
      notFoundCount++;
      const expected = orderInput.expectedQty || 0;
      summaryRows.push({
        orderNo: targetOrderNo,
        expectedQty: expected,
        plQty: 0,
        plCtn: 0,
        variance: expected,
        status: 'NOT FOUND',
      });
      continue;
    }

    // Build raw line items
    const rawLines: PackingListLineItem[] = matchingItems.map((item) => ({
      orderNo: item.cleanOrderNo || targetOrderNo,
      ctnNo: item.palletCtn,
      description: item.description,
      partNo: item.partNo,
      size: item.size,
      pcs: item.pcs,
      ctn: 1,
      gtin: item.gtin,
    }));

    // Primary Sort: Ctn No (Col 2), Secondary Sort: Part No (Col 4)
    rawLines.sort((a, b) => {
      const cmpCtn = a.ctnNo.localeCompare(b.ctnNo, undefined, { numeric: true, sensitivity: 'base' });
      if (cmpCtn !== 0) return cmpCtn;
      return a.partNo.localeCompare(b.partNo, undefined, { numeric: true, sensitivity: 'base' });
    });

    // Compute Cartons & Merges matching VBA:
    // Contiguous duplicate Ctn No rows are merged, and plTotalCtn is counted
    const cartonSpans: CartonGroupSpan[] = [];
    let startRow = 3; // Row 3 in Excel
    let plTotalCtn = 0;
    let plTotalQty = 0;

    let currentGroupCtn = rawLines[0].ctnNo;
    let currentGroupStart = 0;
    let currentGroupPcs = 0;

    for (let i = 0; i < rawLines.length; i++) {
      const line = rawLines[i];
      plTotalQty += line.pcs;
      currentGroupPcs += line.pcs;

      const isLast = i === rawLines.length - 1;
      const nextCtn = isLast ? '' : rawLines[i + 1].ctnNo;

      if (line.ctnNo !== nextCtn) {
        plTotalCtn++;
        const spanLength = i - currentGroupStart + 1;
        cartonSpans.push({
          ctnNo: currentGroupCtn,
          startRow,
          endRow: startRow + spanLength - 1,
          itemCount: spanLength,
          totalPcs: currentGroupPcs,
        });

        startRow += spanLength;
        if (!isLast) {
          currentGroupCtn = rawLines[i + 1].ctnNo;
          currentGroupStart = i + 1;
          currentGroupPcs = 0;
        }
      }
    }

    const plResult: PackingListResult = {
      orderNo: targetOrderNo,
      timestamp: nowFormatted,
      lines: rawLines,
      cartonSpans,
      plTotalQty,
      plTotalCtn,
    };

    packingLists.set(targetOrderNo, plResult);

    // Summary calculation
    const expected = orderInput.expectedQty !== undefined ? orderInput.expectedQty : plTotalQty;
    const variance = expected - plTotalQty;
    const status: 'MATCH' | 'VARIANCE' = variance === 0 ? 'MATCH' : 'VARIANCE';

    if (status === 'MATCH') {
      matchedCount++;
    } else {
      varianceCount++;
    }

    grandTotalPcs += plTotalQty;
    grandTotalCtn += plTotalCtn;

    summaryRows.push({
      orderNo: targetOrderNo,
      expectedQty: expected,
      plQty: plTotalQty,
      plCtn: plTotalCtn,
      variance,
      status,
    });
  }

  return {
    summaryRows,
    packingLists,
    totalOrdersCount: ordersToProcess.length,
    matchedCount,
    varianceCount,
    notFoundCount,
    grandTotalPcs,
    grandTotalCtn,
    invRowCount: inventoryItems.length,
  };
}

// ============================================================================
// 4. EXPORT INDIVIDUAL PACKING LIST WORKBOOK (.xlsx)
// Matching VBA: AMANTE PACKING LIST - [OrderNo].xlsx
// ============================================================================

export async function createPackingListExcelBuffer(
  pl: PackingListResult
): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL Amante Automation Engine';
  wb.created = new Date();

  // Sheet Name: "PACKING LIST" (matching VBA)
  const ws = wb.addWorksheet('PACKING LIST', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 2 }],
  });

  // Row 1: Order No & Timestamp Header
  // wsPL.Cells(1, 1).Value = orderNo & " -"
  // wsPL.Cells(1, 8).Value = Format(Now, "dd/mm/yyyy hh:mm:ss")
  const row1 = ws.getRow(1);
  row1.height = 24;
  ws.getCell('A1').value = `${pl.orderNo} -`;
  ws.getCell('A1').font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
  ws.getCell('A1').alignment = { vertical: 'middle', horizontal: 'left' };

  ws.getCell('H1').value = pl.timestamp;
  ws.getCell('H1').font = { name: 'Calibri', size: 9, bold: false, color: { argb: 'FF475569' } };
  ws.getCell('H1').alignment = { vertical: 'middle', horizontal: 'right' };

  // Row 2: Column Headers (matching VBA A2:H2)
  const headers = [
    'Order No',     // Col A (1)
    'Ctn No',       // Col B (2)
    'Description',  // Col C (3)
    'Part No',      // Col D (4)
    'Size',         // Col E (5)
    'PCS',          // Col F (6)
    'CTN',          // Col G (7)
    'GTIN',         // Col H (8)
  ];

  const row2 = ws.getRow(2);
  row2.height = 22;
  headers.forEach((h, idx) => {
    const c = ws.getCell(2, idx + 1);
    c.value = h;
    c.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFF2F4F7' }, // Clean light gray/silver
    };
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF000000' } };
    c.alignment = { vertical: 'middle', horizontal: 'center' };
    c.border = {
      top: { style: 'thin', color: { argb: 'FF94A3B8' } },
      bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
      left: { style: 'thin', color: { argb: 'FF94A3B8' } },
      right: { style: 'thin', color: { argb: 'FF94A3B8' } },
    };
  });

  // Row 3 onwards: Line Items
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    right: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  };

  for (let i = 0; i < pl.lines.length; i++) {
    const line = pl.lines[i];
    const rIdx = i + 3;
    const r = ws.getRow(rIdx);
    r.height = 19;

    const rowValues = [
      line.orderNo,
      line.ctnNo,
      line.description,
      line.partNo,
      line.size,
      line.pcs,
      1,
      `'${line.gtin}`, // GTIN forced as text with leading apostrophe matching VBA
    ];

    rowValues.forEach((val, cIdx) => {
      const c = ws.getCell(rIdx, cIdx + 1);
      c.value = val;
      c.font = { name: 'Calibri', size: 10, color: { argb: 'FF000000' } };
      c.border = thinBorder;

      // Alignments matching VBA
      if (cIdx === 0) c.alignment = { vertical: 'middle', horizontal: 'left' };
      else if (cIdx === 1) c.alignment = { vertical: 'middle', horizontal: 'left' };
      else if (cIdx === 2) c.alignment = { vertical: 'middle', horizontal: 'left' };
      else if (cIdx === 3) c.alignment = { vertical: 'middle', horizontal: 'center' };
      else if (cIdx === 4) c.alignment = { vertical: 'middle', horizontal: 'center' };
      else if (cIdx === 5) {
        c.alignment = { vertical: 'middle', horizontal: 'right' };
        c.numFmt = '#,##0';
      } else if (cIdx === 6) c.alignment = { vertical: 'middle', horizontal: 'center' };
      else if (cIdx === 7) {
        c.alignment = { vertical: 'middle', horizontal: 'center' };
        c.numFmt = '@';
      }
    });
  }

  // Merge contiguous duplicate cartons across Col B & Col G matching VBA
  for (const span of pl.cartonSpans) {
    if (span.itemCount > 1) {
      // Merge Col B (Ctn No)
      ws.mergeCells(`B${span.startRow}:B${span.endRow}`);
      const ctnCell = ws.getCell(`B${span.startRow}`);
      ctnCell.alignment = { vertical: 'middle', horizontal: 'left' };

      // Merge Col G (CTN)
      ws.mergeCells(`G${span.startRow}:G${span.endRow}`);
      const ctnValCell = ws.getCell(`G${span.startRow}`);
      ctnValCell.value = 1;
      ctnValCell.alignment = { vertical: 'middle', horizontal: 'center' };
    }
  }

  // Total Row at bottom (matching VBA)
  const totalRowIndex = pl.lines.length + 3;
  const totRow = ws.getRow(totalRowIndex);
  totRow.height = 22;

  ws.getCell(`E${totalRowIndex}`).value = 'Total';
  ws.getCell(`E${totalRowIndex}`).font = { name: 'Calibri', size: 10, bold: true };
  ws.getCell(`E${totalRowIndex}`).alignment = { vertical: 'middle', horizontal: 'right' };
  ws.getCell(`E${totalRowIndex}`).border = thinBorder;

  ws.getCell(`F${totalRowIndex}`).value = pl.plTotalQty;
  ws.getCell(`F${totalRowIndex}`).font = { name: 'Calibri', size: 10, bold: true };
  ws.getCell(`F${totalRowIndex}`).alignment = { vertical: 'middle', horizontal: 'right' };
  ws.getCell(`F${totalRowIndex}`).numFmt = '#,##0';
  ws.getCell(`F${totalRowIndex}`).border = thinBorder;

  ws.getCell(`G${totalRowIndex}`).value = pl.plTotalCtn;
  ws.getCell(`G${totalRowIndex}`).font = { name: 'Calibri', size: 10, bold: true };
  ws.getCell(`G${totalRowIndex}`).alignment = { vertical: 'middle', horizontal: 'center' };
  ws.getCell(`G${totalRowIndex}`).border = thinBorder;

  // Set Column Widths (matching AutoFit)
  ws.getColumn(1).width = 18; // Order No
  ws.getColumn(2).width = 22; // Ctn No
  ws.getColumn(3).width = 38; // Description
  ws.getColumn(4).width = 18; // Part No
  ws.getColumn(5).width = 12; // Size
  ws.getColumn(6).width = 14; // PCS
  ws.getColumn(7).width = 12; // CTN
  ws.getColumn(8).width = 22; // GTIN

  return await wb.xlsx.writeBuffer();
}

/**
 * Downloads a single Packing List file directly to the browser
 */
export async function exportSinglePackingList(pl: PackingListResult): Promise<void> {
  const buffer = await createPackingListExcelBuffer(pl);
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `AMANTE PACKING LIST - ${pl.orderNo}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ============================================================================
// 5. EXPORT SUMMARY SHEET (Matching Image media_1793209244623_7e15d476.png)
// ============================================================================

export async function exportSummarySheetExcel(
  summaryRows: SummaryRowResult[]
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL Amante Automation Engine';
  wb.created = new Date();

  const ws = wb.addWorksheet('SUMMARY', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 1 }],
  });

  ws.getRow(1).height = 24;

  // Header styles matching Image 1:
  // Col A to D: Light green (#92D050 or #A9D08E)
  // Col E & F: White background
  const greenHeaderFill = 'FFA9D08E'; // Light lime green
  const whiteHeaderFill = 'FFFFFFFF';

  const headersConfig = [
    { col: 'A', text: 'ORDER NO', fill: greenHeaderFill, width: 22 },
    { col: 'B', text: 'QTY', fill: greenHeaderFill, width: 14 },
    { col: 'C', text: 'PL QTY', fill: greenHeaderFill, width: 14 },
    { col: 'D', text: 'PL CTN', fill: greenHeaderFill, width: 14 },
    { col: 'E', text: 'VARIANCE', fill: whiteHeaderFill, width: 16 },
    { col: 'F', text: 'STATUS', fill: whiteHeaderFill, width: 16 },
  ];

  headersConfig.forEach((cfg) => {
    const c = ws.getCell(`${cfg.col}1`);
    c.value = cfg.text;
    c.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: cfg.fill },
    };
    c.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
    c.alignment = { vertical: 'middle', horizontal: 'center' };
    c.border = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } },
    };
    ws.getColumn(cfg.col).width = cfg.width;
  });

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
  };

  summaryRows.forEach((r, idx) => {
    const rIdx = idx + 2;
    const row = ws.getRow(rIdx);
    row.height = 20;

    const isMatch = r.status === 'MATCH';
    const isNotFound = r.status === 'NOT FOUND';

    const cA = ws.getCell(`A${rIdx}`);
    cA.value = r.orderNo;
    cA.font = { name: 'Calibri', size: 10, bold: true };
    cA.alignment = { vertical: 'middle', horizontal: 'left' };
    cA.border = thinBorder;

    const cB = ws.getCell(`B${rIdx}`);
    cB.value = r.expectedQty;
    cB.numFmt = '#,##0';
    cB.alignment = { vertical: 'middle', horizontal: 'right' };
    cB.border = thinBorder;

    const cC = ws.getCell(`C${rIdx}`);
    cC.value = r.plQty;
    cC.numFmt = '#,##0';
    cC.alignment = { vertical: 'middle', horizontal: 'right' };
    cC.border = thinBorder;

    const cD = ws.getCell(`D${rIdx}`);
    cD.value = r.plCtn;
    cD.numFmt = '#,##0';
    cD.alignment = { vertical: 'middle', horizontal: 'center' };
    cD.border = thinBorder;

    const cE = ws.getCell(`E${rIdx}`);
    cE.value = { formula: `B${rIdx}-C${rIdx}`, result: r.variance };
    cE.numFmt = '#,##0';
    cE.alignment = { vertical: 'middle', horizontal: 'right' };
    cE.font = {
      name: 'Calibri',
      size: 10,
      bold: r.variance !== 0,
      color: { argb: r.variance !== 0 ? 'FFDC2626' : 'FF000000' },
    };
    cE.border = thinBorder;

    const cF = ws.getCell(`F${rIdx}`);
    cF.value = { formula: `IF(E${rIdx}=0,"MATCH","VARIANCE")`, result: r.status };
    cF.alignment = { vertical: 'middle', horizontal: 'center' };
    cF.font = {
      name: 'Calibri',
      size: 10,
      bold: true,
      color: { argb: isMatch ? 'FF166534' : isNotFound ? 'FF991B1B' : 'FFDC2626' },
    };
    cF.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {
        argb: isMatch ? 'FFDCFCE7' : isNotFound ? 'FFFEE2E2' : 'FFFEF3C7',
      },
    };
    cF.border = thinBorder;
  });

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `AMANTE_PL_SUMMARY_${new Date().toISOString().slice(0, 10)}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ============================================================================
// 6. EXPORT ALL PACKING LISTS IN ONE ZIP BUNDLE
// ============================================================================

export async function exportAllPackingListsZip(
  result: OutboundPlProcessResult
): Promise<void> {
  const zip = new JSZip();

  // 1. Add Summary Sheet to zip
  const wbSummary = new ExcelJS.Workbook();
  const wsSum = wbSummary.addWorksheet('SUMMARY');
  wsSum.addRow(['ORDER NO', 'QTY', 'PL QTY', 'PL CTN', 'VARIANCE', 'STATUS']);
  result.summaryRows.forEach((r) => {
    wsSum.addRow([r.orderNo, r.expectedQty, r.plQty, r.plCtn, r.variance, r.status]);
  });
  const sumBuf = await wbSummary.xlsx.writeBuffer();
  zip.file('00_AMANTE_PL_SUMMARY.xlsx', sumBuf);

  // 2. Add each individual Packing List Excel file
  for (const [orderNo, pl] of result.packingLists.entries()) {
    const plBuf = await createPackingListExcelBuffer(pl);
    zip.file(`AMANTE PACKING LIST - ${orderNo}.xlsx`, plBuf);
  }

  // 3. Generate ZIP & trigger download
  const zipContent = await zip.generateAsync({ type: 'blob' });
  const url = URL.createObjectURL(zipContent);
  const a = document.createElement('a');
  a.href = url;
  a.download = `AMANTE_OUTBOUND_PACKING_LISTS_${new Date().toISOString().slice(0, 10)}.zip`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ============================================================================
// 7. COPY SUMMARY FOR EMAIL (RICH HTML CLIPBOARD)
// ============================================================================

export async function copySummaryForEmail(
  result: OutboundPlProcessResult
): Promise<void> {
  const html = `
<div style="font-family: Arial, sans-serif; font-size: 13px; color: #1e293b; max-width: 750px;">
  <div style="background-color: #f8fafc; border: 1px solid #cbd5e1; border-radius: 8px; padding: 14px; margin-bottom: 14px;">
    <h3 style="margin: 0 0 6px 0; color: #0f172a; font-size: 16px; font-weight: bold;">
      AMANTE Outbound Packing List Summary Report
    </h3>
    <p style="margin: 0 0 10px 0; color: #64748b; font-size: 12px;">
      Client: Amante Lanka Pvt. LTD | Outbound Logistics Hub
    </p>

    <table style="width: 100%; border-collapse: collapse; margin-bottom: 10px; font-size: 12px;">
      <tr style="background-color: #f1f5f9;">
        <th style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: left;">Metric</th>
        <th style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right;">Value</th>
      </tr>
      <tr>
        <td style="padding: 5px 8px; border: 1px solid #cbd5e1;">Total Orders Processed</td>
        <td style="padding: 5px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold;">${result.totalOrdersCount}</td>
      </tr>
      <tr style="background-color: #dcfce7;">
        <td style="padding: 5px 8px; border: 1px solid #86efac; font-weight: bold; color: #166534;">Fully Matched Orders (0 Variance)</td>
        <td style="padding: 5px 8px; border: 1px solid #86efac; text-align: right; font-weight: bold; color: #166534;">${result.matchedCount}</td>
      </tr>
      ${
        result.varianceCount > 0
          ? `
      <tr style="background-color: #fee2e2;">
        <td style="padding: 5px 8px; border: 1px solid #fca5a5; font-weight: bold; color: #991b1b;">Variance Alert Orders</td>
        <td style="padding: 5px 8px; border: 1px solid #fca5a5; text-align: right; font-weight: bold; color: #991b1b;">${result.varianceCount}</td>
      </tr>`
          : ''
      }
      <tr style="background-color: #eff6ff;">
        <td style="padding: 5px 8px; border: 1px solid #bfdbfe; font-weight: bold; color: #1e40af;">Total Packed Pieces (PCS)</td>
        <td style="padding: 5px 8px; border: 1px solid #bfdbfe; text-align: right; font-weight: bold; color: #1e40af;">${result.grandTotalPcs.toLocaleString()} PCS</td>
      </tr>
      <tr>
        <td style="padding: 5px 8px; border: 1px solid #cbd5e1;">Total Cartons Dispatched (CTN)</td>
        <td style="padding: 5px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold;">${result.grandTotalCtn.toLocaleString()} CTN</td>
      </tr>
    </table>
  </div>

  <h4 style="margin: 0 0 8px 0; color: #0f172a; font-size: 13px;">Order Reconciliation Table</h4>
  <table style="width: 100%; border-collapse: collapse; font-size: 11px;">
    <thead>
      <tr style="background-color: #a9d08e; color: #000000; font-weight: bold; text-align: center;">
        <th style="padding: 6px; border: 1px solid #548235; text-align: left;">ORDER NO</th>
        <th style="padding: 6px; border: 1px solid #548235; text-align: right;">QTY</th>
        <th style="padding: 6px; border: 1px solid #548235; text-align: right;">PL QTY</th>
        <th style="padding: 6px; border: 1px solid #548235; text-align: center;">PL CTN</th>
        <th style="padding: 6px; border: 1px solid #548235; text-align: right; background-color: #ffffff;">VARIANCE</th>
        <th style="padding: 6px; border: 1px solid #548235; text-align: center; background-color: #ffffff;">STATUS</th>
      </tr>
    </thead>
    <tbody>
      ${result.summaryRows
        .map((r) => {
          const isMatch = r.status === 'MATCH';
          const bg = isMatch ? '#ffffff' : '#fef2f2';
          const statusBg = isMatch ? '#dcfce7' : '#fee2e2';
          const statusTxt = isMatch ? '#166534' : '#991b1b';
          return `
        <tr style="background-color: ${bg};">
          <td style="padding: 5px 6px; border: 1px solid #cbd5e1; font-weight: bold;">${r.orderNo}</td>
          <td style="padding: 5px 6px; border: 1px solid #cbd5e1; text-align: right;">${r.expectedQty.toLocaleString()}</td>
          <td style="padding: 5px 6px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold;">${r.plQty.toLocaleString()}</td>
          <td style="padding: 5px 6px; border: 1px solid #cbd5e1; text-align: center;">${r.plCtn}</td>
          <td style="padding: 5px 6px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold; color: ${
            r.variance !== 0 ? '#dc2626' : '#000000'
          };">${r.variance}</td>
          <td style="padding: 5px 6px; border: 1px solid #cbd5e1; text-align: center; font-weight: bold; background-color: ${statusBg}; color: ${statusTxt};">${
            r.status
          }</td>
        </tr>`;
        })
        .join('')}
    </tbody>
  </table>
</div>
`;

  const plainText = `=== AMANTE OUTBOUND PACKING LIST SUMMARY ===
Total Orders: ${result.totalOrdersCount}
Matched (0 Variance): ${result.matchedCount}
Variance Orders: ${result.varianceCount}
Total Pieces: ${result.grandTotalPcs} PCS
Total Cartons: ${result.grandTotalCtn} CTN

Order No\tQty\tPL Qty\tPL Ctn\tVariance\tStatus
${result.summaryRows
  .map(
    (r) =>
      `${r.orderNo}\t${r.expectedQty}\t${r.plQty}\t${r.plCtn}\t${r.variance}\t${r.status}`
  )
  .join('\n')}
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
