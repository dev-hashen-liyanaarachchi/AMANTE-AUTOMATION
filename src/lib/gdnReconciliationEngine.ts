/**
 * ============================================================================
 * MODULE: Ranjanas GDN Reconciliation Engine
 * PURPOSE: Reconciles Current Inventory Report against IFS Transaction History
 *          by Color / Part No with multi-PO & Transport Task filtering,
 *          SUMIF aggregation, variance calculation, and multi-sheet Excel export.
 * ============================================================================
 */

import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

// ----------------------------------------------------------------------------
// Interfaces & Types
// ----------------------------------------------------------------------------

export interface GdnReconConfig {
  poNumbers: string[];       // e.g. ['M42377', 'M52438'] (auto-cleaned without AMANTE-)
  transportTasks: string[];  // e.g. ['13449']
}

export interface InvRecord {
  rowIndex: number;
  rawPo: string;
  cleanPo: string;
  color: string;            // Col T (Color / Part No)
  actualQty: number;        // Col I (Actual Qty)
  description: string;      // Col G
  size: string;             // Col U
  style: string;            // Col V
  whId: string;             // Col A
  pallet: string;           // Col C
  lotNumber: string;        // Col H
  gatePassId: string;       // Col R
  grnNumber: string;        // Col Q
  asnNumber: string;        // Col AM
  supplierHu: string;       // Col AO
}

export interface IfsRecord {
  rowIndex: number;
  transactionId: string;    // Col A
  transactionCode: string;  // Col B
  transactionDesc: string;  // Col C
  createdDate: string;      // Col D
  partNo: string;           // Col E (Color / Part No)
  partDescription: string;  // Col F
  site: string;             // Col G
  quantity: number;         // Col K
  uom: string;              // Col L
  note: string;             // Col AL (Transport Task e.g. 'Transport Task 13449')
  transportTaskId: string;  // Extracted digits, e.g. '13449'
  performedBy: string;      // Col AM
  appliedDate: string;      // Col AN
}

export type ReconStatus = 'MATCHED' | 'SHORTAGE' | 'EXCESS' | 'NOT_IN_IFS' | 'NOT_IN_INV';

export interface GdnReconRow {
  color: string;            // Color / Part No
  style: string;
  size: string;
  description: string;
  invQty: number;           // Sum of Inv Actual Qty
  ifsQty: number;           // Sum of IFS Qty
  variance: number;         // ifsQty - invQty (0 = matched)
  absVariance: number;      // Math.abs(variance)
  status: ReconStatus;
  statusLabel: string;
  matchingPoNumbers: string[];
  matchingTransportTasks: string[];
  invRowCount: number;
  ifsRowCount: number;
}

export interface GdnReconSummary {
  totalUniqueSkus: number;
  totalInvQty: number;
  totalIfsQty: number;
  totalVariance: number;
  matchedSkusCount: number;
  issueSkusCount: number;
  matchRate: number;        // 0 - 100 %
  filteredInvRows: number;
  filteredIfsRows: number;
  selectedPos: string[];
  selectedTasks: string[];
  status: 'RECONCILED' | 'DISCREPANCIES_FOUND' | 'NO_DATA';
}

export interface GdnReconResult {
  rows: GdnReconRow[];
  summary: GdnReconSummary;
  filteredInvRecords: InvRecord[];
  filteredIfsRecords: IfsRecord[];
  availablePosInInv: { po: string; cleanPo: string; rowCount: number; totalQty: number }[];
  availableTasksInIfs: { task: string; rawNote: string; rowCount: number; totalQty: number }[];
  timestamp: string;
}

// ----------------------------------------------------------------------------
// Helper Utilities
// ----------------------------------------------------------------------------

export function cleanText(val: any): string {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

/**
 * Strips leading 'AMANTE-' or 'AMANTE-AMANTE-' from PO numbers
 * e.g. "AMANTE-M42377" -> "M42377", "AMANTE-AMANTE-M52438" -> "M52438"
 */
export function cleanPoNumber(po: string): string {
  if (!po) return '';
  return cleanText(po)
    .replace(/^(?:AMANTE[-_\s]*)+/i, '')
    .trim()
    .toUpperCase();
}

/**
 * Extracts transport task identifier from note string
 * e.g. "Transport Task 13449" -> "13449"
 */
export function extractTransportTaskId(note: string): string {
  if (!note) return '';
  const match = String(note).match(/(?:Transport\s*Task\s*|TT[-_\s]*)?(\d{4,8})/i);
  return match ? match[1] : cleanText(note);
}

// ----------------------------------------------------------------------------
// File Parsers
// ----------------------------------------------------------------------------

/**
 * Parses 2D Excel / CSV array into structured Inventory Records
 */
export function parseInventoryReport(rawRows: any[][]): {
  records: InvRecord[];
  availablePos: { po: string; cleanPo: string; rowCount: number; totalQty: number }[];
} {
  if (!rawRows || rawRows.length < 2) {
    return { records: [], availablePos: [] };
  }

  // Find header row (usually row index 1 in Current Inventory Report)
  let headerRowIdx = 0;
  for (let r = 0; r < Math.min(rawRows.length, 5); r++) {
    const rowStr = (rawRows[r] || []).map(c => cleanText(c).toLowerCase()).join(' ');
    if (rowStr.includes('color') || rowStr.includes('actual qty') || rowStr.includes('po number')) {
      headerRowIdx = r;
      break;
    }
  }

  const headers = (rawRows[headerRowIdx] || []).map(h => cleanText(h).toLowerCase());

  // Locate column indices
  let colPo = headers.indexOf('po number');
  if (colPo === -1) {
    colPo = headers.findIndex(h => h.includes('po number') && !h.includes('cust'));
  }
  if (colPo === -1) colPo = 39; // fallback col AN

  let colColor = headers.indexOf('color');
  if (colColor === -1) colColor = headers.indexOf('part no');
  if (colColor === -1) colColor = 19; // fallback col T

  let colQty = headers.indexOf('actual qty');
  if (colQty === -1) colQty = headers.findIndex(h => h.includes('actual') && h.includes('qty'));
  if (colQty === -1) colQty = 8; // fallback col I

  const colDesc = headers.indexOf('description') !== -1 ? headers.indexOf('description') : 6;
  const colSize = headers.indexOf('size') !== -1 ? headers.indexOf('size') : 20;
  const colStyle = headers.indexOf('style') !== -1 ? headers.indexOf('style') : 21;
  const colWhId = headers.indexOf('wh id') !== -1 ? headers.indexOf('wh id') : 0;
  const colPallet = headers.indexOf('pallet') !== -1 ? headers.indexOf('pallet') : 2;
  const colLot = headers.indexOf('lot number') !== -1 ? headers.indexOf('lot number') : 7;
  const colGatePass = headers.indexOf('gate pass id') !== -1 ? headers.indexOf('gate pass id') : 17;
  const colGrn = headers.indexOf('grn number') !== -1 ? headers.indexOf('grn number') : 16;
  const colAsn = headers.indexOf('asn number') !== -1 ? headers.indexOf('asn number') : 38;
  const colSupplierHu = headers.indexOf('supplier hu') !== -1 ? headers.indexOf('supplier hu') : 40;

  const records: InvRecord[] = [];
  const poMap = new Map<string, { rawPo: string; cleanPo: string; rowCount: number; totalQty: number }>();

  for (let r = headerRowIdx + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row || row.length === 0) continue;

    const rawPo = cleanText(row[colPo]);
    const cleanPo = cleanPoNumber(rawPo);
    const color = cleanText(row[colColor]);
    const actualQty = parseFloat(row[colQty]) || 0;

    if (!color && actualQty === 0) continue;

    const rec: InvRecord = {
      rowIndex: r,
      rawPo,
      cleanPo,
      color,
      actualQty,
      description: cleanText(row[colDesc]),
      size: cleanText(row[colSize]),
      style: cleanText(row[colStyle]),
      whId: cleanText(row[colWhId]),
      pallet: cleanText(row[colPallet]),
      lotNumber: cleanText(row[colLot]),
      gatePassId: cleanText(row[colGatePass]),
      grnNumber: cleanText(row[colGrn]),
      asnNumber: cleanText(row[colAsn]),
      supplierHu: cleanText(row[colSupplierHu]),
    };

    records.push(rec);

    if (cleanPo) {
      const existing = poMap.get(cleanPo);
      if (existing) {
        existing.rowCount += 1;
        existing.totalQty += actualQty;
      } else {
        poMap.set(cleanPo, { rawPo, cleanPo, rowCount: 1, totalQty: actualQty });
      }
    }
  }

  const availablePos = Array.from(poMap.values())
    .map(p => ({ po: p.rawPo, cleanPo: p.cleanPo, rowCount: p.rowCount, totalQty: p.totalQty }))
    .sort((a, b) => b.totalQty - a.totalQty);

  return { records, availablePos };
}

/**
 * Parses 2D Excel / CSV array into structured IFS Transaction Records
 */
export function parseIfsTransactions(rawRows: any[][]): {
  records: IfsRecord[];
  availableTasks: { task: string; rawNote: string; rowCount: number; totalQty: number }[];
} {
  if (!rawRows || rawRows.length < 2) {
    return { records: [], availableTasks: [] };
  }

  // Find header row (usually row index 0)
  let headerRowIdx = 0;
  for (let r = 0; r < Math.min(rawRows.length, 5); r++) {
    const rowStr = (rawRows[r] || []).map(c => cleanText(c).toLowerCase()).join(' ');
    if (rowStr.includes('transaction id') || rowStr.includes('part no') || rowStr.includes('quantity')) {
      headerRowIdx = r;
      break;
    }
  }

  const headers = (rawRows[headerRowIdx] || []).map(h => cleanText(h).toLowerCase());

  let colTxId = headers.indexOf('transaction id');
  if (colTxId === -1) colTxId = 0;

  let colTxCode = headers.indexOf('transaction code');
  if (colTxCode === -1) colTxCode = 1;

  let colTxDesc = headers.indexOf('transaction description');
  if (colTxDesc === -1) colTxDesc = 2;

  let colCreated = headers.indexOf('created');
  if (colCreated === -1) colCreated = 3;

  let colPartNo = headers.indexOf('part no');
  if (colPartNo === -1) colPartNo = 4; // Col E

  let colPartDesc = headers.indexOf('part description');
  if (colPartDesc === -1) colPartDesc = 5;

  let colSite = headers.indexOf('site');
  if (colSite === -1) colSite = 6;

  let colQty = headers.indexOf('quantity');
  if (colQty === -1) colQty = 10; // Col K

  let colUom = headers.indexOf('uom');
  if (colUom === -1) colUom = 11;

  let colNote = headers.indexOf('note');
  if (colNote === -1) colNote = 37; // Col AL

  let colPerformed = headers.indexOf('performed by');
  if (colPerformed === -1) colPerformed = 38;

  let colApplied = headers.indexOf('applied date');
  if (colApplied === -1) colApplied = 39;

  const records: IfsRecord[] = [];
  const taskMap = new Map<string, { task: string; rawNote: string; rowCount: number; totalQty: number }>();

  for (let r = headerRowIdx + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row || row.length === 0) continue;

    const partNo = cleanText(row[colPartNo]);
    const quantity = parseFloat(row[colQty]) || 0;
    const rawNote = cleanText(row[colNote]);
    const transportTaskId = extractTransportTaskId(rawNote);

    if (!partNo && quantity === 0) continue;

    const rec: IfsRecord = {
      rowIndex: r,
      transactionId: cleanText(row[colTxId]),
      transactionCode: cleanText(row[colTxCode]),
      transactionDesc: cleanText(row[colTxDesc]),
      createdDate: cleanText(row[colCreated]),
      partNo,
      partDescription: cleanText(row[colPartDesc]),
      site: cleanText(row[colSite]),
      quantity,
      uom: cleanText(row[colUom]),
      note: rawNote,
      transportTaskId,
      performedBy: cleanText(row[colPerformed]),
      appliedDate: cleanText(row[colApplied]),
    };

    records.push(rec);

    if (transportTaskId) {
      const existing = taskMap.get(transportTaskId);
      if (existing) {
        existing.rowCount += 1;
        existing.totalQty += quantity;
      } else {
        taskMap.set(transportTaskId, { task: transportTaskId, rawNote, rowCount: 1, totalQty: quantity });
      }
    }
  }

  const availableTasks = Array.from(taskMap.values())
    .map(t => ({ task: t.task, rawNote: t.rawNote, rowCount: t.rowCount, totalQty: t.totalQty }))
    .sort((a, b) => b.totalQty - a.totalQty);

  return { records, availableTasks };
}

// ----------------------------------------------------------------------------
// Core GDN Reconciliation Algorithm
// ----------------------------------------------------------------------------

export function executeGdnReconciliation(
  allInvRecords: InvRecord[],
  allIfsRecords: IfsRecord[],
  config: GdnReconConfig
): GdnReconResult {
  // Normalize target POs
  const targetPos = (config.poNumbers || [])
    .map(p => cleanPoNumber(p))
    .filter(p => p.length > 0);

  // Normalize target Transport Tasks (supports multiple tasks e.g. ['13449', '13448'])
  const targetTasks = (config.transportTasks || [])
    .flatMap(t => String(t).split(/[\s,;\n]+/))
    .map(t => extractTransportTaskId(t) || cleanText(t).toLowerCase())
    .filter(t => t.length > 0);

  // 1. Filter Inventory Records by PO
  const filteredInv = allInvRecords.filter(r => {
    if (targetPos.length === 0) return true; // If no filter provided, include all
    return targetPos.includes(r.cleanPo);
  });

  // 2. Filter IFS Records by Transport Task / Note (matches any of the target tasks)
  const filteredIfs = allIfsRecords.filter(r => {
    if (targetTasks.length === 0) return true; // If no filter provided, include all
    const noteLower = r.note.toLowerCase();
    const taskIdLower = r.transportTaskId.toLowerCase();
    return targetTasks.some(t => {
      const cleanT = t.toLowerCase();
      return taskIdLower === cleanT || noteLower.includes(cleanT);
    });
  });

  // 3. Group and SUMIF Inventory Qty by Color
  const invMap = new Map<string, {
    qty: number;
    desc: string;
    size: string;
    style: string;
    pos: Set<string>;
    count: number;
  }>();

  filteredInv.forEach(r => {
    const clr = r.color;
    if (!clr) return;
    const existing = invMap.get(clr);
    if (existing) {
      existing.qty += r.actualQty;
      existing.count += 1;
      if (r.rawPo) existing.pos.add(r.rawPo);
      if (!existing.desc && r.description) existing.desc = r.description;
      if (!existing.size && r.size) existing.size = r.size;
      if (!existing.style && r.style) existing.style = r.style;
    } else {
      const pos = new Set<string>();
      if (r.rawPo) pos.add(r.rawPo);
      invMap.set(clr, {
        qty: r.actualQty,
        desc: r.description,
        size: r.size,
        style: r.style,
        pos,
        count: 1,
      });
    }
  });

  // 4. Group and SUMIF IFS Qty by Part No (Color)
  const ifsMap = new Map<string, {
    qty: number;
    desc: string;
    tasks: Set<string>;
    count: number;
  }>();

  filteredIfs.forEach(r => {
    const clr = r.partNo;
    if (!clr) return;
    const existing = ifsMap.get(clr);
    if (existing) {
      existing.qty += r.quantity;
      existing.count += 1;
      if (r.note) existing.tasks.add(r.note);
      if (!existing.desc && r.partDescription) existing.desc = r.partDescription;
    } else {
      const tasks = new Set<string>();
      if (r.note) tasks.add(r.note);
      ifsMap.set(clr, {
        qty: r.quantity,
        desc: r.partDescription,
        tasks,
        count: 1,
      });
    }
  });

  // 5. Union of all unique colors
  const allColorsSet = new Set<string>([...invMap.keys(), ...ifsMap.keys()]);
  const sortedColors = Array.from(allColorsSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

  let totalInvQty = 0;
  let totalIfsQty = 0;
  let matchedSkusCount = 0;
  let issueSkusCount = 0;

  const rows: GdnReconRow[] = [];

  sortedColors.forEach(clr => {
    const inv = invMap.get(clr);
    const ifs = ifsMap.get(clr);

    const invQty = inv ? inv.qty : 0;
    const ifsQty = ifs ? ifs.qty : 0;
    const variance = ifsQty - invQty;
    const absVariance = Math.abs(variance);

    totalInvQty += invQty;
    totalIfsQty += ifsQty;

    let status: ReconStatus = 'MATCHED';
    let statusLabel = 'MATCHED (0)';

    if (variance === 0) {
      status = 'MATCHED';
      statusLabel = 'MATCHED (0)';
      matchedSkusCount++;
    } else {
      issueSkusCount++;
      if (invQty > 0 && ifsQty === 0) {
        status = 'NOT_IN_IFS';
        statusLabel = `MISSING IN IFS (-${invQty})`;
      } else if (ifsQty > 0 && invQty === 0) {
        status = 'NOT_IN_INV';
        statusLabel = `EXTRA IN IFS (+${ifsQty})`;
      } else if (variance < 0) {
        status = 'SHORTAGE';
        statusLabel = `SHORTAGE IN IFS (${variance})`;
      } else {
        status = 'EXCESS';
        statusLabel = `EXCESS IN IFS (+${variance})`;
      }
    }

    rows.push({
      color: clr,
      style: inv?.style || '',
      size: inv?.size || '',
      description: inv?.desc || ifs?.desc || '',
      invQty,
      ifsQty,
      variance,
      absVariance,
      status,
      statusLabel,
      matchingPoNumbers: inv ? Array.from(inv.pos) : [],
      matchingTransportTasks: ifs ? Array.from(ifs.tasks) : [],
      invRowCount: inv?.count || 0,
      ifsRowCount: ifs?.count || 0,
    });
  });

  const totalVariance = totalIfsQty - totalInvQty;
  const totalUniqueSkus = sortedColors.length;
  const matchRate = totalUniqueSkus > 0 ? (matchedSkusCount / totalUniqueSkus) * 100 : 0;

  const summary: GdnReconSummary = {
    totalUniqueSkus,
    totalInvQty,
    totalIfsQty,
    totalVariance,
    matchedSkusCount,
    issueSkusCount,
    matchRate: parseFloat(matchRate.toFixed(1)),
    filteredInvRows: filteredInv.length,
    filteredIfsRows: filteredIfs.length,
    selectedPos: targetPos,
    selectedTasks: targetTasks,
    status:
      totalUniqueSkus === 0
        ? 'NO_DATA'
        : issueSkusCount === 0
        ? 'RECONCILED'
        : 'DISCREPANCIES_FOUND',
  };

  // Re-calculate available lists from input datasets
  const poMap = new Map<string, { po: string; cleanPo: string; rowCount: number; totalQty: number }>();
  allInvRecords.forEach(r => {
    if (r.cleanPo) {
      const e = poMap.get(r.cleanPo);
      if (e) { e.rowCount++; e.totalQty += r.actualQty; }
      else poMap.set(r.cleanPo, { po: r.rawPo, cleanPo: r.cleanPo, rowCount: 1, totalQty: r.actualQty });
    }
  });

  const taskMap = new Map<string, { task: string; rawNote: string; rowCount: number; totalQty: number }>();
  allIfsRecords.forEach(r => {
    if (r.transportTaskId) {
      const e = taskMap.get(r.transportTaskId);
      if (e) { e.rowCount++; e.totalQty += r.quantity; }
      else taskMap.set(r.transportTaskId, { task: r.transportTaskId, rawNote: r.note, rowCount: 1, totalQty: r.quantity });
    }
  });

  return {
    rows,
    summary,
    filteredInvRecords: filteredInv,
    filteredIfsRecords: filteredIfs,
    availablePosInInv: Array.from(poMap.values()).sort((a, b) => b.totalQty - a.totalQty),
    availableTasksInIfs: Array.from(taskMap.values()).sort((a, b) => b.totalQty - a.totalQty),
    timestamp: new Date().toISOString(),
  };
}

// ----------------------------------------------------------------------------
// ExcelJS Multi-Sheet Detailed Export
// ----------------------------------------------------------------------------

export async function exportGdnReconciliationWorkbook(result: GdnReconResult): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL Ranjanas GDN Reconciliation Engine';
  wb.lastModifiedBy = 'EFL 3PL Automation';
  wb.created = new Date();
  wb.modified = new Date();

  // Color Palette Constants
  const HEADER_FILL: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF1E293B' }, // Slate-800
  };
  const HEADER_FONT: Partial<ExcelJS.Font> = {
    name: 'Segoe UI',
    size: 10,
    bold: true,
    color: { argb: 'FFFFFFFF' },
  };
  const BORDER_STYLE: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  };

  // --------------------------------------------------------------------------
  // SHEET 1: Summary Sheet
  // --------------------------------------------------------------------------
  const wsSummary = wb.addWorksheet('Reconciliation Summary', {
    views: [{ showGridLines: true }],
  });

  wsSummary.columns = [
    { header: 'Metric', key: 'metric', width: 28 },
    { header: 'Value', key: 'value', width: 35 },
    { header: 'Notes / Remarks', key: 'notes', width: 35 },
  ];

  // Header row formatting
  wsSummary.getRow(1).eachCell(cell => {
    cell.fill = HEADER_FILL;
    cell.font = HEADER_FONT;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  const summaryData = [
    ['Reconciliation Status', result.summary.status, result.summary.issueSkusCount === 0 ? 'All Items 100% Reconciled' : 'Discrepancies Require Investigation'],
    ['Target PO Number(s)', result.summary.selectedPos.join(', ') || 'ALL', 'Filtered from Current Inventory Report'],
    ['Target Transport Task(s)', result.summary.selectedTasks.join(', ') || 'ALL', 'Filtered from IFS Transaction History'],
    ['Total Unique SKUs / Colors', result.summary.totalUniqueSkus, 'Distinct part numbers across both reports'],
    ['Total Inventory Qty (Actual Qty)', result.summary.totalInvQty, 'Sum of Col I (Inventory Report)'],
    ['Total IFS Qty (Transaction Qty)', result.summary.totalIfsQty, 'Sum of Col K (IFS Transaction Report)'],
    ['Net Variance Qty', result.summary.totalVariance, result.summary.totalVariance === 0 ? 'Zero Variance' : 'Net Difference (IFS - Inv)'],
    ['Matched SKUs (Variance = 0)', result.summary.matchedSkusCount, 'SKUs with perfect quantity match'],
    ['Discrepancy SKUs (Variance != 0)', result.summary.issueSkusCount, 'SKUs with quantity shortage or excess'],
    ['Reconciliation Match Rate', `${result.summary.matchRate}%`, `${result.summary.matchedSkusCount} / ${result.summary.totalUniqueSkus} SKUs matched`],
    ['Filtered Inventory Rows', result.summary.filteredInvRows, 'Rows matching PO criteria'],
    ['Filtered IFS Rows', result.summary.filteredIfsRows, 'Rows matching Transport Task criteria'],
    ['Generated At', new Date().toLocaleString(), 'EFL 3PL Portal automated export'],
  ];

  summaryData.forEach((row, idx) => {
    const r = wsSummary.addRow(row);
    r.eachCell(c => {
      c.font = { name: 'Segoe UI', size: 9 };
      c.border = BORDER_STYLE;
    });
    if (idx === 0) {
      r.getCell(2).font = {
        name: 'Segoe UI',
        size: 10,
        bold: true,
        color: { argb: result.summary.issueSkusCount === 0 ? 'FF059669' : 'FFDC2626' },
      };
    }
  });

  // --------------------------------------------------------------------------
  // SHEET 2: Reconciliation Details (All SKUs)
  // --------------------------------------------------------------------------
  const wsDetails = wb.addWorksheet('Reconciliation Details', {
    views: [{ showGridLines: true }],
  });

  const detailHeaders = [
    'Color / Part No',
    'Style',
    'Size',
    'Description',
    'Inventory Qty',
    'IFS Qty',
    'Variance (IFS - Inv)',
    'Status',
    'PO Number(s)',
    'Transport Task Note(s)',
    'Inv Rows',
    'IFS Rows',
  ];

  wsDetails.addRow(detailHeaders);
  wsDetails.getRow(1).eachCell(cell => {
    cell.fill = HEADER_FILL;
    cell.font = HEADER_FONT;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  result.rows.forEach(item => {
    const row = wsDetails.addRow([
      item.color,
      item.style,
      item.size,
      item.description,
      item.invQty,
      item.ifsQty,
      item.variance,
      item.statusLabel,
      item.matchingPoNumbers.join(', '),
      item.matchingTransportTasks.join(', '),
      item.invRowCount,
      item.ifsRowCount,
    ]);

    row.eachCell((c, colIdx) => {
      c.font = { name: 'Segoe UI', size: 9 };
      c.border = BORDER_STYLE;
      if (colIdx === 1) c.numFmt = '@'; // Color code as text
      if (colIdx >= 5 && colIdx <= 7) c.numFmt = '#,##0';
    });

    // Color code variance cell
    const varCell = row.getCell(7);
    const statusCell = row.getCell(8);
    if (item.variance === 0) {
      varCell.font = { name: 'Segoe UI', size: 9, bold: true, color: { argb: 'FF059669' } };
      statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFDF5' } };
      statusCell.font = { name: 'Segoe UI', size: 9, bold: true, color: { argb: 'FF059669' } };
    } else {
      varCell.font = { name: 'Segoe UI', size: 9, bold: true, color: { argb: 'FFDC2626' } };
      statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF2F2' } };
      statusCell.font = { name: 'Segoe UI', size: 9, bold: true, color: { argb: 'FFDC2626' } };
    }
  });

  wsDetails.columns = [
    { width: 16 }, // Color
    { width: 14 }, // Style
    { width: 10 }, // Size
    { width: 38 }, // Desc
    { width: 14 }, // Inv Qty
    { width: 14 }, // IFS Qty
    { width: 18 }, // Variance
    { width: 22 }, // Status
    { width: 24 }, // POs
    { width: 26 }, // Tasks
    { width: 10 }, // Inv Rows
    { width: 10 }, // IFS Rows
  ];

  // --------------------------------------------------------------------------
  // SHEET 3: Discrepancies Only
  // --------------------------------------------------------------------------
  const discrepancies = result.rows.filter(r => r.variance !== 0);
  if (discrepancies.length > 0) {
    const wsIssues = wb.addWorksheet('Discrepancies Only', {
      views: [{ showGridLines: true }],
    });

    wsIssues.addRow(detailHeaders);
    wsIssues.getRow(1).eachCell(cell => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF991B1B' } }; // Red header
      cell.font = HEADER_FONT;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });

    discrepancies.forEach(item => {
      const row = wsIssues.addRow([
        item.color,
        item.style,
        item.size,
        item.description,
        item.invQty,
        item.ifsQty,
        item.variance,
        item.statusLabel,
        item.matchingPoNumbers.join(', '),
        item.matchingTransportTasks.join(', '),
        item.invRowCount,
        item.ifsRowCount,
      ]);

      row.eachCell((c, colIdx) => {
        c.font = { name: 'Segoe UI', size: 9 };
        c.border = BORDER_STYLE;
        if (colIdx === 1) c.numFmt = '@';
        if (colIdx >= 5 && colIdx <= 7) c.numFmt = '#,##0';
      });

      row.getCell(7).font = { name: 'Segoe UI', size: 9, bold: true, color: { argb: 'FFDC2626' } };
      row.getCell(8).font = { name: 'Segoe UI', size: 9, bold: true, color: { argb: 'FFDC2626' } };
    });

    wsIssues.columns = wsDetails.columns;
  }

  // --------------------------------------------------------------------------
  // SHEET 4: Filtered Inventory Data
  // --------------------------------------------------------------------------
  const wsInvRaw = wb.addWorksheet('Filtered Inv Data', { views: [{ showGridLines: true }] });
  wsInvRaw.addRow([
    'Wh Id', 'PO Number', 'Color / Part No', 'Actual Qty', 'Description',
    'Size', 'Style', 'Pallet', 'Lot Number', 'Gate Pass Id', 'GRN Number',
  ]);
  wsInvRaw.getRow(1).eachCell(cell => {
    cell.fill = HEADER_FILL;
    cell.font = HEADER_FONT;
  });

  result.filteredInvRecords.slice(0, 15000).forEach(r => {
    const row = wsInvRaw.addRow([
      r.whId, r.rawPo, r.color, r.actualQty, r.description,
      r.size, r.style, r.pallet, r.lotNumber, r.gatePassId, r.grnNumber,
    ]);
    row.eachCell((c, idx) => {
      c.font = { name: 'Segoe UI', size: 8.5 };
      c.border = BORDER_STYLE;
      if (idx === 3) c.numFmt = '@';
      if (idx === 4) c.numFmt = '#,##0';
    });
  });

  wsInvRaw.columns = [
    { width: 10 }, { width: 22 }, { width: 16 }, { width: 12 }, { width: 34 },
    { width: 10 }, { width: 14 }, { width: 16 }, { width: 14 }, { width: 14 }, { width: 14 },
  ];

  // --------------------------------------------------------------------------
  // SHEET 5: Filtered IFS Data
  // --------------------------------------------------------------------------
  const wsIfsRaw = wb.addWorksheet('Filtered IFS Data', { views: [{ showGridLines: true }] });
  wsIfsRaw.addRow([
    'Transaction ID', 'Transaction Code', 'Part No', 'Quantity', 'Part Description',
    'Site', 'Note (Transport Task)', 'Performed By', 'Applied Date',
  ]);
  wsIfsRaw.getRow(1).eachCell(cell => {
    cell.fill = HEADER_FILL;
    cell.font = HEADER_FONT;
  });

  result.filteredIfsRecords.slice(0, 15000).forEach(r => {
    const row = wsIfsRaw.addRow([
      r.transactionId, r.transactionCode, r.partNo, r.quantity, r.partDescription,
      r.site, r.note, r.performedBy, r.appliedDate,
    ]);
    row.eachCell((c, idx) => {
      c.font = { name: 'Segoe UI', size: 8.5 };
      c.border = BORDER_STYLE;
      if (idx === 3) c.numFmt = '@';
      if (idx === 4) c.numFmt = '#,##0';
    });
  });

  wsIfsRaw.columns = [
    { width: 16 }, { width: 16 }, { width: 16 }, { width: 12 }, { width: 34 },
    { width: 10 }, { width: 26 }, { width: 14 }, { width: 16 },
  ];

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

// ----------------------------------------------------------------------------
// Copy Formatted Summary for Email / WhatsApp
// ----------------------------------------------------------------------------

export function copyGdnReconSummary(result: GdnReconResult): string {
  const { summary, rows } = result;
  const isAllMatched = summary.issueSkusCount === 0;

  const topDiscrepancies = rows
    .filter(r => r.variance !== 0)
    .slice(0, 10);

  const lines = [
    `*━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━*`,
    `*EFL 3PL — RANJANAS GDN RECONCILIATION SUMMARY*`,
    `*━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━*`,
    `📅 Date: ${new Date().toLocaleDateString('en-GB')} ${new Date().toLocaleTimeString()}`,
    `📦 PO Number(s): ${summary.selectedPos.join(', ') || 'ALL'}`,
    `🚚 Transport Task(s): ${summary.selectedTasks.join(', ') || 'ALL'}`,
    `📊 Overall Status: ${isAllMatched ? '✅ ALL 100% RECONCILED' : '⚠️ DISCREPANCIES DETECTED'}`,
    ``,
    `*── QUANTITY RECONCILIATION ──*`,
    `• Total Unique SKUs/Colors : ${summary.totalUniqueSkus.toLocaleString()}`,
    `• Inventory Qty (Actual)   : ${summary.totalInvQty.toLocaleString()} pcs`,
    `• IFS Transaction Qty      : ${summary.totalIfsQty.toLocaleString()} pcs`,
    `• Net Variance (IFS - Inv) : ${summary.totalVariance > 0 ? '+' : ''}${summary.totalVariance.toLocaleString()} pcs`,
    `• Matched SKUs (Var = 0)   : ${summary.matchedSkusCount.toLocaleString()} (${summary.matchRate}%)`,
    `• Issue SKUs (Var != 0)    : ${summary.issueSkusCount.toLocaleString()}`,
    ``,
  ];

  if (topDiscrepancies.length > 0) {
    lines.push(`*── TOP DISCREPANCIES (Sample) ──*`);
    topDiscrepancies.forEach((d, idx) => {
      lines.push(
        `${idx + 1}. Color: ${d.color} | Inv: ${d.invQty} | IFS: ${d.ifsQty} | Var: ${d.variance > 0 ? '+' : ''}${d.variance} (${d.status})`
      );
    });
    if (summary.issueSkusCount > topDiscrepancies.length) {
      lines.push(`... and ${summary.issueSkusCount - topDiscrepancies.length} more discrepancies (see exported Excel report).`);
    }
    lines.push(``);
  }

  lines.push(
    `*Generated automatically by EFL 3PL Cloud Logistics Portal*`,
    `*━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━*`
  );

  return lines.join('\n');
}
