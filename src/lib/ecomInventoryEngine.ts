import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';

// ============================================================================
// Types & Interfaces for ECOM Inventory Check Macro
// ============================================================================

export interface EcomLoadLog {
  fileName: string;
  filePath: string;
  loadDateTime: string;
  status: string;
  rowCount: number;
  fileType: string;
  category: string;
  errorDetails: string;
  isSuccess?: boolean;
}

export interface EcomSalesOrderRow {
  rowId: number;
  originalRow: any[];
  orderNo: string;                // Col B (Index 1)
  itemSkuCode: string;            // Col AM (Index 38 or found header)
  extractedSku: string;           // Base SKU stripped before '_'
  matchedCustomerOrderNo: string; // Order No or 'Not Found'
  isMatched: boolean;
  inventoryQty: number;           // 1 if allocated, 0 otherwise
  availableInventory: number;     // Total warehouse stock for this SKU
  status: 'sufficient' | 'partial' | 'no_stock';
}

export interface EcomMatchSummary {
  totalCusOrders: number;
  totalSalesOrders: number;
  matchedCount: number;
  deletedCount: number;           // Unmatched Sales Orders eliminated
  matchPercentage: number;
  unmatchedCusOrdersCount: number;
  unmatchedCusOrdersList: string[]; // Orders in CUSORDER not found in SALESORDER
  sufficientStockCount: number;   // Green
  partialStockCount: number;      // Purple
  noStockCount: number;           // Red
  totalWarehouseStock: number;
  inventoryRowsKept: number;
  inventoryRowsDeleted: number;
  bgColLetter: string;
}

export interface EcomProcessingResult {
  summary: EcomMatchSummary;
  salesOrders: EcomSalesOrderRow[];
  salesHeaders: string[];
  matchedColIdx: number;
  extractedSkuColIdx: number;
  invQtyColIdx: number;
  availableInvColIdx: number;
  cleanedInventory: any[][];
  cleanedInventoryHeaders: string[];
  logs: EcomLoadLog[];
}

// ============================================================================
// Helper Functions & SKU Lookup Mapping
// ============================================================================

export interface SkuLookupMap {
  gtinToPart: Record<string, string>;
  partToGtin: Record<string, string>;
  styleToPart: Record<string, string>;
}

export function buildSkuLookupMap(masterSkuRows?: string[][]): SkuLookupMap {
  const gtinToPart: Record<string, string> = {};
  const partToGtin: Record<string, string> = {};
  const styleToPart: Record<string, string> = {};

  if (!masterSkuRows || masterSkuRows.length < 2) {
    return { gtinToPart, partToGtin, styleToPart };
  }

  const headers = masterSkuRows[0].map((h) => cleanCellString(h).toLowerCase());
  const partIdx = headers.findIndex(
    (h) => h.includes('sales part') || h.includes('inventory part') || h === 'part no' || h === 'sku'
  );
  const gtinIdx = headers.findIndex((h) => h.includes('gtin') || h.includes('barcode'));
  const styleIdx = headers.findIndex((h) => h.includes('style'));

  const pIdx = partIdx >= 0 ? partIdx : 0;
  const gIdx = gtinIdx >= 0 ? gtinIdx : 2;
  const sIdx = styleIdx >= 0 ? styleIdx : 10;

  for (let i = 1; i < masterSkuRows.length; i++) {
    const row = masterSkuRows[i];
    if (!row) continue;
    const part = cleanCellString(row[pIdx]);
    const gtin = cleanCellString(row[gIdx]);
    const style = cleanCellString(row[sIdx]);

    if (part && gtin) {
      gtinToPart[gtin] = part;
      partToGtin[part] = gtin;
      // Leading zero stripped variant
      const unpaddedGtin = gtin.replace(/^0+/, '');
      if (unpaddedGtin) gtinToPart[unpaddedGtin] = part;
    }
    if (part && style) {
      styleToPart[style] = part;
    }
  }

  return { gtinToPart, partToGtin, styleToPart };
}

export function formatCurrentTimestamp(): string {
  const d = new Date();
  const pad = (n: number) => n.toString().padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

export function getColumnLetter(colIndex1Based: number): string {
  let temp = colIndex1Based;
  let letter = '';
  while (temp > 0) {
    const mod = (temp - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    temp = Math.floor((temp - mod) / 26);
  }
  return letter || 'A';
}

export function extractBaseSku(rawSku: any): string {
  if (rawSku === null || rawSku === undefined) return '';
  const s = String(rawSku).trim();
  const underscorePos = s.indexOf('_');
  if (underscorePos > 0) {
    return s.substring(0, underscorePos).trim();
  }
  return s;
}

function cleanCellString(val: any): string {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

function cleanCellNumber(val: any): number {
  if (val === null || val === undefined) return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val).replace(/,/g, '').trim();
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

// ============================================================================
// PART 1: PARSE CUSTOMER ORDERS (CUSORDER)
// ============================================================================

export function parseCustomerOrders(
  files: { name: string; buffer: ArrayBuffer }[]
): {
  rows: any[][];
  headers: string[];
  orderNumbers: Set<string>;
  orderList: string[];
  logs: EcomLoadLog[];
} {
  const logs: EcomLoadLog[] = [];
  const allRows: any[][] = [];
  let detectedHeaders: string[] = [];
  const orderNumbers = new Set<string>();
  const orderList: string[] = [];

  for (const f of files) {
    const fileExt = f.name.split('.').pop()?.toLowerCase() || '';
    try {
      const wb = XLSX.read(f.buffer, { type: 'array', cellDates: true, raw: true });
      if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
        logs.push({
          fileName: f.name,
          filePath: f.name,
          loadDateTime: formatCurrentTimestamp(),
          status: 'Empty File',
          rowCount: 0,
          fileType: fileExt,
          category: 'Customer Order',
          errorDetails: 'No worksheets found in workbook',
          isSuccess: false,
        });
        continue;
      }

      // Priority 1: sheet named "cusorder" (case-insensitive)
      let targetSheetName = wb.SheetNames.find(
        (name) => name.trim().toLowerCase() === 'cusorder'
      );

      // Priority 2: first sheet with rows > 1
      if (!targetSheetName) {
        for (const name of wb.SheetNames) {
          const ws = wb.Sheets[name];
          const data: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
          if (data && data.length > 1) {
            targetSheetName = name;
            break;
          }
        }
      }

      // Fallback: sheet 1
      if (!targetSheetName) targetSheetName = wb.SheetNames[0];

      const ws = wb.Sheets[targetSheetName];
      const data: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });

      if (!data || data.length === 0) {
        logs.push({
          fileName: f.name,
          filePath: f.name,
          loadDateTime: formatCurrentTimestamp(),
          status: 'Empty File',
          rowCount: 0,
          fileType: fileExt,
          category: 'Customer Order',
          errorDetails: 'File is empty',
          isSuccess: false,
        });
        continue;
      }

      if (detectedHeaders.length === 0 && data.length > 0) {
        detectedHeaders = data[0].map((h) => cleanCellString(h));
        logs.push({
          fileName: f.name,
          filePath: f.name,
          loadDateTime: formatCurrentTimestamp(),
          status: 'Header Loaded',
          rowCount: 1,
          fileType: fileExt,
          category: 'Customer Order',
          errorDetails: '',
          isSuccess: true,
        });
      }

      const dataRows = data.slice(1);
      let validRowCount = 0;

      for (const r of dataRows) {
        if (!r || r.length === 0) continue;
        const colAVal = cleanCellString(r[0]);
        if (colAVal) {
          orderNumbers.add(colAVal);
          orderList.push(colAVal);
          allRows.push(r);
          validRowCount++;
        }
      }

      logs.push({
        fileName: f.name,
        filePath: f.name,
        loadDateTime: formatCurrentTimestamp(),
        status: 'Data Loaded',
        rowCount: validRowCount,
        fileType: fileExt,
        category: 'Customer Order',
        errorDetails: '',
        isSuccess: true,
      });
    } catch (err: any) {
      logs.push({
        fileName: f.name,
        filePath: f.name,
        loadDateTime: formatCurrentTimestamp(),
        status: 'Could Not Open',
        rowCount: 0,
        fileType: fileExt,
        category: 'Customer Order',
        errorDetails: err?.message || 'File corrupted or password protected',
        isSuccess: false,
      });
    }
  }

  return {
    rows: allRows,
    headers: detectedHeaders,
    orderNumbers,
    orderList,
    logs,
  };
}

// ============================================================================
// PART 2: PARSE SALES ORDERS (SALESORDER)
// ============================================================================

export function parseSalesOrders(
  files: { name: string; buffer: ArrayBuffer }[]
): {
  rows: any[][];
  headers: string[];
  amColIdx: number;
  logs: EcomLoadLog[];
} {
  const logs: EcomLoadLog[] = [];
  const allRows: any[][] = [];
  let detectedHeaders: string[] = [];
  let amColIdx = 38; // Default to column AM (39th column, 0-indexed 38)

  for (const f of files) {
    const fileExt = f.name.split('.').pop()?.toLowerCase() || '';
    try {
      const wb = XLSX.read(f.buffer, { type: 'array', cellDates: true, raw: true });
      if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
        logs.push({
          fileName: f.name,
          filePath: f.name,
          loadDateTime: formatCurrentTimestamp(),
          status: 'Empty File',
          rowCount: 0,
          fileType: fileExt,
          category: 'Sales Order',
          errorDetails: 'No worksheets found in workbook',
          isSuccess: false,
        });
        continue;
      }

      // Priority 1: sheet named "salesorder" (case-insensitive)
      let targetSheetName = wb.SheetNames.find(
        (name) => name.trim().toLowerCase() === 'salesorder'
      );

      // Priority 2: first sheet with rows > 1
      if (!targetSheetName) {
        for (const name of wb.SheetNames) {
          const ws = wb.Sheets[name];
          const data: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
          if (data && data.length > 1) {
            targetSheetName = name;
            break;
          }
        }
      }

      if (!targetSheetName) targetSheetName = wb.SheetNames[0];

      const ws = wb.Sheets[targetSheetName];
      const data: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });

      if (!data || data.length === 0) {
        logs.push({
          fileName: f.name,
          filePath: f.name,
          loadDateTime: formatCurrentTimestamp(),
          status: 'Empty File',
          rowCount: 0,
          fileType: fileExt,
          category: 'Sales Order',
          errorDetails: 'File is empty',
          isSuccess: false,
        });
        continue;
      }

      if (detectedHeaders.length === 0 && data.length > 0) {
        detectedHeaders = data[0].map((h) => cleanCellString(h));

        // Find AM column ("Item SKU Code")
        for (let i = 0; i < detectedHeaders.length; i++) {
          const h = detectedHeaders[i].toLowerCase();
          if (
            h.includes('item sku') ||
            h.includes('sku code') ||
            h === 'item sku code' ||
            h === 'seller sku' ||
            h === 'sku'
          ) {
            amColIdx = i;
            break;
          }
        }

        logs.push({
          fileName: f.name,
          filePath: f.name,
          loadDateTime: formatCurrentTimestamp(),
          status: 'Header Loaded',
          rowCount: 1,
          fileType: fileExt,
          category: 'Sales Order',
          errorDetails: `SKU Column detected at Col ${getColumnLetter(amColIdx + 1)} (${detectedHeaders[amColIdx] || 'Item SKU Code'})`,
          isSuccess: true,
        });
      }

      const dataRows = data.slice(1);
      let validRowCount = 0;

      for (const r of dataRows) {
        if (!r || r.length === 0) continue;
        const colBVal = cleanCellString(r[1]); // Col B is Sales Order No
        if (colBVal) {
          allRows.push(r);
          validRowCount++;
        }
      }

      logs.push({
        fileName: f.name,
        filePath: f.name,
        loadDateTime: formatCurrentTimestamp(),
        status: 'Data Loaded',
        rowCount: validRowCount,
        fileType: fileExt,
        category: 'Sales Order',
        errorDetails: '',
        isSuccess: true,
      });
    } catch (err: any) {
      logs.push({
        fileName: f.name,
        filePath: f.name,
        loadDateTime: formatCurrentTimestamp(),
        status: 'Could Not Open',
        rowCount: 0,
        fileType: fileExt,
        category: 'Sales Order',
        errorDetails: err?.message || 'File corrupted or password protected',
        isSuccess: false,
      });
    }
  }

  return {
    rows: allRows,
    headers: detectedHeaders,
    amColIdx,
    logs,
  };
}

// ============================================================================
// PART 3: PROCESS INVENTORY SHEET (CLEANUP & FILTER BG = 0)
// ============================================================================

export function processInventoryReport(
  file: { name: string; buffer: ArrayBuffer },
  skuLookup?: SkuLookupMap
): {
  cleanedRows: any[][];
  headers: string[];
  invDict: Record<string, number>;
  logs: EcomLoadLog[];
  keptCount: number;
  deleteCount: number;
  totalWarehouseStock: number;
  bgColLetter: string;
  skuColIdx: number;
  qtyColIdx: number;
} {
  const logs: EcomLoadLog[] = [];
  const fileExt = file.name.split('.').pop()?.toLowerCase() || '';

  try {
    const wb = XLSX.read(file.buffer, { type: 'array', cellDates: true, raw: true });
    if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
      throw new Error('No sheets found in inventory file');
    }

    let targetSheetName = wb.SheetNames.find(
      (name) => name.trim().toLowerCase() === 'inventory'
    );
    if (!targetSheetName) targetSheetName = wb.SheetNames[0];

    const ws = wb.Sheets[targetSheetName];
    let rawData: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });

    if (!rawData || rawData.length === 0) {
      throw new Error('Inventory sheet is empty');
    }

    // Step 1: Remove merged title row if row 2 has headers and row 1 doesn't
    const isHeaderRow = (row: any[]) => {
      if (!row) return false;
      const joined = row.map((c) => cleanCellString(c).toLowerCase()).join(' ');
      return (
        joined.includes('pick id') ||
        joined.includes('sku') ||
        joined.includes('part') ||
        joined.includes('wh id') ||
        joined.includes('item number') ||
        joined.includes('actual qty')
      );
    };

    const hasHeaderRow1 = isHeaderRow(rawData[0]);
    const hasHeaderRow2 = rawData.length > 1 ? isHeaderRow(rawData[1]) : false;

    if (hasHeaderRow2 && !hasHeaderRow1) {
      rawData = rawData.slice(1);
    }

    // Step 2: Handle text lumped in Column A
    if (rawData.length > 1) {
      const firstDataRow = rawData[1];
      if (
        (rawData[0].length === 1 || (firstDataRow && firstDataRow.length <= 1)) &&
        typeof rawData[0][0] === 'string' &&
        (rawData[0][0].includes(',') ||
          rawData[0][0].includes('\t') ||
          rawData[0][0].includes('|') ||
          rawData[0][0].includes(';'))
      ) {
        // Delimited splitting
        const delimiter = rawData[0][0].includes('|')
          ? '|'
          : rawData[0][0].includes('\t')
          ? '\t'
          : rawData[0][0].includes(';')
          ? ';'
          : ',';
        rawData = rawData.map((row) => {
          if (row.length === 1 && typeof row[0] === 'string') {
            return row[0].split(delimiter).map((c: string) => c.trim());
          }
          return row;
        });
      }
    }

    const headers = rawData[0].map((h) => cleanCellString(h));

    // Step 3: Find "Pick Id" column (or BG / Balance / Quantity / Available)
    let bgColIdx = -1;

    // Exact match for "pick id"
    for (let i = 0; i < headers.length; i++) {
      if (headers[i].toLowerCase() === 'pick id') {
        bgColIdx = i;
        break;
      }
    }

    if (bgColIdx === -1) {
      for (let i = 0; i < headers.length; i++) {
        const h = headers[i].toLowerCase();
        if (h.includes('pick id') || h.includes('pickid')) {
          bgColIdx = i;
          break;
        }
      }
    }

    if (bgColIdx === -1) {
      for (let i = 0; i < headers.length; i++) {
        const h = headers[i].toLowerCase();
        if (
          h.includes('bg') ||
          h.includes('balance') ||
          h.includes('available') ||
          h.includes('stock') ||
          h.includes('qty')
        ) {
          bgColIdx = i;
          break;
        }
      }
    }

    const bgColLetter = bgColIdx >= 0 ? getColumnLetter(bgColIdx + 1) : 'Pick Id';

    // Step 4: Find Quantity Column
    // Priority 1: Exact match for 'actual qty' or 'actual quantity' (Image 2 Col 5!)
    let qtyColIdx = -1;
    for (let i = 0; i < headers.length; i++) {
      const h = headers[i].toLowerCase();
      if (h === 'actual qty' || h === 'actual quantity' || h.startsWith('actual qty')) {
        qtyColIdx = i;
        break;
      }
    }

    // Priority 2: Check for available stock / balance
    if (qtyColIdx === -1) {
      for (let i = 0; i < headers.length; i++) {
        const h = headers[i].toLowerCase();
        if (
          h.includes('available qty') ||
          h.includes('available stock') ||
          h.includes('avail qty')
        ) {
          qtyColIdx = i;
          break;
        }
      }
    }

    // Priority 3: Check for general qty / stock (excluding unavailable)
    if (qtyColIdx === -1) {
      for (let i = 0; i < headers.length; i++) {
        const h = headers[i].toLowerCase();
        if (!h.includes('unavailable') && !h.includes('hold') && !h.includes('block')) {
          if (
            h.includes('qty') ||
            h.includes('quantity') ||
            h.includes('stock') ||
            h.includes('balance')
          ) {
            qtyColIdx = i;
            break;
          }
        }
      }
    }

    // Priority 4: Column 9 (Col I) if numeric in row 2
    if (qtyColIdx === -1 && headers.length >= 9 && rawData.length > 1) {
      if (typeof rawData[1][8] === 'number' || !isNaN(parseFloat(rawData[1][8]))) {
        qtyColIdx = 8;
      }
    }

    // Fallback: Col 5 (index 4) or Col 2 (index 1)
    if (qtyColIdx === -1) {
      qtyColIdx = headers.length >= 5 ? 4 : 1;
    }

    // Step 5: Find SKU Columns & Identifiers
    // Check Col 20 (Col T, index 19 as in VBA macro)
    const hasCol20 = headers.length >= 20;

    // Check Item Number Column (e.g. AMANTE-8903129354608 in Image 2 Col 2)
    let itemNumColIdx = -1;
    for (let i = 0; i < headers.length; i++) {
      const h = headers[i].toLowerCase();
      if (
        !h.includes('client') &&
        !h.includes('customer') &&
        !h.includes('description') &&
        (h === 'item number' ||
          h === 'item code' ||
          h === 'sku' ||
          h === 'part number' ||
          h === 'item no' ||
          h.includes('part no'))
      ) {
        itemNumColIdx = i;
        break;
      }
    }

    // Default primary SKU column
    let skuColIdx = hasCol20 ? 19 : itemNumColIdx >= 0 ? itemNumColIdx : 0;

    // Step 6: Filter rows: KEEP ONLY rows where "Pick Id" == 0 OR BLANK
    let keptCount = 0;
    let deleteCount = 0;
    let totalWarehouseStock = 0;
    const cleanedRows: any[][] = [];
    const invDict: Record<string, number> = {};

    for (let rIdx = 1; rIdx < rawData.length; rIdx++) {
      const row = rawData[rIdx];
      if (!row || row.length === 0) continue;

      let shouldKeep = false;

      if (bgColIdx === -1) {
        shouldKeep = true;
      } else {
        const rawBgVal = row[bgColIdx];
        if (rawBgVal === null || rawBgVal === undefined || rawBgVal === '') {
          shouldKeep = true;
        } else {
          const numVal = cleanCellNumber(rawBgVal);
          if (numVal === 0 || String(rawBgVal).trim() === '0') {
            shouldKeep = true;
          }
        }
      }

      if (shouldKeep) {
        cleanedRows.push(row);
        keptCount++;

        const qtyVal = cleanCellNumber(row[qtyColIdx]);
        totalWarehouseStock += qtyVal;

        // Extract ALL possible keys for this inventory row
        const keysToAdd = new Set<string>();

        // 1. Value from Column 20 (Col T)
        if (hasCol20 && row.length >= 20) {
          const val20 = cleanCellString(row[19]);
          if (val20) keysToAdd.add(val20);
        }

        // 2. Value from Item Number Column (e.g. AMANTE-8903129354608)
        if (itemNumColIdx >= 0 && row.length > itemNumColIdx) {
          const valItemNum = cleanCellString(row[itemNumColIdx]);
          if (valItemNum) {
            keysToAdd.add(valItemNum);

            // 3. Extracted GTIN Barcode (without AMANTE- prefix)
            const gtin = valItemNum.replace(/^AMANTE-/i, '').trim();
            if (gtin) {
              keysToAdd.add(gtin);

              // 4. Cross-reference GTIN -> Part No using Master SKU DB!
              if (skuLookup && skuLookup.gtinToPart[gtin]) {
                keysToAdd.add(skuLookup.gtinToPart[gtin]);
              }
            }
          }
        }

        // 5. Value from primary SKU column
        if (skuColIdx >= 0 && row.length > skuColIdx) {
          const valSku = cleanCellString(row[skuColIdx]);
          if (valSku) {
            keysToAdd.add(valSku);
            const valSkuGtin = valSku.replace(/^AMANTE-/i, '').trim();
            if (valSkuGtin) keysToAdd.add(valSkuGtin);

            if (skuLookup && skuLookup.gtinToPart[valSkuGtin]) {
              keysToAdd.add(skuLookup.gtinToPart[valSkuGtin]);
            }
            if (skuLookup && skuLookup.partToGtin[valSku]) {
              keysToAdd.add(skuLookup.partToGtin[valSku]);
            }
          }
        }

        // Add quantity to invDict for every resolved identifier
        for (const k of keysToAdd) {
          if (!k) continue;
          invDict[k] = (invDict[k] || 0) + qtyVal;
          // Unpadded variant if numeric
          const unpadded = k.replace(/^0+/, '');
          if (unpadded && unpadded !== k) {
            invDict[unpadded] = (invDict[unpadded] || 0) + qtyVal;
          }
        }
      } else {
        deleteCount++;
      }
    }

    logs.push({
      fileName: file.name,
      filePath: file.name,
      loadDateTime: formatCurrentTimestamp(),
      status: 'Inventory Loaded & Processed',
      rowCount: keptCount,
      fileType: fileExt,
      category: 'Inventory',
      errorDetails: `${keptCount} rows kept (${bgColLetter}=0 or blank), ${deleteCount} rows deleted (${bgColLetter}<>0). Total Stock: ${totalWarehouseStock} units. Qty Col: ${getColumnLetter(qtyColIdx + 1)} (${headers[qtyColIdx] || 'Qty'}). SKU Col: ${getColumnLetter(skuColIdx + 1)} (${headers[skuColIdx] || 'SKU'}).`,
      isSuccess: true,
    });

    return {
      cleanedRows,
      headers,
      invDict,
      logs,
      keptCount,
      deleteCount,
      totalWarehouseStock,
      bgColLetter,
      skuColIdx,
      qtyColIdx,
    };
  } catch (err: any) {
    logs.push({
      fileName: file.name,
      filePath: file.name,
      loadDateTime: formatCurrentTimestamp(),
      status: 'Could Not Open',
      rowCount: 0,
      fileType: fileExt,
      category: 'Inventory',
      errorDetails: err?.message || 'Error processing inventory file',
      isSuccess: false,
    });

    return {
      cleanedRows: [],
      headers: [],
      invDict: {},
      logs,
      keptCount: 0,
      deleteCount: 0,
      totalWarehouseStock: 0,
      bgColLetter: 'N/A',
      skuColIdx: -1,
      qtyColIdx: -1,
    };
  }
}

// ============================================================================
// PART 4: MASTER PROCESS RUNNER (MATCH ORDERS & ALLOCATE INVENTORY)
// ============================================================================

export function runEcomInventoryMatching(
  cusOrderNumbers: Set<string>,
  salesRows: any[][],
  salesHeaders: string[],
  amColIdx: number,
  invDict: Record<string, number>,
  keptCount: number,
  deleteCount: number,
  bgColLetter: string,
  cleanedInventory: any[][] = [],
  inventoryHeaders: string[] = [],
  priorLogs: EcomLoadLog[] = [],
  skuLookup?: SkuLookupMap,
  totalWarehouseStockFromInventory: number = 0
): EcomProcessingResult {
  const logs: EcomLoadLog[] = [...priorLogs];

  // Helper to resolve canonical SKU key in inventory dictionary
  const resolveCanonicalSku = (sku: string): string => {
    if (!sku) return '';
    const trimmed = sku.trim();
    if (invDict[trimmed] !== undefined && invDict[trimmed] > 0) return trimmed;

    const unpadded = trimmed.replace(/^0+/, '');
    if (unpadded && invDict[unpadded] !== undefined && invDict[unpadded] > 0) return unpadded;

    if (skuLookup) {
      // If sku is a Part No (e.g. 217471), check its GTIN barcode (8903129288972)
      const gtin = skuLookup.partToGtin[trimmed] || skuLookup.partToGtin[unpadded];
      if (gtin) {
        if (invDict[gtin] !== undefined && invDict[gtin] > 0) return gtin;
        if (invDict['AMANTE-' + gtin] !== undefined && invDict['AMANTE-' + gtin] > 0) return 'AMANTE-' + gtin;
      }

      // If sku is a GTIN barcode, check its Part No
      const part = skuLookup.gtinToPart[trimmed] || skuLookup.gtinToPart[unpadded];
      if (part) {
        if (invDict[part] !== undefined && invDict[part] > 0) return part;
      }
    }

    // Direct AMANTE- prefix check
    if (invDict['AMANTE-' + trimmed] !== undefined && invDict['AMANTE-' + trimmed] > 0) {
      return 'AMANTE-' + trimmed;
    }

    // Fallback: check presence even if 0
    if (invDict[trimmed] !== undefined) return trimmed;
    if (skuLookup && skuLookup.partToGtin[trimmed] && invDict[skuLookup.partToGtin[trimmed]] !== undefined) {
      return skuLookup.partToGtin[trimmed];
    }
    if (skuLookup && skuLookup.partToGtin[trimmed] && invDict['AMANTE-' + skuLookup.partToGtin[trimmed]] !== undefined) {
      return 'AMANTE-' + skuLookup.partToGtin[trimmed];
    }

    return trimmed;
  };

  // 1. Process Sales Orders & XLOOKUP Match with CUSORDER
  const matchedSalesRows: EcomSalesOrderRow[] = [];
  let matchCount = 0;
  let deletedSalesCount = 0;
  const matchedSalesOrderNumbers = new Set<string>();

  for (let i = 0; i < salesRows.length; i++) {
    const row = salesRows[i];
    const orderNo = cleanCellString(row[1]); // Col B is Order No
    const rawSku = cleanCellString(row[amColIdx]); // Col AM is SKU
    const extractedSku = extractBaseSku(rawSku);

    const isMatched = cusOrderNumbers.has(orderNo);

    if (isMatched) {
      matchCount++;
      matchedSalesOrderNumbers.add(orderNo);
      matchedSalesRows.push({
        rowId: i + 1,
        originalRow: row,
        orderNo,
        itemSkuCode: rawSku,
        extractedSku,
        matchedCustomerOrderNo: orderNo,
        isMatched: true,
        inventoryQty: 0,
        availableInventory: 0,
        status: 'no_stock',
      });
    } else {
      deletedSalesCount++;
      // In VBA Step 6, unmatched rows are deleted from active sales list
    }
  }

  // 2. Identify unmatched orders in CUSORDER (Orders in CUSORDER that are NOT in SALESORDER)
  const unmatchedCusOrdersList: string[] = [];
  for (const cusOrder of cusOrderNumbers) {
    if (!matchedSalesOrderNumbers.has(cusOrder)) {
      unmatchedCusOrdersList.push(cusOrder);
    }
  }
  const unmatchedCusOrdersCount = unmatchedCusOrdersList.length;

  // 3. Group matched Sales Orders by Canonical SKU
  const skuOrderMap = new Map<string, EcomSalesOrderRow[]>();
  for (const sRow of matchedSalesRows) {
    const canonicalKey = resolveCanonicalSku(sRow.extractedSku) || sRow.extractedSku;
    if (canonicalKey) {
      if (!skuOrderMap.has(canonicalKey)) {
        skuOrderMap.set(canonicalKey, []);
      }
      skuOrderMap.get(canonicalKey)!.push(sRow);
    }
  }

  // 4. Sequential Inventory Allocation & Color Coding
  let sufficientStockCount = 0;
  let partialStockCount = 0;
  let noStockCount = 0;
  let allocatedStockTotal = 0;

  for (const [skuKey, orderList] of skuOrderMap.entries()) {
    const totalAvailable = invDict[skuKey] || 0;
    allocatedStockTotal += totalAvailable;
    let remainingQty = totalAvailable;
    const totalOrders = orderList.length;
    const hasInventory = totalAvailable > 0;

    for (let orderIndex = 0; orderIndex < totalOrders; orderIndex++) {
      const order = orderList[orderIndex];
      order.availableInventory = totalAvailable;

      if (hasInventory) {
        if (remainingQty > 0) {
          order.inventoryQty = 1;
          remainingQty -= 1;
          order.status = 'sufficient';
          sufficientStockCount++;
        } else {
          order.inventoryQty = 0;
          if (totalAvailable > 0 && totalAvailable < totalOrders) {
            order.status = 'partial';
            partialStockCount++;
          } else {
            order.status = 'no_stock';
            noStockCount++;
          }
        }
      } else {
        order.inventoryQty = 0;
        order.status = 'no_stock';
        noStockCount++;
      }
    }

    // Adjustment: Ensure any unfulfilled orders for a partially fulfilled SKU are marked as partial
    if (hasInventory && totalAvailable > 0 && totalAvailable < totalOrders) {
      for (const order of orderList) {
        if (order.inventoryQty === 0 && order.status !== 'partial') {
          order.status = 'partial';
          partialStockCount++;
          if (noStockCount > 0) noStockCount--;
        }
      }
    }
  }

  // Calculate Match Percentage
  const totalSalesProcessed = matchCount + deletedSalesCount;
  const matchPercentage =
    totalSalesProcessed > 0 ? (matchCount / totalSalesProcessed) * 100 : 0;

  // Append Log
  logs.push({
    fileName: 'XLOOKUP Match & Delete & SKU Extract',
    filePath: 'SALESORDER vs CUSORDER',
    loadDateTime: formatCurrentTimestamp(),
    status: 'Completed',
    rowCount: matchCount,
    fileType: 'Operation',
    category: 'Matching',
    errorDetails: `${matchCount} matched, ${deletedSalesCount} deleted. Total: ${totalSalesProcessed}. Match: ${matchPercentage.toFixed(2)}%`,
    isSuccess: true,
  });

  const summary: EcomMatchSummary = {
    totalCusOrders: cusOrderNumbers.size,
    totalSalesOrders: totalSalesProcessed,
    matchedCount: matchCount,
    deletedCount: deletedSalesCount,
    matchPercentage,
    unmatchedCusOrdersCount,
    unmatchedCusOrdersList,
    sufficientStockCount,
    partialStockCount,
    noStockCount,
    totalWarehouseStock: totalWarehouseStockFromInventory > 0 ? totalWarehouseStockFromInventory : allocatedStockTotal,
    inventoryRowsKept: keptCount,
    inventoryRowsDeleted: deleteCount,
    bgColLetter,
  };

  // Add new column headers to Sales Orders
  const updatedSalesHeaders = [...salesHeaders];
  const matchedColIdx = updatedSalesHeaders.length;
  updatedSalesHeaders.push('Matched Customer Order No');
  const extractedSkuColIdx = updatedSalesHeaders.length;
  updatedSalesHeaders.push('Extracted SKU');
  const invQtyColIdx = updatedSalesHeaders.length;
  updatedSalesHeaders.push('Inventory Qty');
  const availableInvColIdx = updatedSalesHeaders.length;
  updatedSalesHeaders.push('Available Inventory');

  return {
    summary,
    salesOrders: matchedSalesRows,
    salesHeaders: updatedSalesHeaders,
    matchedColIdx,
    extractedSkuColIdx,
    invQtyColIdx,
    availableInvColIdx,
    cleanedInventory,
    cleanedInventoryHeaders: inventoryHeaders,
    logs,
  };
}

// ============================================================================
// PART 5: PROFESSIONAL EXCEL EXPORT (EXCELJS MULTI-SHEET WORKBOOK)
// ============================================================================

export async function exportEcomInventoryExcel(
  result: EcomProcessingResult
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'EFL 3PL Amante Automation Engine';
  wb.lastModifiedBy = 'EFL 3PL Portal';
  wb.created = new Date();
  wb.modified = new Date();

  const { summary, salesOrders, salesHeaders, cleanedInventory, cleanedInventoryHeaders, logs } = result;

  // ==========================================================================
  // SHEET 1: SALESORDER
  // ==========================================================================
  const wsSales = wb.addWorksheet('SALESORDER', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 2 }],
  });

  // Row 1: XLOOKUP MATCH SUMMARY Banner
  wsSales.addRow([
    'XLOOKUP MATCH SUMMARY',
    'Total Sales Orders:',
    summary.totalSalesOrders,
    'Matched Orders:',
    summary.matchedCount,
    'Deleted Orders (Unmatched):',
    summary.deletedCount,
    'Match Percentage:',
    `${summary.matchPercentage.toFixed(2)}%`,
    'Sufficient Stock (Green):',
    summary.sufficientStockCount,
    'Partial Stock (Purple):',
    summary.partialStockCount,
    'No Stock (Red):',
    summary.noStockCount,
  ]);

  const summaryRow = wsSales.getRow(1);
  summaryRow.font = { bold: true, size: 10, color: { argb: 'FF000000' } };
  summaryRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFFF08A' }, // Yellow banner
  };
  summaryRow.alignment = { vertical: 'middle', horizontal: 'center' };
  summaryRow.height = 24;

  // Row 2: Headers
  wsSales.addRow(salesHeaders);
  const headerRow = wsSales.getRow(2);
  headerRow.height = 24;
  headerRow.font = { bold: true, size: 9, color: { argb: 'FFFFFFFF' } };
  headerRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF1E293B' }, // Dark slate
  };
  headerRow.alignment = { vertical: 'middle', horizontal: 'center' };

  // Highlight the 4 new columns in Cyan `#00B0F0` and Orange `#FFC000`
  const lastColsStart = salesHeaders.length - 3;
  for (let c = lastColsStart; c <= salesHeaders.length; c++) {
    const cell = headerRow.getCell(c);
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: c === salesHeaders.length ? 'FFFFC000' : 'FF00B0F0' },
    };
    cell.font = { bold: true, size: 9, color: { argb: 'FF000000' } };
  }

  // Data rows with allocation colors
  for (const sRow of salesOrders) {
    const rowValues = [...sRow.originalRow];
    // Append the 4 calculated columns
    rowValues.push(sRow.matchedCustomerOrderNo);
    rowValues.push(sRow.extractedSku);
    rowValues.push(sRow.inventoryQty);
    rowValues.push(sRow.availableInventory);

    const addedRow = wsSales.addRow(rowValues);
    addedRow.height = 19;
    addedRow.font = { size: 9 };

    // Apply color fill matching VBA macro
    let bgColor = 'FFFFFFFF';
    let textColor = 'FF000000';

    if (sRow.status === 'sufficient') {
      bgColor = 'FFD1FAE5'; // Soft Green
      textColor = 'FF166534';
    } else if (sRow.status === 'partial') {
      bgColor = 'FFEDE9FE'; // Soft Purple
      textColor = 'FF6B21A8';
    } else {
      bgColor = 'FFFFE4E6'; // Soft Red
      textColor = 'FF991B1B';
    }

    addedRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: bgColor },
    };
    addedRow.font = { size: 9, color: { argb: textColor } };
    addedRow.alignment = { vertical: 'middle' };
  }

  // Auto-fit columns
  wsSales.columns.forEach((col, idx) => {
    col.width = idx === 1 ? 26 : idx >= salesHeaders.length - 4 ? 20 : 16;
  });

  // ==========================================================================
  // SHEET 2: CUSORDER_UNMATCHED (Orders in CUSORDER not in SALESORDER)
  // ==========================================================================
  const wsUnmatched = wb.addWorksheet('CUSORDER_UNMATCHED');
  wsUnmatched.addRow(['WARNING: CUSTOMER ORDERS NOT FOUND IN SALES ORDERS']);
  const warnHeader = wsUnmatched.getRow(1);
  warnHeader.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } };
  warnHeader.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFDC2626' }, // Crimson Red
  };
  warnHeader.height = 28;

  wsUnmatched.addRow([
    `Total Unmatched: ${summary.unmatchedCusOrdersCount} orders found in Customer Orders that DO NOT appear in Sales Orders.`,
  ]);
  wsUnmatched.addRow([]);
  wsUnmatched.addRow(['Row #', 'Customer Order No', 'Status', 'Resolution Advice']);
  const warnColRow = wsUnmatched.getRow(4);
  warnColRow.font = { bold: true, size: 10 };
  warnColRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFF1F5F9' },
  };

  summary.unmatchedCusOrdersList.forEach((ordNo, idx) => {
    wsUnmatched.addRow([
      idx + 1,
      ordNo,
      'Missing from Sales Orders',
      'Verify if order was cancelled or pending dispatch',
    ]);
  });
  wsUnmatched.getColumn(1).width = 10;
  wsUnmatched.getColumn(2).width = 28;
  wsUnmatched.getColumn(3).width = 28;
  wsUnmatched.getColumn(4).width = 45;

  // ==========================================================================
  // SHEET 3: INVENTORY_CLEANED (Pick Id == 0)
  // ==========================================================================
  if (cleanedInventory.length > 0) {
    const wsInv = wb.addWorksheet('INVENTORY_CLEANED');
    if (cleanedInventoryHeaders.length > 0) {
      wsInv.addRow(cleanedInventoryHeaders);
      const invHead = wsInv.getRow(1);
      invHead.font = { bold: true, size: 9, color: { argb: 'FFFFFFFF' } };
      invHead.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF0F766E' }, // Teal
      };
    }
    for (const r of cleanedInventory) {
      wsInv.addRow(r);
    }
    wsInv.columns.forEach((c) => {
      c.width = 16;
    });
  }

  // ==========================================================================
  // SHEET 4: LOAD_LOG
  // ==========================================================================
  const wsLog = wb.addWorksheet('LOAD_LOG');
  wsLog.addRow([
    'File Name',
    'File Path',
    'Load Date & Time',
    'Status',
    'Number of Rows',
    'File Type',
    'Category',
    'Error Details',
  ]);
  const logHead = wsLog.getRow(1);
  logHead.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
  logHead.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF334155' },
  };

  for (const log of logs) {
    const addedLog = wsLog.addRow([
      log.fileName,
      log.filePath,
      log.loadDateTime,
      log.status,
      log.rowCount,
      log.fileType,
      log.category,
      log.errorDetails,
    ]);
    if (log.isSuccess) {
      addedLog.getCell(4).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF92D050' }, // VBA Green RGB(146, 208, 80)
      };
    }
  }
  wsLog.getColumn(1).width = 30;
  wsLog.getColumn(2).width = 45;
  wsLog.getColumn(3).width = 22;
  wsLog.getColumn(4).width = 26;
  wsLog.getColumn(5).width = 16;
  wsLog.getColumn(6).width = 14;
  wsLog.getColumn(7).width = 18;
  wsLog.getColumn(8).width = 45;

  // Generate buffer and trigger browser download
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  const stamp = new Date().toISOString().replace(/[-:T.]/g, '').slice(0, 14);
  a.download = `ECOM_Inventory_Check_Amante_${stamp}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ============================================================================
// PART 6: RICH HTML CLIPBOARD COPY (GMAIL / OUTLOOK / EXCEL READY)
// ============================================================================

export async function copyEcomSummaryForEmail(
  result: EcomProcessingResult
): Promise<void> {
  const { summary, salesOrders } = result;

  const html = `
<div style="font-family: Arial, sans-serif; font-size: 13px; color: #1e293b; max-width: 800px;">
  <div style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 16px; margin-bottom: 16px;">
    <h3 style="margin-top: 0; margin-bottom: 8px; color: #0f172a; font-size: 16px; font-weight: bold;">
      ECOM Inventory & Order Matching Report (Amante Logistics)
    </h3>
    <p style="margin: 0 0 12px 0; color: #64748b; font-size: 12px;">
      Generated on ${formatCurrentTimestamp()} | Powered by EFL 3PL Portal
    </p>

    <table style="width: 100%; border-collapse: collapse; margin-bottom: 12px; font-size: 12px;">
      <tr style="background-color: #f1f5f9; font-weight: bold;">
        <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: left;">Metric</th>
        <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">Count / %</th>
        <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: left;">Status</th>
      </tr>
      <tr>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1;">Total Sales Orders Processed</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold;">${summary.totalSalesOrders}</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; color: #475569;">Initial Input</td>
      </tr>
      <tr style="background-color: #f8fafc;">
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1;">Matched Sales Orders</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold; color: #166534;">${summary.matchedCount}</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; color: #166534; font-weight: bold;">${summary.matchPercentage.toFixed(2)}% Matched</td>
      </tr>
      <tr>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1;">Unmatched Sales Orders (Eliminated)</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold; color: #991b1b;">${summary.deletedCount}</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; color: #991b1b;">Not in CUSORDER</td>
      </tr>
      <tr style="background-color: #dcfce7;">
        <td style="padding: 6px 8px; border: 1px solid #86efac; font-weight: bold; color: #166534;">Sufficient Stock (Full Fulfillment)</td>
        <td style="padding: 6px 8px; border: 1px solid #86efac; text-align: right; font-weight: bold; color: #166534;">${summary.sufficientStockCount}</td>
        <td style="padding: 6px 8px; border: 1px solid #86efac; color: #166534; font-weight: bold;">Green (Allocated: 1)</td>
      </tr>
      <tr style="background-color: #f3e8ff;">
        <td style="padding: 6px 8px; border: 1px solid #d8b4fe; font-weight: bold; color: #6b21a8;">Partial Shortage (SKU Stock Exhausted)</td>
        <td style="padding: 6px 8px; border: 1px solid #d8b4fe; text-align: right; font-weight: bold; color: #6b21a8;">${summary.partialStockCount}</td>
        <td style="padding: 6px 8px; border: 1px solid #d8b4fe; color: #6b21a8; font-weight: bold;">Purple (Stock &lt; Orders)</td>
      </tr>
      <tr style="background-color: #fee2e2;">
        <td style="padding: 6px 8px; border: 1px solid #fca5a5; font-weight: bold; color: #991b1b;">Out of Stock (Zero Inventory)</td>
        <td style="padding: 6px 8px; border: 1px solid #fca5a5; text-align: right; font-weight: bold; color: #991b1b;">${summary.noStockCount}</td>
        <td style="padding: 6px 8px; border: 1px solid #fca5a5; color: #991b1b; font-weight: bold;">Red (Stock: 0)</td>
      </tr>
      <tr>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1;">Total Warehouse Stock (Matched SKUs)</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; text-align: right; font-weight: bold;">${summary.totalWarehouseStock}</td>
        <td style="padding: 6px 8px; border: 1px solid #cbd5e1; color: #475569;">Available in HJ Stock</td>
      </tr>
      <tr style="background-color: #fffbeb;">
        <td style="padding: 6px 8px; border: 1px solid #fde68a;">CUSORDER Orders Not in Sales Orders</td>
        <td style="padding: 6px 8px; border: 1px solid #fde68a; text-align: right; font-weight: bold; color: #b45309;">${summary.unmatchedCusOrdersCount}</td>
        <td style="padding: 6px 8px; border: 1px solid #fde68a; color: #b45309; font-weight: bold;">${summary.unmatchedCusOrdersCount > 0 ? 'Warning: Missing from Sales' : 'All matched'}</td>
      </tr>
    </table>

    ${
      summary.unmatchedCusOrdersCount > 0
        ? `<div style="background-color: #fef2f2; border: 1px solid #f87171; border-radius: 6px; padding: 10px; margin-top: 10px; font-size: 11px;">
            <strong style="color: #991b1b;">Warning: ${summary.unmatchedCusOrdersCount} Customer Orders not found in Sales Orders:</strong><br/>
            <span style="color: #7f1d1d; word-break: break-all;">${summary.unmatchedCusOrdersList.slice(0, 50).join(', ')}${summary.unmatchedCusOrdersList.length > 50 ? ' ...and more' : ''}</span>
          </div>`
        : ''
    }
  </div>

  <h4 style="margin-bottom: 8px; color: #0f172a; font-size: 14px;">Recent Matched Orders Sample (First 30 Rows)</h4>
  <table style="width: 100%; border-collapse: collapse; font-size: 11px;">
    <thead>
      <tr style="background-color: #00b0f0; color: #ffffff; text-align: left;">
        <th style="padding: 6px; border: 1px solid #94a3b8;">Order No</th>
        <th style="padding: 6px; border: 1px solid #94a3b8;">Extracted SKU</th>
        <th style="padding: 6px; border: 1px solid #94a3b8; text-align: center;">Allocated Qty</th>
        <th style="padding: 6px; border: 1px solid #94a3b8; text-align: center;">Stock Available</th>
        <th style="padding: 6px; border: 1px solid #94a3b8; text-align: center;">Status</th>
      </tr>
    </thead>
    <tbody>
      ${salesOrders
        .slice(0, 30)
        .map((row) => {
          const bg =
            row.status === 'sufficient'
              ? '#dcfce7'
              : row.status === 'partial'
              ? '#f3e8ff'
              : '#fee2e2';
          const txt =
            row.status === 'sufficient'
              ? '#166534'
              : row.status === 'partial'
              ? '#6b21a8'
              : '#991b1b';
          const badge =
            row.status === 'sufficient'
              ? 'Sufficient'
              : row.status === 'partial'
              ? 'Partial Shortage'
              : 'Out of Stock';
          return `
          <tr style="background-color: ${bg}; color: ${txt};">
            <td style="padding: 5px; border: 1px solid #cbd5e1; font-weight: bold;">${row.orderNo}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1;">${row.extractedSku}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1; text-align: center; font-weight: bold;">${row.inventoryQty}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1; text-align: center;">${row.availableInventory}</td>
            <td style="padding: 5px; border: 1px solid #cbd5e1; text-align: center; font-weight: bold;">${badge}</td>
          </tr>`;
        })
        .join('')}
    </tbody>
  </table>
</div>
`;

  const plainText = `=== ECOM INVENTORY & ORDER MATCHING REPORT (AMANTE) ===
Total Sales Orders: ${summary.totalSalesOrders}
Matched Orders: ${summary.matchedCount} (${summary.matchPercentage.toFixed(2)}%)
Deleted / Unmatched Sales Orders: ${summary.deletedCount}
Sufficient Stock (Green): ${summary.sufficientStockCount}
Partial Stock (Purple): ${summary.partialStockCount}
No Stock (Red): ${summary.noStockCount}
Total Warehouse Stock: ${summary.totalWarehouseStock}
Unmatched Customer Orders: ${summary.unmatchedCusOrdersCount}
${summary.unmatchedCusOrdersCount > 0 ? `Unmatched Orders: ${summary.unmatchedCusOrdersList.join(', ')}` : 'All Customer Orders matched!'}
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
