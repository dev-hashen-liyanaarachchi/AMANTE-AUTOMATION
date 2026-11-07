import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  OUTBOUND_DETAIL_HEADERS,
  OUTBOUND_MASTER_HEADERS,
  QR_PRINT_HEADERS,
  SUMMARY_HEADERS,
  MRP_HEADERS,
  colLetterToIndex,
} from './macroHeaders';

export interface PkInputRow {
  id: string;
  pkNo: string; // Col A (e.g., "PK1637-CP")
  qty: number | ''; // Col B
  orders: number | ''; // Col C
}

export interface ButtonSummaryGroup {
  loadId: string; // Col D (merged per group)
  sumOfQty: number; // Col G (merged per group)
  sumOfOrderCount: number; // Col H (merged per group)
  rows: {
    orderNo: string; // Col E
    pickQty: number; // Col F
    trackingNo: string; // Col I
  }[];
}

export interface FreeIssueStatusRow {
  orderNo: string; // Col J
  freeSku: string; // Col K
  qty: number; // Col L
  mrnNo: string; // Col M
}

export interface OutboundDetailRow {
  values: (string | number | null)[]; // Cols A..AM (39 cols)
  isFreeIssue: boolean; // RGB(255, 192, 0)
}

export interface QrPrintRow {
  values: (string | number)[]; // Cols A..K (11 cols)
  isFreeIssue: boolean; // RGB(255, 204, 204)
}

export interface SummarySheetRow {
  values: (string | number)[]; // Cols A..L (12 cols)
  status: 'OK' | 'ISSU';
  highlightType: 'none' | 'no_stock' | 'partial_stock'; // RGB(255,204,204) or RGB(230,200,250)
}

export interface WorkbookState {
  awb: string[][];
  customerOrder: string[][];
  freeIssue: string[][];
  inventory: string[][];
  mrn: string[][];
  outboundMaster: (string | number | null)[][];
  outboundDetail: OutboundDetailRow[];
  summary: SummarySheetRow[];
  qrPrint: QrPrintRow[];
  mrp: string[][];
  pkInputs: PkInputRow[];
  grandTotalQty: number | '';
  grandTotalOrders: number | '';
  buttonSummaryGroups: ButtonSummaryGroup[];
  freeIssueStatusTable: FreeIssueStatusRow[];
}

export function cleanSKU(val: unknown): string {
  if (val === null || val === undefined) return '';
  let s = String(val).trim();
  s = s.replace(/\u00A0/g, '').replace(/\s+/g, '');
  if (s.endsWith('.0')) {
    s = s.slice(0, -2);
  }
  s = s.toLowerCase();
  if (s === '' || s === 'na' || s === 'n/a' || s === 'null' || s === 'nil' || s === 'none') {
    return '';
  }
  return s;
}

// Builds a normalized style+color+size key for secondary fuzzy matching if GTIN is corrupted
export function makeItemKey(style: unknown, color: unknown, size: unknown): string {
  const cStyle = cleanSKU(style);
  const cColor = cleanSKU(color);
  const cSize = cleanSKU(size);
  if (!cStyle && !cColor && !cSize) return '';
  return `${cStyle}|${cColor}|${cSize}`;
}

export function formatTimestamp(date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(
    date.getHours()
  )}-${pad(date.getMinutes())}-${pad(date.getSeconds())}`;
}

// ============================================================================
// 1. LoadExcelData() Port - Consolidates multiple Excel/CSV files per folder
// ============================================================================
export async function parseExcelOrCsvFile(file: File): Promise<string[][]> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', raw: true });
  const firstSheetName = wb.SheetNames[0];
  if (!firstSheetName) return [];
  const ws = wb.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json<any[]>(ws, {
    header: 1,
    raw: true,
    defval: '',
  });
  return rows.map((r) =>
    Array.isArray(r)
      ? r.map((c) => (typeof c === 'number' ? Math.trunc(c) === c ? String(c) : String(c) : String(c ?? '')))
      : []
  );
}

export async function consolidateCategoryFiles(
  files: File[],
  isInventorySheet: boolean
): Promise<string[][]> {
  const validFiles = files.filter((f) => {
    if (f.name.startsWith('~$')) return false;
    const ext = f.name.split('.').pop()?.toLowerCase() || '';
    return ['csv', 'xlsx', 'xls', 'xlsb', 'xlsm'].includes(ext);
  });

  const consolidated: string[][] = [];
  let isFirstFile = true;

  for (const file of validFiles) {
    const rows = await parseExcelOrCsvFile(file);
    // Remove trailing completely empty rows
    while (rows.length > 0 && rows[rows.length - 1].every((c) => String(c).trim() === '')) {
      rows.pop();
    }
    if (rows.length === 0) continue;

    // 3.5 Handle HTML Title row for the "Inventory" sheet:
    // Inventory sheet has HTML Title in Row 1, and headers in Row 2.
    // Wait: if the uploaded Inventory file already has headers in Row 1 (e.g. starts with Location/SKU instead of HTML title),
    // we check whether Row 1 looks like an HTML title or has < 3 populated cells while Row 2 has many headers.
    let startRowIdx = 0;
    if (isInventorySheet) {
      const row0Populated = rows[0]?.filter((c) => c.trim() !== '').length || 0;
      const row1Populated = rows[1]?.filter((c) => c.trim() !== '').length || 0;
      const hasTitleRow = row0Populated <= 3 && row1Populated > 3;

      if (isFirstFile) {
        startRowIdx = hasTitleRow ? 1 : 0; // Copy headers + data (skips HTML Title if present)
        isFirstFile = false;
      } else {
        startRowIdx = hasTitleRow ? 2 : 1; // Copy data only
      }
    } else {
      if (isFirstFile) {
        startRowIdx = 0; // Copy headers + data
        isFirstFile = false;
      } else {
        startRowIdx = 1; // Copy data only
      }
    }

    for (let r = startRowIdx; r < rows.length; r++) {
      consolidated.push(rows[r]);
    }
  }

  return consolidated;
}

// ============================================================================
// 2. CreatePick() Port - Exact 1:1 VBA Macro Logic
// ============================================================================
export function executeCreatePick(state: WorkbookState): WorkbookState {
  // Deep copy input sheets so we can format Customer Order & filter Inventory just like VBA
  const custOrder = state.customerOrder.map((r) => [...r]);
  const rawInv = state.inventory.map((r) => [...r]);
  const freeIssue = state.freeIssue.map((r) => [...r]);

  // 1. PROCESS CUSTOMER ORDER SHEET (Format EAN columns N [13] and P [15])
  for (let r = 1; r < custOrder.length; r++) {
    if (custOrder[r][13]) {
      custOrder[r][13] = String(custOrder[r][13]).trim().replace(/\.0$/, '');
    }
    if (custOrder[r][15]) {
      custOrder[r][15] = String(custOrder[r][15]).trim().replace(/\.0$/, '');
    }
  }

  // 2. PROCESS INVENTORY SHEET (Remove "AMANTE-" in Col F [5] & Filter/Keep Pick ID Col BG [58] = "0" or "")
  const filteredInv: string[][] = [];
  if (rawInv.length > 0) {
    filteredInv.push([...rawInv[0]]); // Keep header
    for (let r = 1; r < rawInv.length; r++) {
      const row = [...rawInv[r]];
      if (row[5] !== undefined) {
        row[5] = String(row[5]).replace(/AMANTE-/gi, '').trim().replace(/\.0$/, '');
      }
      const bgVal = String(row[58] ?? '').trim();
      if (bgVal === '0' || bgVal === '') {
        filteredInv.push(row);
      }
    }
  }

  // 3 & 4. BUILD DICTIONARIES FROM ARRAYS (Case-insensitive CompareMode = 1)
  // freeDict: order -> Array<{ SKU, Qty }>
  const freeDict = new Map<string, { fOrderOrig: string; items: { SKU: string; Qty: number }[] }>();
  for (let r = 1; r < freeIssue.length; r++) {
    const fOrder = String(freeIssue[r][0] ?? '').trim();
    const fSku = String(freeIssue[r][1] ?? '').trim();
    const fQty = Number(freeIssue[r][3] ?? 0) || 0;
    if (fOrder !== '' && fSku !== '') {
      const key = fOrder.toLowerCase();
      if (!freeDict.has(key)) {
        freeDict.set(key, { fOrderOrig: fOrder, items: [{ SKU: fSku, Qty: fQty }] });
      } else {
        freeDict.get(key)!.items.push({ SKU: fSku, Qty: fQty });
      }
    }
  }

  // invColorDict: colorKey (Col T [19]) -> details
  interface InvItemDetails {
    GTIN: string;
    Color: string;
    Size: string;
    Style: string;
    Supplier: string;
    Plant: string;
    Location: string;
  }
  const invColorDict = new Map<string, InvItemDetails>();
  const invDict = new Map<string, InvItemDetails>();
  const inventoryQty = new Map<string, number>();
  const inventoryLoc = new Map<string, string>();

  for (let r = 1; r < filteredInv.length; r++) {
    const row = filteredInv[r];
    const loc = String(row[4] ?? '').trim();       // Column E (5)
    const gtin = String(row[5] ?? '').trim();      // Column F (6)
    const qty = Number(row[8] ?? 0) || 0;          // Column I (9)
    const colorKey = String(row[19] ?? '').trim(); // Column T (20)
    const size = String(row[20] ?? '').trim();     // Column U (21)
    const style = String(row[21] ?? '').trim();    // Column V (22)
    const supplier = String(row[22] ?? '').trim(); // Column W (23)
    const plant = String(row[23] ?? '').trim();    // Column X (24)

    if (colorKey !== '') {
      const cKey = colorKey.toLowerCase();
      if (!invColorDict.has(cKey)) {
        invColorDict.set(cKey, {
          GTIN: gtin,
          Color: colorKey,
          Size: size,
          Style: style,
          Supplier: supplier,
          Plant: plant,
          Location: loc,
        });
      }
    }

    if (gtin !== '') {
      const gKey = gtin.toLowerCase();
      if (!invDict.has(gKey)) {
        invDict.set(gKey, {
          GTIN: gtin,
          Color: colorKey,
          Size: size,
          Style: style,
          Supplier: supplier,
          Plant: plant,
          Location: loc,
        });
      }
      if (!inventoryQty.has(gKey)) {
        inventoryQty.set(gKey, qty);
        inventoryLoc.set(gKey, loc);
      } else {
        inventoryQty.set(gKey, (inventoryQty.get(gKey) || 0) + qty);
      }
    }
  }

  // Build tempButtonDict from pkInputs
  const tempButtonDict = new Map<string, string>(); // lower(prefix) -> pkNo
  for (const row of state.pkInputs) {
    const pkNo = String(row.pkNo ?? '').trim();
    if (pkNo !== '' && pkNo.toLowerCase() !== 'total') {
      const hypPos = pkNo.indexOf('-');
      const prefix = hypPos > -1 ? pkNo.slice(0, hypPos).trim() : pkNo;
      if (prefix !== '') {
        tempButtonDict.set(prefix.toLowerCase(), pkNo);
      }
    }
  }

  // Build orderGroups, orderSeq, orderPrefixMap, uniqueOrders from Customer Order
  const orderSeq: string[] = [];
  const orderGroups = new Map<
    string,
    { orderOrig: string; items: { GTIN: string; Qty: number; Picklist: string }[] }
  >();
  const orderPrefixMap = new Map<string, string>(); // lower(orderCode) -> picklistCode
  const uniqueOrders = new Map<string, { orderOrig: string; picklistCode: string }>();

  for (let r = 1; r < custOrder.length; r++) {
    const row = custOrder[r];
    const picklistCode = String(row[0] ?? '').trim(); // Column A (1)
    const gtin = String(row[13] ?? '').trim();        // Column N (14)
    const qty = Number(row[14] ?? 0) || 0;            // Column O (15)
    const oNum = String(row[17] ?? '').trim();        // Column R (18)

    if (oNum !== '') {
      const oKey = oNum.toLowerCase();
      if (!orderGroups.has(oKey)) {
        orderGroups.set(oKey, {
          orderOrig: oNum,
          items: [{ GTIN: gtin, Qty: qty, Picklist: picklistCode }],
        });
        orderSeq.push(oKey);
      } else {
        orderGroups.get(oKey)!.items.push({ GTIN: gtin, Qty: qty, Picklist: picklistCode });
      }

      if (picklistCode !== '' && !orderPrefixMap.has(oKey)) {
        orderPrefixMap.set(oKey, picklistCode);
      }
      if (!uniqueOrders.has(oKey)) {
        uniqueOrders.set(oKey, { orderOrig: oNum, picklistCode });
      }
    }
  }

  // Add Free Issue mappings to orderPrefixMap
  for (let r = 1; r < freeIssue.length; r++) {
    const fOrd = String(freeIssue[r][0] ?? '').trim();  // Column A (1)
    const fPick = String(freeIssue[r][2] ?? '').trim(); // Column C (3)
    if (fOrd !== '' && fPick !== '') {
      const fKey = fOrd.toLowerCase();
      if (!orderPrefixMap.has(fKey)) {
        orderPrefixMap.set(fKey, fPick);
      }
    }
  }

  // 5 & 6. PROCESS DATA AND BUILD OUTPUT SHEETS
  const outboundDetail: OutboundDetailRow[] = [];
  const qrPrint: QrPrintRow[] = [];
  const writtenOrders = new Set<string>();

  const makeOutboundDetailRow = (
    orderNum: string,
    lineNo: number,
    gtinStr: string,
    qtyVal: number,
    details: {
      Color: string;
      Size: string;
      Style: string;
      Supplier: string;
      Plant: string;
    },
    isFreeIssue: boolean
  ): OutboundDetailRow => {
    const vals: (string | number | null)[] = new Array(39).fill(null);
    vals[4] = 'NEW';               // E
    vals[5] = 'NUGE';              // F
    vals[6] = 'AMANTE';            // G
    vals[8] = orderNum;            // I
    vals[9] = lineNo;              // J
    vals[11] = String(gtinStr);    // L
    vals[15] = qtyVal;             // P
    vals[23] = 'EA';               // X
    vals[27] = details.Color;      // AB
    vals[28] = details.Size;       // AC
    vals[29] = details.Style;      // AD
    vals[30] = details.Supplier;   // AE
    vals[31] = details.Plant;      // AF
    vals[32] = details.Color;      // AG
    vals[33] = 1;                  // AH
    vals[34] = 'NA';               // AI
    vals[35] = 'NA';               // AJ
    vals[36] = 'NA';               // AK
    vals[37] = 'NA';               // AL
    return { values: vals, isFreeIssue };
  };

  for (const ordKey of orderSeq) {
    const grp = orderGroups.get(ordKey)!;
    const orderNum = grp.orderOrig;
    const normalItems = grp.items;

    let belongsToActivePick = false;
    if (normalItems.length > 0) {
      const firstPickCode = normalItems[0].Picklist.toLowerCase();
      if (tempButtonDict.has(firstPickCode)) {
        belongsToActivePick = true;
      }
    }

    if (belongsToActivePick) {
      writtenOrders.add(ordKey);
      let lineNo = 1;

      for (const normItem of normalItems) {
        const gtinStr = normItem.GTIN;
        const qtyVal = normItem.Qty;
        const pickCode = normItem.Picklist.toLowerCase();
        const orderLoadId = tempButtonDict.get(pickCode) || normItem.Picklist;

        const details = invDict.get(gtinStr.toLowerCase()) || {
          GTIN: gtinStr,
          Color: 'NA',
          Size: 'NA',
          Style: 'NA',
          Supplier: 'NA',
          Plant: 'NA',
          Location: 'NA',
        };

        outboundDetail.push(
          makeOutboundDetailRow(orderNum, lineNo, gtinStr, qtyVal, details, false)
        );

        qrPrint.push({
          values: [
            orderLoadId,
            orderNum,
            gtinStr,
            details.Color,
            details.Size,
            details.Style,
            qtyVal,
            '',
            '',
            'OK',
            details.Location,
          ],
          isFreeIssue: false,
        });

        lineNo++;
      }

      // Process Free Issues for this order
      if (freeDict.has(ordKey)) {
        const fColl = freeDict.get(ordKey)!.items;
        for (const fItm of fColl) {
          const fSkuVal = fItm.SKU;
          const fQtyVal = fItm.Qty;
          const fInvDetails = invColorDict.get(fSkuVal.toLowerCase());
          const freeDetails = fInvDetails
            ? {
                GTIN: fInvDetails.GTIN,
                Color: fInvDetails.Color,
                Size: fInvDetails.Size,
                Style: fInvDetails.Style,
                Supplier: fInvDetails.Supplier,
                Plant: fInvDetails.Plant,
                Location: fInvDetails.Location,
              }
            : {
                GTIN: fSkuVal,
                Color: fSkuVal,
                Size: 'N/A',
                Style: 'N/A',
                Supplier: 'NA',
                Plant: 'NA',
                Location: 'NA',
              };

          const pickCode = (orderPrefixMap.get(ordKey) || '').toLowerCase();
          const orderLoadId = tempButtonDict.get(pickCode) || '';

          outboundDetail.push(
            makeOutboundDetailRow(orderNum, lineNo, freeDetails.GTIN, fQtyVal, freeDetails, true)
          );

          qrPrint.push({
            values: [
              orderLoadId,
              orderNum,
              fSkuVal,
              freeDetails.Color,
              freeDetails.Size,
              freeDetails.Style,
              0,
              fQtyVal,
              '',
              'OK',
              freeDetails.Location,
            ],
            isFreeIssue: true,
          });

          lineNo++;
        }
      }
    }
  }

  // Process Free-only orders not in Customer Order
  for (const [ordKey, fData] of freeDict.entries()) {
    if (!writtenOrders.has(ordKey)) {
      const orderNum = fData.fOrderOrig;
      const pickCode = (orderPrefixMap.get(ordKey) || '').toLowerCase();
      if (tempButtonDict.has(pickCode)) {
        let lineNo = 1;
        const orderLoadId = tempButtonDict.get(pickCode) || '';
        for (const fItm of fData.items) {
          const fSkuVal = fItm.SKU;
          const fQtyVal = fItm.Qty;
          const fInvDetails = invColorDict.get(fSkuVal.toLowerCase());
          const freeDetails = fInvDetails
            ? {
                GTIN: fInvDetails.GTIN,
                Color: fInvDetails.Color,
                Size: fInvDetails.Size,
                Style: fInvDetails.Style,
                Supplier: fInvDetails.Supplier,
                Plant: fInvDetails.Plant,
                Location: fInvDetails.Location,
              }
            : {
                GTIN: fSkuVal,
                Color: fSkuVal,
                Size: 'N/A',
                Style: 'N/A',
                Supplier: 'NA',
                Plant: 'NA',
                Location: 'NA',
              };

          outboundDetail.push(
            makeOutboundDetailRow(orderNum, lineNo, freeDetails.GTIN, fQtyVal, freeDetails, true)
          );

          qrPrint.push({
            values: [
              orderLoadId,
              orderNum,
              fSkuVal,
              freeDetails.Color,
              freeDetails.Size,
              freeDetails.Style,
              0,
              fQtyVal,
              '',
              'OK',
              freeDetails.Location,
            ],
            isFreeIssue: true,
          });

          lineNo++;
        }
      }
    }
  }

  // 7. GENERATE OUTBOUND MASTER SHEET
  const outboundMaster: (string | number | null)[][] = [];
  for (const [, uOrd] of uniqueOrders.entries()) {
    const orderCode = uOrd.orderOrig;
    const picklistCode = uOrd.picklistCode.toLowerCase();
    if (tempButtonDict.has(picklistCode)) {
      const loadId = tempButtonDict.get(picklistCode)!;
      const mRow: (string | number | null)[] = new Array(OUTBOUND_MASTER_HEADERS.length).fill(null);
      mRow[colLetterToIndex('D')] = 'NEW';
      mRow[colLetterToIndex('E')] = 'NUGE';
      mRow[colLetterToIndex('F')] = 'AMANTE';
      mRow[colLetterToIndex('H')] = orderCode;
      mRow[colLetterToIndex('I')] = orderCode;
      mRow[colLetterToIndex('J')] = 'Sales Orders';
      mRow[colLetterToIndex('L')] = orderCode;
      mRow[colLetterToIndex('N')] = loadId;
      mRow[colLetterToIndex('AD')] = 'N';
      mRow[colLetterToIndex('CC')] = 'N';
      mRow[colLetterToIndex('CL')] = 'N';
      mRow[colLetterToIndex('CM')] = 'N';
      mRow[colLetterToIndex('CN')] = 'N';
      mRow[colLetterToIndex('CO')] = 'N';
      mRow[colLetterToIndex('CP')] = 'N';
      mRow[colLetterToIndex('CQ')] = 'N';
      mRow[colLetterToIndex('CR')] = 'N';
      mRow[colLetterToIndex('CT')] = 'N';
      outboundMaster.push(mRow);
    }
  }

  // 8. GENERATE SUMMARY SHEET (With Inventory Allocation Highlighting)
  const summary: SummarySheetRow[] = [];
  const allocatedQty = new Map<string, number>();

  for (const detRow of outboundDetail) {
    const oCode = String(detRow.values[8] ?? '').trim();    // Col I
    const itemNum = String(detRow.values[11] ?? '').trim(); // Col L
    const pQty = Number(detRow.values[15] ?? 0) || 0;       // Col P
    const itmColor = String(detRow.values[27] ?? '').trim();// Col AB
    const itmSize = String(detRow.values[28] ?? '').trim(); // Col AC
    const itmStyle = String(detRow.values[29] ?? '').trim();// Col AD

    if (oCode !== '' && itemNum !== '') {
      const itemKey = itemNum.toLowerCase();
      const totalStock = inventoryQty.get(itemKey) ?? 0;
      const locID = inventoryLoc.get(itemKey) ?? '';
      const consumed = allocatedQty.get(itemKey) ?? 0;
      const remaining = totalStock - consumed;

      let finalStatus: 'OK' | 'ISSU' = 'OK';
      let highlightType: 'none' | 'no_stock' | 'partial_stock' = 'none';
      let allocateThis = true;

      if (totalStock < pQty) {
        finalStatus = 'ISSU';
        highlightType = 'no_stock'; // RGB(255, 204, 204)
        allocateThis = false;
      } else if (remaining < pQty) {
        finalStatus = 'ISSU';
        highlightType = 'partial_stock'; // RGB(230, 200, 250)
        allocateThis = false;
      }

      if (allocateThis) {
        allocatedQty.set(itemKey, consumed + pQty);
      }

      const prefixCode = orderPrefixMap.get(oCode.toLowerCase()) || '';
      const finalLoadId = tempButtonDict.get(prefixCode.toLowerCase()) || prefixCode;
      const variance = totalStock - pQty;

      summary.push({
        values: [
          oCode,
          itemNum,
          itmColor,
          itmSize,
          itmStyle,
          pQty,
          totalStock,
          variance,
          finalStatus,
          locID,
          finalLoadId,
          '',
        ],
        status: finalStatus,
        highlightType,
      });
    }
  }

  // 9. POPULATE SUMMARY TABLES ON BUTTON SHEET
  const updatedPkInputs: PkInputRow[] = state.pkInputs.map((r) => ({ ...r }));
  const grandOrders = new Set<string>();
  let grandQty = 0;
  const buttonSummaryGroups: ButtonSummaryGroup[] = [];

  for (const btnRow of updatedPkInputs) {
    const pkNoBtn = String(btnRow.pkNo ?? '').trim();
    if (pkNoBtn === '' || pkNoBtn.toLowerCase() === 'total') continue;

    const hypPos = pkNoBtn.indexOf('-');
    const pkPrefix = (hypPos > -1 ? pkNoBtn.slice(0, hypPos).trim() : pkNoBtn).toLowerCase();

    const pkUniqueOrders = new Set<string>();
    const orderQuantities = new Map<string, { orderOrig: string; qty: number }>();
    let pkQty = 0;

    for (const detRow of outboundDetail) {
      const detOrder = String(detRow.values[8] ?? '').trim(); // Col I
      if (detOrder !== '') {
        const detPrefix = (orderPrefixMap.get(detOrder.toLowerCase()) || '').toLowerCase();
        if (detPrefix === pkPrefix) {
          const detQty = Number(detRow.values[15] ?? 0) || 0; // Col P
          pkQty += detQty;
          const ordLower = detOrder.toLowerCase();
          pkUniqueOrders.add(ordLower);
          grandOrders.add(ordLower);

          if (!orderQuantities.has(ordLower)) {
            orderQuantities.set(ordLower, { orderOrig: detOrder, qty: detQty });
          } else {
            orderQuantities.get(ordLower)!.qty += detQty;
          }
        }
      }
    }

    btnRow.qty = pkQty;
    btnRow.orders = pkUniqueOrders.size;
    grandQty += pkQty;

    if (orderQuantities.size > 0) {
      buttonSummaryGroups.push({
        loadId: pkNoBtn,
        sumOfQty: pkQty,
        sumOfOrderCount: pkUniqueOrders.size,
        rows: Array.from(orderQuantities.values()).map((o) => ({
          orderNo: o.orderOrig,
          pickQty: o.qty,
          trackingNo: '',
        })),
      });
    }
  }

  // 10. POPULATE FREE ISSUE STATUS TABLE ON BUTTON SHEET
  const freeIssueStatusTable: FreeIssueStatusRow[] = [];
  for (let r = 1; r < freeIssue.length; r++) {
    const freeOrd = String(freeIssue[r][0] ?? '').trim();
    const freeSkuVal = String(freeIssue[r][1] ?? '').trim();
    const freeQtyVal = Number(freeIssue[r][3] ?? 0) || 0;
    const freeMrn = String(freeIssue[r][4] ?? '').trim();

    const freePickCode = (orderPrefixMap.get(freeOrd.toLowerCase()) || '').toLowerCase();
    if (freeOrd !== '' && tempButtonDict.has(freePickCode)) {
      freeIssueStatusTable.push({
        orderNo: freeOrd,
        freeSku: freeSkuVal,
        qty: freeQtyVal,
        mrnNo: freeMrn,
      });
    }
  }

  return {
    ...state,
    customerOrder: custOrder,
    inventory: filteredInv,
    outboundMaster,
    outboundDetail,
    summary,
    qrPrint,
    pkInputs: updatedPkInputs,
    grandTotalQty: grandQty,
    grandTotalOrders: grandOrders.size,
    buttonSummaryGroups,
    freeIssueStatusTable,
  };
}

// ============================================================================
// 3. UpdateTrackingCP() & UpdateTrackingDZ() Port
// ============================================================================
export function executeUpdateTracking(state: WorkbookState, mode: 'CP' | 'DZ'): {
  nextState: WorkbookState;
  updatedCount: number;
} {
  const awbDict = new Map<string, string>();
  const refColIdx = mode === 'CP' ? 1 : 14; // Col B (1) for CP, Col O (14) for DZ
  const trackColIdx = mode === 'CP' ? 0 : 59; // Col A (0) for CP, Col BH (59) for DZ

  for (let r = 1; r < state.awb.length; r++) {
    const row = state.awb[r];
    const ref = String(row[refColIdx] ?? '').trim();
    const track = String(row[trackColIdx] ?? '').trim();
    if (ref !== '' && track !== '') {
      const key = ref.toLowerCase();
      if (!awbDict.has(key)) {
        awbDict.set(key, track);
      }
    }
  }

  let updatedCount = 0;

  const matchesMode = (ordNum: string) => {
    const isSL = ordNum.toUpperCase().startsWith('SL');
    return mode === 'CP' ? isSL : !isSL;
  };

  // Update QR Print Column I (index 8: TrackingCode)
  const nextQrPrint = state.qrPrint.map((qr) => {
    const ordNum = String(qr.values[1] ?? '').trim(); // Col B
    if (ordNum !== '' && matchesMode(ordNum)) {
      const track = awbDict.get(ordNum.toLowerCase());
      if (track) {
        const nextVals = [...qr.values];
        nextVals[8] = track;
        updatedCount++;
        return { ...qr, values: nextVals };
      }
    }
    return qr;
  });

  // Update BUTTON sheet summary table Column I (trackingNo)
  const nextGroups = state.buttonSummaryGroups.map((grp) => ({
    ...grp,
    rows: grp.rows.map((r) => {
      const btnOrd = r.orderNo.trim();
      if (btnOrd !== '' && matchesMode(btnOrd)) {
        const track = awbDict.get(btnOrd.toLowerCase());
        if (track) {
          return { ...r, trackingNo: track };
        }
      }
      return r;
    }),
  }));

  return {
    nextState: {
      ...state,
      qrPrint: nextQrPrint,
      buttonSummaryGroups: nextGroups,
    },
    updatedCount,
  };
}

// ============================================================================
// 4. ExportPickSheets() Port - Uses ExcelJS to preserve colors, borders & formats
// ============================================================================
async function downloadWorkbook(wb: ExcelJS.Workbook, filename: string) {
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF000000' } },
  left: { style: 'thin', color: { argb: 'FF000000' } },
  bottom: { style: 'thin', color: { argb: 'FF000000' } },
  right: { style: 'thin', color: { argb: 'FF000000' } },
};

export async function buildPickAndQrWorkbooks(state: WorkbookState): Promise<{
  wbPick: ExcelJS.Workbook;
  file1Name: string;
  wbQr: ExcelJS.Workbook;
  file2Name: string;
  pkId: string;
}> {
  const pkId =
    state.summary.length > 0 && String(state.summary[0].values[10] ?? '').trim() !== ''
      ? String(state.summary[0].values[10]).trim()
      : 'UNKNOWN';

  const timestamp = formatTimestamp();

  // 1. Workbook 1: OutBound MASTER, OutBound Detail, Summary
  const wbPick = new ExcelJS.Workbook();

  // Sheet 1: OutBound MASTER
  const wsMast = wbPick.addWorksheet('OutBound MASTER');
  wsMast.addRow(OUTBOUND_MASTER_HEADERS);
  wsMast.getRow(1).font = { bold: true };
  for (const mRow of state.outboundMaster) {
    const cleanRow = mRow.map((v) => (v === '' || v === undefined ? null : v));
    wsMast.addRow(cleanRow);
  }

  // Sheet 2: OutBound Detail
  const wsOut = wbPick.addWorksheet('OutBound Detail');
  wsOut.addRow(OUTBOUND_DETAIL_HEADERS);
  wsOut.getRow(1).font = { bold: true };
  state.outboundDetail.forEach((dRow) => {
    const cleanVals = dRow.values.map((v) => (v === '' || v === undefined ? null : v));
    const added = wsOut.addRow(cleanVals);
    if (dRow.isFreeIssue) {
      for (let c = 1; c <= 39; c++) {
        added.getCell(c).fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFC000' }, // RGB(255, 192, 0)
        };
      }
    }
  });

  // Sheet 3: Summary
  const wsSum = wbPick.addWorksheet('Summary');
  const sumHeaderRow = wsSum.addRow(SUMMARY_HEADERS);
  for (let c = 1; c <= 12; c++) {
    const cell = sumHeaderRow.getCell(c);
    cell.font = { bold: true };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFDCE6F1' }, // RGB(220, 230, 241)
    };
    cell.border = THIN_BORDER;
  }

  state.summary.forEach((sRow, idx) => {
    const excelRowIdx = idx + 2;
    const rowVals = [...sRow.values];
    const added = wsSum.addRow(rowVals);
    // Formula =G{r}-F{r} in Column H (8)
    added.getCell(8).value = {
      formula: `G${excelRowIdx}-F${excelRowIdx}`,
      result: Number(sRow.values[6] ?? 0) - Number(sRow.values[5] ?? 0),
    };

    for (let c = 1; c <= 12; c++) {
      const cell = added.getCell(c);
      cell.border = THIN_BORDER;
      if (sRow.highlightType === 'no_stock') {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFCCCC' }, // RGB(255, 204, 204)
        };
      } else if (sRow.highlightType === 'partial_stock') {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFE6C8FA' }, // RGB(230, 200, 250)
        };
      }
    }

    // Status font color in Column I (9)
    added.getCell(9).font = {
      bold: true,
      color: { argb: sRow.status === 'OK' ? 'FF008000' : 'FFFF0000' },
    };
  });

  wsSum.columns.forEach((col) => {
    col.width = 18;
  });

  const file1Name = `${pkId} AMANTE ECOM PICK ${timestamp}.xlsx`;
  await downloadWorkbook(wbPick, file1Name);

  // 2. Workbook 2: QR Print
  const wbQr = new ExcelJS.Workbook();
  const wsQr = wbQr.addWorksheet('QR Print');
  const qrHeaderRow = wsQr.addRow(QR_PRINT_HEADERS);
  for (let c = 1; c <= 11; c++) {
    const cell = qrHeaderRow.getCell(c);
    cell.font = { bold: true };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFDCE6F1' }, // RGB(220, 230, 241)
    };
    cell.border = THIN_BORDER;
  }

  state.qrPrint.forEach((qRow) => {
    const added = wsQr.addRow(qRow.values);
    for (let c = 1; c <= 11; c++) {
      const cell = added.getCell(c);
      cell.border = THIN_BORDER;
      if (qRow.isFreeIssue) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFCCCC' }, // RGB(255, 204, 204)
        };
      }
    }
  });

  wsQr.columns.forEach((col) => {
    col.width = 20;
  });

  const file2Name = `AMANTE QR PRINT ${pkId} ${timestamp}.xlsx`;
  return { wbPick, file1Name, wbQr, file2Name, pkId };
}

export async function executeExportPickSheets(state: WorkbookState): Promise<string[]> {
  const { wbPick, file1Name, wbQr, file2Name } = await buildPickAndQrWorkbooks(state);
  await downloadWorkbook(wbPick, file1Name);
  await downloadWorkbook(wbQr, file2Name);
  return [file1Name, file2Name];
}

// ============================================================================
// 5. ProcessAndExportMRP() Port - Allocates Pick IDs in MRP & Exports per PK ID
// ============================================================================
export async function buildAllocatedMrpWorkbooks(
  state: WorkbookState
): Promise<Array<{ wb: ExcelJS.Workbook; fileName: string; pkId: string }>> {
  if (!state.mrp || state.mrp.length <= 1 || !state.summary || state.summary.length === 0) {
    return [];
  }

  // Clone MRP rows and clear Column N (index 13: PICK ID) completely just like VBA
  const mrpData = state.mrp.map((row, idx) => {
    const cloned = [...row];
    while (cloned.length < 14) cloned.push('');
    if (idx >= 1) cloned[13] = '';
    else cloned[13] = 'PICK ID';
    return cloned;
  });

  const mrpGtinMap = new Map<string, number[]>();
  const mrpItemMap = new Map<string, number[]>();

  for (let rMrp = 1; rMrp < mrpData.length; rMrp++) {
    const cleanGtin = cleanSKU(mrpData[rMrp][1]);
    if (cleanGtin !== '') {
      if (!mrpGtinMap.has(cleanGtin)) {
        mrpGtinMap.set(cleanGtin, [rMrp]);
      } else {
        mrpGtinMap.get(cleanGtin)!.push(rMrp);
      }
    }

    const itemKey = makeItemKey(
      mrpData[rMrp][3],
      mrpData[rMrp][5],
      mrpData[rMrp][6]
    );
    if (itemKey !== '') {
      if (!mrpItemMap.has(itemKey)) {
        mrpItemMap.set(itemKey, [rMrp]);
      } else {
        mrpItemMap.get(itemKey)!.push(rMrp);
      }
    }
  }

  const uniquePks = new Set<string>();
  for (const sRow of state.summary) {
    const statusVal = String(sRow.values[8] ?? '').trim();
    const pickIdVal = String(sRow.values[10] ?? '').trim();
    if (pickIdVal !== '' && statusVal.toLowerCase() === 'ok') {
      uniquePks.add(pickIdVal);
    }
  }

  if (uniquePks.size === 0) {
    return [];
  }

  for (const sRow of state.summary) {
    const statusVal = String(sRow.values[8] ?? '').trim();
    const pickIdVal = String(sRow.values[10] ?? '').trim();
    const gtinVal = String(sRow.values[1] ?? '').trim();
    const pQty = Number(sRow.values[5] ?? 0) || 0;
    const itmColor = sRow.values[2];
    const itmSize = sRow.values[3];
    const itmStyle = sRow.values[4];

    const cleanGtin = cleanSKU(gtinVal);
    const itemKey = makeItemKey(itmStyle, itmColor, itmSize);

    if (pickIdVal !== '' && pQty > 0 && statusVal.toLowerCase() === 'ok') {
      if (uniquePks.has(pickIdVal)) {
        let rColl = cleanGtin ? mrpGtinMap.get(cleanGtin) : undefined;
        if (!rColl && itemKey) {
          rColl = mrpItemMap.get(itemKey);
        }

        if (rColl) {
          let allocatedCount = 0;
          for (const rMrp of rColl) {
            if (String(mrpData[rMrp][13] ?? '').trim() === '') {
              mrpData[rMrp][13] = pickIdVal;
              allocatedCount++;
              if (allocatedCount >= pQty) break;
            }
          }
        }
      }
    }
  }

  const timestamp = formatTimestamp();
  const workbooks: Array<{ wb: ExcelJS.Workbook; fileName: string; pkId: string }> = [];

  for (const activePk of uniquePks) {
    const matchingRows = mrpData.slice(1).filter((r) => String(r[13] ?? '').trim() === activePk);
    if (matchingRows.length > 0) {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      const headerRow = ws.addRow([...mrpData[0].slice(0, 13), 'PICK ID']);
      for (let c = 1; c <= 14; c++) {
        const cell = headerRow.getCell(c);
        cell.font = { bold: true };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFDCE6F1' },
        };
        cell.border = THIN_BORDER;
      }

      for (const mRow of matchingRows) {
        const added = ws.addRow([...mRow.slice(0, 13), activePk]);
        for (let c = 1; c <= 14; c++) {
          added.getCell(c).border = THIN_BORDER;
        }
      }

      ws.columns.forEach((col) => {
        col.width = 18;
      });

      const fileName = `${activePk} MRP ${timestamp}.xlsx`;
      workbooks.push({ wb, fileName, pkId: activePk });
    }
  }

  return workbooks;
}

export async function executeProcessAndExportMRP(state: WorkbookState): Promise<{
  updatedMrp: string[][];
  exportedFiles: string[];
  allocatedRowsCount: number;
}> {
  if (state.summary.length === 0) {
    throw new Error('Summary sheet is empty! Please run PICK CREATE first.');
  }
  if (state.mrp.length <= 1) {
    throw new Error(
      'MRP Master sheet in Database is empty! Please upload your MRP Excel sheet to the Database first.'
    );
  }

  // Clone MRP rows and clear Column N (index 13: PICK ID) completely just like VBA
  const mrpData = state.mrp.map((row, idx) => {
    const cloned = [...row];
    while (cloned.length < 14) cloned.push('');
    if (idx >= 1) cloned[13] = '';
    else cloned[13] = 'PICK ID';
    return cloned;
  });

  // Pre-index MRP rows by CleanSKU(GTIN # in Col B [1]) and by Style+Color+Size
  const mrpGtinMap = new Map<string, number[]>();
  const mrpItemMap = new Map<string, number[]>();

  for (let rMrp = 1; rMrp < mrpData.length; rMrp++) {
    const cleanGtin = cleanSKU(mrpData[rMrp][1]); // Column B (GTIN #)
    if (cleanGtin !== '') {
      if (!mrpGtinMap.has(cleanGtin)) {
        mrpGtinMap.set(cleanGtin, [rMrp]);
      } else {
        mrpGtinMap.get(cleanGtin)!.push(rMrp);
      }
    }

    const itemKey = makeItemKey(
      mrpData[rMrp][3], // Col D: SL Style #
      mrpData[rMrp][5], // Col F: Colour
      mrpData[rMrp][6]  // Col G: SIZE
    );
    if (itemKey !== '') {
      if (!mrpItemMap.has(itemKey)) {
        mrpItemMap.set(itemKey, [rMrp]);
      } else {
        mrpItemMap.get(itemKey)!.push(rMrp);
      }
    }
  }

  // Collect all unique Pick IDs from Summary sheet with "OK" status
  const uniquePks = new Set<string>();
  for (const sRow of state.summary) {
    const statusVal = String(sRow.values[8] ?? '').trim(); // Col I (Status)
    const pickIdVal = String(sRow.values[10] ?? '').trim(); // Col K (PICK ID)
    if (pickIdVal !== '' && statusVal.toLowerCase() === 'ok') {
      uniquePks.add(pickIdVal);
    }
  }

  if (uniquePks.size === 0) {
    throw new Error(
      "No Pick IDs with 'OK' status found in Summary sheet! Make sure your Picklist codes match your Customer Order files and click 'Generate Picks' first."
    );
  }

  let totalAllocated = 0;

  // Single-pass fast allocation loop
  for (const sRow of state.summary) {
    const statusVal = String(sRow.values[8] ?? '').trim();
    const pickIdVal = String(sRow.values[10] ?? '').trim();
    const gtinVal = String(sRow.values[1] ?? '').trim();
    const pQty = Number(sRow.values[5] ?? 0) || 0;
    const itmColor = sRow.values[2];
    const itmSize = sRow.values[3];
    const itmStyle = sRow.values[4];

    const cleanGtin = cleanSKU(gtinVal);
    const itemKey = makeItemKey(itmStyle, itmColor, itmSize);

    if (pickIdVal !== '' && pQty > 0 && statusVal.toLowerCase() === 'ok') {
      if (uniquePks.has(pickIdVal)) {
        // Try GTIN match first, then fallback to Style+Color+Size if GTIN had scientific notation in Excel
        let rColl = cleanGtin ? mrpGtinMap.get(cleanGtin) : undefined;
        if (!rColl && itemKey) {
          rColl = mrpItemMap.get(itemKey);
        }

        if (rColl) {
          let allocatedCount = 0;
          for (const rMrp of rColl) {
            if (String(mrpData[rMrp][13] ?? '').trim() === '') {
              mrpData[rMrp][13] = pickIdVal;
              allocatedCount++;
              totalAllocated++;
              if (allocatedCount >= pQty) break;
            }
          }
        }
      }
    }
  }

  const timestamp = formatTimestamp();
  const exportedFiles: string[] = [];

  for (const activePk of uniquePks) {
    const matchingRows = mrpData.slice(1).filter((r) => String(r[13] ?? '').trim() === activePk);
    if (matchingRows.length > 0) {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      const headerRow = ws.addRow([...mrpData[0].slice(0, 13), 'PICK ID']);
      for (let c = 1; c <= 14; c++) {
        const cell = headerRow.getCell(c);
        cell.font = { bold: true };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFDCE6F1' },
        };
        cell.border = THIN_BORDER;
      }

      for (const mRow of matchingRows) {
        const added = ws.addRow([...mRow.slice(0, 13), activePk]);
        for (let c = 1; c <= 14; c++) {
          added.getCell(c).border = THIN_BORDER;
        }
      }

      ws.columns.forEach((col) => {
        col.width = 18;
      });

      const fileName = `${activePk} MRP ${timestamp}.xlsx`;
      await downloadWorkbook(wb, fileName);
      exportedFiles.push(fileName);
    }
  }

  return {
    updatedMrp: mrpData,
    exportedFiles,
    allocatedRowsCount: totalAllocated,
  };
}

// ============================================================================
// 6. Rich HTML Table Copy to Clipboard (For Direct Outlook / Gmail Paste)
// ============================================================================
export async function copyPicklistTableForEmail(
  pkInputs: PkInputRow[],
  grandTotalQty: number | '',
  grandTotalOrders: number | ''
): Promise<void> {
  const activeRows = pkInputs.filter((r) => r.pkNo.trim() !== '');
  if (activeRows.length === 0) {
    throw new Error('No Picklist rows to copy.');
  }

  let html = `<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt;border:1px solid #000000;">
    <thead>
      <tr style="background-color:#FFC000;font-weight:bold;text-align:center;">
        <th style="border:1px solid #000000;padding:4px 14px;">PK NO</th>
        <th style="border:1px solid #000000;padding:4px 14px;">QTY</th>
        <th style="border:1px solid #000000;padding:4px 14px;">ORDERS</th>
      </tr>
    </thead>
    <tbody>`;

  const plainLines: string[] = [['PK NO', 'QTY', 'ORDERS'].join('\t')];

  for (const r of activeRows) {
    html += `<tr>
      <td style="border:1px solid #000000;padding:4px 14px;font-weight:600;">${r.pkNo}</td>
      <td style="border:1px solid #000000;padding:4px 14px;text-align:right;">${r.qty === '' ? 0 : r.qty}</td>
      <td style="border:1px solid #000000;padding:4px 14px;text-align:right;">${r.orders === '' ? 0 : r.orders}</td>
    </tr>`;
    plainLines.push([r.pkNo, String(r.qty === '' ? 0 : r.qty), String(r.orders === '' ? 0 : r.orders)].join('\t'));
  }

  // Total row
  html += `<tr style="background-color:#FFF2CC;font-weight:bold;">
    <td style="border:1px solid #000000;padding:4px 14px;">Total</td>
    <td style="border:1px solid #000000;padding:4px 14px;text-align:right;">${grandTotalQty === '' ? 0 : grandTotalQty}</td>
    <td style="border:1px solid #000000;padding:4px 14px;text-align:right;">${grandTotalOrders === '' ? 0 : grandTotalOrders}</td>
  </tr>`;
  plainLines.push(['Total', String(grandTotalQty === '' ? 0 : grandTotalQty), String(grandTotalOrders === '' ? 0 : grandTotalOrders)].join('\t'));

  html += `</tbody></table>`;

  if (navigator.clipboard && window.ClipboardItem) {
    const item = new ClipboardItem({
      'text/html': new Blob([html], { type: 'text/html' }),
      'text/plain': new Blob([plainLines.join('\n')], { type: 'text/plain' }),
    });
    await navigator.clipboard.write([item]);
  } else {
    await navigator.clipboard.writeText(plainLines.join('\n'));
  }
}
export async function copySummaryTableForEmail(groups: ButtonSummaryGroup[]): Promise<void> {
  if (groups.length === 0) {
    throw new Error('No Summary Table data to copy. Run PICK CREATE first.');
  }

  let html = `<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt;border:1px solid #000000;">
    <thead>
      <tr style="background-color:#C4D79B;font-weight:bold;text-align:center;">
        <th style="border:1px solid #000000;padding:4px 10px;">LOAD ID</th>
        <th style="border:1px solid #000000;padding:4px 10px;">ORDER NO</th>
        <th style="border:1px solid #000000;padding:4px 10px;">PICK QTY</th>
        <th style="border:1px solid #000000;padding:4px 10px;">SUM OF QTY</th>
        <th style="border:1px solid #000000;padding:4px 10px;">SUM OF ORDER COUNT</th>
        <th style="border:1px solid #000000;padding:4px 10px;">TRACKING NO</th>
      </tr>
    </thead>
    <tbody>`;

  const plainLines: string[] = [
    ['LOAD ID', 'ORDER NO', 'PICK QTY', 'SUM OF QTY', 'SUM OF ORDER COUNT', 'TRACKING NO'].join('\t'),
  ];

  for (const grp of groups) {
    const span = grp.rows.length;
    grp.rows.forEach((r, idx) => {
      html += `<tr>`;
      if (idx === 0) {
        html += `<td rowspan="${span}" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:600;">${grp.loadId}</td>`;
      }
      html += `<td style="border:1px solid #000000;padding:4px 10px;text-align:left;">${r.orderNo}</td>`;
      html += `<td style="border:1px solid #000000;padding:4px 10px;text-align:right;">${r.pickQty}</td>`;
      if (idx === 0) {
        html += `<td rowspan="${span}" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:600;">${grp.sumOfQty}</td>`;
        html += `<td rowspan="${span}" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:600;">${grp.sumOfOrderCount}</td>`;
      }
      html += `<td style="border:1px solid #000000;padding:4px 10px;text-align:left;">${r.trackingNo || ''}</td>`;
      html += `</tr>`;

      plainLines.push(
        [
          idx === 0 ? grp.loadId : '',
          r.orderNo,
          String(r.pickQty),
          idx === 0 ? String(grp.sumOfQty) : '',
          idx === 0 ? String(grp.sumOfOrderCount) : '',
          r.trackingNo || '',
        ].join('\t')
      );
    });
  }

  html += `</tbody></table>`;

  if (navigator.clipboard && window.ClipboardItem) {
    const item = new ClipboardItem({
      'text/html': new Blob([html], { type: 'text/html' }),
      'text/plain': new Blob([plainLines.join('\n')], { type: 'text/plain' }),
    });
    await navigator.clipboard.write([item]);
  } else {
    await navigator.clipboard.writeText(plainLines.join('\n'));
  }
}

export async function copyFreeIssueTableForEmail(rows: FreeIssueStatusRow[]): Promise<void> {
  if (rows.length === 0) {
    throw new Error('No Free Issue Status rows to copy.');
  }

  let html = `<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt;border:1px solid #000000;">
    <thead>
      <tr style="background-color:#B8CCE4;font-weight:bold;text-align:center;">
        <th colspan="4" style="border:1px solid #000000;padding:4px 10px;">FREE ISSUE STATUS</th>
      </tr>
      <tr style="background-color:#F2F2F2;font-weight:bold;text-align:center;">
        <th style="border:1px solid #000000;padding:4px 10px;">ORDER NO</th>
        <th style="border:1px solid #000000;padding:4px 10px;">FREE SKU</th>
        <th style="border:1px solid #000000;padding:4px 10px;">QTY</th>
        <th style="border:1px solid #000000;padding:4px 10px;">MRN NO</th>
      </tr>
    </thead>
    <tbody>`;

  const plainLines: string[] = [
    'FREE ISSUE STATUS',
    ['ORDER NO', 'FREE SKU', 'QTY', 'MRN NO'].join('\t'),
  ];

  for (const r of rows) {
    html += `<tr>
      <td style="border:1px solid #000000;padding:4px 10px;">${r.orderNo}</td>
      <td style="border:1px solid #000000;padding:4px 10px;">${r.freeSku}</td>
      <td style="border:1px solid #000000;padding:4px 10px;text-align:right;">${r.qty}</td>
      <td style="border:1px solid #000000;padding:4px 10px;">${r.mrnNo}</td>
    </tr>`;
    plainLines.push([r.orderNo, r.freeSku, String(r.qty), r.mrnNo].join('\t'));
  }

  html += `</tbody></table>`;

  if (navigator.clipboard && window.ClipboardItem) {
    const item = new ClipboardItem({
      'text/html': new Blob([html], { type: 'text/html' }),
      'text/plain': new Blob([plainLines.join('\n')], { type: 'text/plain' }),
    });
    await navigator.clipboard.write([item]);
  } else {
    await navigator.clipboard.writeText(plainLines.join('\n'));
  }
}


/**
 * Copies all 3 tables together for email paste (Outlook / Gmail):
 * 1. Free Issue Status (if present)
 * 2. Active Picklist Queue Table (with Total row)
 * 3. Order Load Summary Table (Email Ready)
 */
export async function copyCombinedEmailTables(options: {
  pkInputs: PkInputRow[];
  grandTotalQty: number | '';
  grandTotalOrders: number | '';
  buttonSummaryGroups: ButtonSummaryGroup[];
  freeIssueStatusTable: FreeIssueStatusRow[];
}): Promise<{ copiedFreeIssues: boolean; picklistCount: number; summaryGroupCount: number }> {
  const { pkInputs, grandTotalQty, grandTotalOrders, buttonSummaryGroups, freeIssueStatusTable } = options;

  const activePkRows = (pkInputs || []).filter((r) => r.pkNo.trim() !== '');
  const hasFreeIssues = Array.isArray(freeIssueStatusTable) && freeIssueStatusTable.length > 0;
  const hasPicklists = activePkRows.length > 0;
  const hasSummary = Array.isArray(buttonSummaryGroups) && buttonSummaryGroups.length > 0;

  if (!hasFreeIssues && !hasPicklists && !hasSummary) {
    throw new Error('No table data available to copy. Please load reports and generate picks first.');
  }

  const htmlSections: string[] = [];
  const textSections: string[] = [];

  // 1. FREE ISSUE TABLE (If present)
  if (hasFreeIssues) {
    let fiHtml = '<div style="margin-bottom:20px;">' +
      '<div style="font-family:Calibri,Arial,sans-serif;font-size:12pt;font-weight:bold;margin-bottom:6px;color:#1E3A8A;">FREE ISSUE STATUS</div>' +
      '<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt;border:1px solid #000000;">' +
      '<thead>' +
      '<tr style="background-color:#B8CCE4;font-weight:bold;text-align:center;">' +
      '<th colspan="4" style="border:1px solid #000000;padding:4px 10px;">FREE ISSUE STATUS</th>' +
      '</tr>' +
      '<tr style="background-color:#F2F2F2;font-weight:bold;text-align:center;">' +
      '<th style="border:1px solid #000000;padding:4px 10px;">ORDER NO</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">FREE SKU</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">QTY</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">MRN NO</th>' +
      '</tr>' +
      '</thead>' +
      '<tbody>';

    const fiText = [
      '=== FREE ISSUE STATUS ===',
      ['ORDER NO', 'FREE SKU', 'QTY', 'MRN NO'].join('\t'),
    ];

    for (const r of freeIssueStatusTable) {
      fiHtml += '<tr>' +
        '<td style="border:1px solid #000000;padding:4px 10px;">' + r.orderNo + '</td>' +
        '<td style="border:1px solid #000000;padding:4px 10px;">' + r.freeSku + '</td>' +
        '<td style="border:1px solid #000000;padding:4px 10px;text-align:right;">' + r.qty + '</td>' +
        '<td style="border:1px solid #000000;padding:4px 10px;">' + r.mrnNo + '</td>' +
        '</tr>';
      fiText.push([r.orderNo, r.freeSku, String(r.qty), r.mrnNo].join('\t'));
    }

    fiHtml += '</tbody></table></div>';
    htmlSections.push(fiHtml);
    textSections.push(fiText.join('\n'));
  }

  // 2. ACTIVE PICKLIST QUEUE TABLE
  if (hasPicklists) {
    let pkHtml = '<div style="margin-bottom:20px;">' +
      '<div style="font-family:Calibri,Arial,sans-serif;font-size:12pt;font-weight:bold;margin-bottom:6px;color:#B45309;">ACTIVE PICKLIST QUEUE</div>' +
      '<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt;border:1px solid #000000;">' +
      '<thead>' +
      '<tr style="background-color:#FFC000;font-weight:bold;text-align:center;">' +
      '<th style="border:1px solid #000000;padding:4px 14px;">PK NO</th>' +
      '<th style="border:1px solid #000000;padding:4px 14px;">QTY</th>' +
      '<th style="border:1px solid #000000;padding:4px 14px;">ORDERS</th>' +
      '</tr>' +
      '</thead>' +
      '<tbody>';

    const pkText = [
      '=== ACTIVE PICKLIST QUEUE ===',
      ['PK NO', 'QTY', 'ORDERS'].join('\t'),
    ];

    for (const r of activePkRows) {
      pkHtml += '<tr>' +
        '<td style="border:1px solid #000000;padding:4px 14px;font-weight:600;">' + r.pkNo + '</td>' +
        '<td style="border:1px solid #000000;padding:4px 14px;text-align:right;">' + (r.qty === '' ? 0 : r.qty) + '</td>' +
        '<td style="border:1px solid #000000;padding:4px 14px;text-align:right;">' + (r.orders === '' ? 0 : r.orders) + '</td>' +
        '</tr>';
      pkText.push([r.pkNo, String(r.qty === '' ? 0 : r.qty), String(r.orders === '' ? 0 : r.orders)].join('\t'));
    }

    // Total row
    pkHtml += '<tr style="background-color:#FFF2CC;font-weight:bold;">' +
      '<td style="border:1px solid #000000;padding:4px 14px;">Total</td>' +
      '<td style="border:1px solid #000000;padding:4px 14px;text-align:right;">' + (grandTotalQty === '' ? 0 : grandTotalQty) + '</td>' +
      '<td style="border:1px solid #000000;padding:4px 14px;text-align:right;">' + (grandTotalOrders === '' ? 0 : grandTotalOrders) + '</td>' +
      '</tr>';
    pkText.push(['Total', String(grandTotalQty === '' ? 0 : grandTotalQty), String(grandTotalOrders === '' ? 0 : grandTotalOrders)].join('\t'));

    pkHtml += '</tbody></table></div>';
    htmlSections.push(pkHtml);
    textSections.push(pkText.join('\n'));
  }

  // 3. ORDER LOAD SUMMARY TABLE (Email Ready)
  if (hasSummary) {
    let smHtml = '<div>' +
      '<div style="font-family:Calibri,Arial,sans-serif;font-size:12pt;font-weight:bold;margin-bottom:6px;color:#15803D;">ORDER LOAD SUMMARY TABLE</div>' +
      '<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt;border:1px solid #000000;">' +
      '<thead>' +
      '<tr style="background-color:#C4D79B;font-weight:bold;text-align:center;">' +
      '<th style="border:1px solid #000000;padding:4px 10px;">LOAD ID</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">ORDER NO</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">PICK QTY</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">SUM OF QTY</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">SUM OF ORDER COUNT</th>' +
      '<th style="border:1px solid #000000;padding:4px 10px;">TRACKING NO</th>' +
      '</tr>' +
      '</thead>' +
      '<tbody>';

    const smText = [
      '=== ORDER LOAD SUMMARY TABLE ===',
      ['LOAD ID', 'ORDER NO', 'PICK QTY', 'SUM OF QTY', 'SUM OF ORDER COUNT', 'TRACKING NO'].join('\t'),
    ];

    for (const grp of buttonSummaryGroups) {
      const span = grp.rows.length;
      grp.rows.forEach((r, idx) => {
        smHtml += '<tr>';
        if (idx === 0) {
          smHtml += '<td rowspan="' + span + '" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:600;">' + grp.loadId + '</td>';
        }
        smHtml += '<td style="border:1px solid #000000;padding:4px 10px;text-align:left;">' + r.orderNo + '</td>';
        smHtml += '<td style="border:1px solid #000000;padding:4px 10px;text-align:right;">' + r.pickQty + '</td>';
        if (idx === 0) {
          smHtml += '<td rowspan="' + span + '" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:600;">' + grp.sumOfQty + '</td>';
          smHtml += '<td rowspan="' + span + '" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:600;">' + grp.sumOfOrderCount + '</td>';
        }
        smHtml += '<td style="border:1px solid #000000;padding:4px 10px;text-align:left;">' + (r.trackingNo || '') + '</td>';
        smHtml += '</tr>';

        smText.push(
          [
            idx === 0 ? grp.loadId : '',
            r.orderNo,
            String(r.pickQty),
            idx === 0 ? String(grp.sumOfQty) : '',
            idx === 0 ? String(grp.sumOfOrderCount) : '',
            r.trackingNo || '',
          ].join('\t')
        );
      });
    }

    smHtml += '</tbody></table></div>';
    htmlSections.push(smHtml);
    textSections.push(smText.join('\n'));
  }

  const combinedHtml = '<div style="font-family:Calibri,Arial,sans-serif;">' + htmlSections.join('<br/><br/>') + '</div>';
  const combinedText = textSections.join('\n\n');

  if (navigator.clipboard && window.ClipboardItem) {
    const item = new ClipboardItem({
      'text/html': new Blob([combinedHtml], { type: 'text/html' }),
      'text/plain': new Blob([combinedText], { type: 'text/plain' }),
    });
    await navigator.clipboard.write([item]);
  } else {
    await navigator.clipboard.writeText(combinedText);
  }

  return {
    copiedFreeIssues: hasFreeIssues,
    picklistCount: activePkRows.length,
    summaryGroupCount: buttonSummaryGroups?.length || 0,
  };
}

// ============================================================================
// 7. Realistic Sample Data Generator for Instant Testing on Localhost
// ============================================================================
export function generateRealisticDemoData(existingMrp: string[][]): WorkbookState {
  // Customer Order (18 cols A..R)
  const custHeader = new Array(18).fill('');
  custHeader[0] = 'PICKLIST_CODE';
  custHeader[13] = 'EAN / GTIN';
  custHeader[14] = 'ORDER_QTY';
  custHeader[15] = 'ALT_EAN';
  custHeader[17] = 'DISPLAY_ORDER_NUMBER';

  const makeCustRow = (pick: string, gtin: string, qty: string, ord: string) => {
    const r = new Array(18).fill('');
    r[0] = pick;
    r[13] = gtin;
    r[14] = qty;
    r[15] = gtin;
    r[17] = ord;
    return r;
  };

  const customerOrder = [
    custHeader,
    makeCustRow('PK1637', '8905001011223', '2', 'SL9001045'),
    makeCustRow('PK1637', '8905001011224', '1', 'SL9001045'),
    makeCustRow('PK1637', '8905001011225', '3', 'SL9001046'),
    makeCustRow('PK1638', '8905001011223', '1', '20884510921'),
    makeCustRow('PK1638', '8905001011226', '4', '20884510922'),
  ];

  // Inventory (59 cols A..BG)
  const invHeader = new Array(59).fill('');
  invHeader[4] = 'LOCATION';
  invHeader[5] = 'ITEM_NUMBER';
  invHeader[8] = 'QTY';
  invHeader[19] = 'COLOR';
  invHeader[20] = 'SIZE';
  invHeader[21] = 'STYLE';
  invHeader[22] = 'SUPPLIER';
  invHeader[23] = 'PLANT';
  invHeader[58] = 'PICK_ID';

  const makeInvRow = (
    loc: string,
    gtin: string,
    qty: string,
    color: string,
    size: string,
    style: string,
    pickId = '0'
  ) => {
    const r = new Array(59).fill('');
    r[4] = loc;
    r[5] = `AMANTE-${gtin}`;
    r[8] = qty;
    r[19] = color;
    r[20] = size;
    r[21] = style;
    r[22] = 'MAS-AMANTE';
    r[23] = 'NUGE';
    r[58] = pickId;
    return r;
  };

  const inventory = [
    invHeader,
    makeInvRow('R01-B02-L1', '8905001011223', '12', 'BLK-001', '34B', 'AMN-BRA-101', '0'),
    makeInvRow('R01-B03-L2', '8905001011224', '8', 'NUD-002', '36B', 'AMN-BRA-102', '0'),
    makeInvRow('R02-B01-L1', '8905001011225', '5', 'RED-003', 'M', 'AMN-BRF-201', '0'),
    makeInvRow('R02-B04-L3', '8905001011226', '2', 'WHT-004', 'L', 'AMN-NGT-301', '0'), // Less stock to demonstrate ISSU highlight!
    makeInvRow('R03-B01-L1', '8905001099999', '25', 'FREE-BAG-01', 'FREE', 'AMN-GFT-01', '0'),
  ];

  // Free Issue (Cols A..E)
  const freeIssue = [
    ['ORDER_NO', 'FREE_SKU', 'PICKLIST_CODE', 'QTY', 'MRN_NO'],
    ['SL9001045', 'FREE-BAG-01', 'PK1637', '1', 'MRN-2026-0891'],
    ['20884510921', 'FREE-BAG-01', 'PK1638', '1', 'MRN-2026-0892'],
  ];

  // AWB (Cols A..BH - 60 cols)
  const awbHeader = new Array(60).fill('');
  awbHeader[0] = 'CP_TRACKING_NO';
  awbHeader[1] = 'CP_ORDER_REF';
  awbHeader[14] = 'DARAZ_ORDER_NO';
  awbHeader[59] = 'DARAZ_TRACKING_NO';

  const makeAwbRow = (cpTrack: string, cpRef: string, dzRef: string, dzTrack: string) => {
    const r = new Array(60).fill('');
    r[0] = cpTrack;
    r[1] = cpRef;
    r[14] = dzRef;
    r[59] = dzTrack;
    return r;
  };

  const awb = [
    awbHeader,
    makeAwbRow('CP-LK-7788901', 'SL9001045', '20884510921', 'DEX-LK-99001122'),
    makeAwbRow('CP-LK-7788902', 'SL9001046', '20884510922', 'DEX-LK-99001123'),
  ];

  const mrn = [
    ['MRN_NO', 'ORDER_NO', 'SKU', 'QTY', 'STATUS'],
    ['MRN-2026-0891', 'SL9001045', 'FREE-BAG-01', '1', 'APPROVED'],
    ['MRN-2026-0892', '20884510921', 'FREE-BAG-01', '1', 'APPROVED'],
  ];

  // Demo MRP if none in DB yet
  const mrp =
    existingMrp.length > 1
      ? existingMrp
      : [
          MRP_HEADERS,
          ['AMN-BRA-101-BLK-34B', '8905001011223', 'BRA', 'AMN-BRA-101', 'ESSENTIALS', 'BLK-001', '34B', '4500', '1', 'HU00101', 'CTN-101', 'R01-B02-L1', 'OK', ''],
          ['AMN-BRA-101-BLK-34B', '8905001011223', 'BRA', 'AMN-BRA-101', 'ESSENTIALS', 'BLK-001', '34B', '4500', '1', 'HU00102', 'CTN-101', 'R01-B02-L1', 'OK', ''],
          ['AMN-BRA-101-BLK-34B', '8905001011223', 'BRA', 'AMN-BRA-101', 'ESSENTIALS', 'BLK-001', '34B', '4500', '1', 'HU00103', 'CTN-101', 'R01-B02-L1', 'OK', ''],
          ['AMN-BRA-102-NUD-36B', '8905001011224', 'BRA', 'AMN-BRA-102', 'FASHION', 'NUD-002', '36B', '4950', '1', 'HU00104', 'CTN-102', 'R01-B03-L2', 'OK', ''],
          ['AMN-BRF-201-RED-M', '8905001011225', 'BRIEF', 'AMN-BRF-201', 'DAILY', 'RED-003', 'M', '1950', '1', 'HU00105', 'CTN-103', 'R02-B01-L1', 'OK', ''],
          ['AMN-BRF-201-RED-M', '8905001011225', 'BRIEF', 'AMN-BRF-201', 'DAILY', 'RED-003', 'M', '1950', '1', 'HU00106', 'CTN-103', 'R02-B01-L1', 'OK', ''],
          ['AMN-BRF-201-RED-M', '8905001011225', 'BRIEF', 'AMN-BRF-201', 'DAILY', 'RED-003', 'M', '1950', '1', 'HU00107', 'CTN-103', 'R02-B01-L1', 'OK', ''],
          ['AMN-GFT-01-FREE', '8905001099999', 'GIFT BAG', 'AMN-GFT-01', 'PROMO', 'FREE-BAG-01', 'FREE', '0', '1', 'HU00108', 'CTN-109', 'R03-B01-L1', 'OK', ''],
          ['AMN-GFT-01-FREE', '8905001099999', 'GIFT BAG', 'AMN-GFT-01', 'PROMO', 'FREE-BAG-01', 'FREE', '0', '1', 'HU00109', 'CTN-109', 'R03-B01-L1', 'OK', ''],
        ];

  return {
    awb,
    customerOrder,
    freeIssue,
    inventory,
    mrn,
    outboundMaster: [],
    outboundDetail: [],
    summary: [],
    qrPrint: [],
    mrp,
    pkInputs: [
      { id: '1', pkNo: 'PK1637-CP', qty: '', orders: '' },
      { id: '2', pkNo: 'PK1638-DZ', qty: '', orders: '' },
      { id: '3', pkNo: '', qty: '', orders: '' },
      { id: '4', pkNo: '', qty: '', orders: '' },
      { id: '5', pkNo: '', qty: '', orders: '' },
    ],
    grandTotalQty: '',
    grandTotalOrders: '',
    buttonSummaryGroups: [],
    freeIssueStatusTable: [],
  };
}
