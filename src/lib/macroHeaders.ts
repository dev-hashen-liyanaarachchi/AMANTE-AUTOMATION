// Exact Column Headers extracted directly from ECOM MACRO V 1.01.xlsm

export const OUTBOUND_DETAIL_HEADERS: string[] = (() => {
  const arr = new Array(39).fill('');
  const map: Record<number, string> = {
    0: 'HOST_ORDER_DETAIL_ID',  // A
    1: 'HOST_ORDER_MASTER_ID',  // B
    2: 'HOST_GROUP_ID',         // C
    3: 'RECORD_CREATE_DATE',    // D
    4: 'NEW',                   // E
    5: 'NUGE',                  // F
    6: 'AMANTE',                // G
    7: 'ORDER_NUMBER',          // H
    8: 'DISPLAY_ORDER_NUMBER',  // I
    9: 'LINE_NUMBER',           // J
    10: 'ITEM_NUMBER',          // K
    11: 'DISPLAY_ITEM_NUMBER',  // L
    12: 'ITEM_DESCRIPTION',     // M
    13: 'CUST_PART',            // N
    14: 'LOT_NUMBER',           // O
    15: 'QTY',                  // P
    16: 'UNIT_WEIGHT',          // Q
    17: 'UNIT_VOLUME',          // R
    18: 'EXTENDED_WEIGHT',      // S
    19: 'EXTENDED_VOLUME',      // T
    20: 'HAZ_MATERIAL',         // U
    21: 'BOL_CLASS',            // V
    22: 'BOL_CODE',             // W
    23: 'EA',                   // X
    24: 'HOST_WAVE_ID',         // Y
    25: 'TEMP_LINK_ID',         // Z
    26: 'UNIT_INSURANCE_AMOUNT',// AA
    27: 'GEN_ATTRIBUTE_VALUE1', // AB
    28: 'GEN_ATTRIBUTE_VALUE2', // AC
    29: 'GEN_ATTRIBUTE_VALUE3', // AD
    30: 'GEN_ATTRIBUTE_VALUE4', // AE
    31: 'GEN_ATTRIBUTE_VALUE5', // AF
    32: 'GEN_ATTRIBUTE_VALUE6', // AG
    33: 'GEN_ATTRIBUTE_VALUE7', // AH
    34: 'GEN_ATTRIBUTE_VALUE8', // AI
    35: 'GEN_ATTRIBUTE_VALUE9', // AJ
    36: 'GEN_ATTRIBUTE_VALUE10',// AK
    37: 'GEN_ATTRIBUTE_VALUE11',// AL
    38: 'HOLD_REASON_ID',       // AM
  };
  Object.entries(map).forEach(([idx, val]) => {
    arr[Number(idx)] = val;
  });
  return arr;
})();

export function colLetterToIndex(col: string): number {
  let idx = 0;
  for (let i = 0; i < col.length; i++) {
    idx = idx * 26 + (col.toUpperCase().charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function indexToColLetter(index: number): string {
  let col = '';
  let n = index + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    col = String.fromCharCode(65 + rem) + col;
    n = Math.floor((n - 1) / 26);
  }
  return col;
}

export const OUTBOUND_MASTER_HEADERS: string[] = (() => {
  const arr = new Array(101).fill('');
  const map: Record<string, string> = {
    A: 'HOST_ORDER_MASTER_ID',
    B: 'HOST_GROUP_ID',
    C: 'RECORD_CREATE_DATE',
    D: 'NEW',
    E: 'NUGE',
    F: 'AMANTE',
    G: 'ORDER_NUMBER',
    H: 'DISPLAY_ORDER_NUMBER',
    I: 'DISPLAY_ORDER_NUMBER',
    J: 'Sales Orders',
    K: 'CUSTOMER_CODE',
    L: 'DISPLAY_ORDER_NUMBER',
    M: 'DEPARTMENT',
    N: 'DISPLAY_ORDER_NUMBER',
    O: 'LOAD_SEQ',
    P: 'BOL_NUMBER',
    Q: 'MASTER_BOL_NUMBER',
    R: 'PRO_NUMBER',
    S: 'CARRIER',
    T: 'CARRIER_SCAC',
    U: 'FREIGHT_TERMS',
    V: 'RUSH',
    W: 'ORDER_DATE',
    X: 'ARRIVE_DATE',
    Y: 'DATE_EXPECTED',
    Z: 'PROMISED_DATE',
    AA: 'WEIGHT',
    AB: 'CUBIC_VOLUME',
    AC: 'CONTAINERS',
    AD: 'N',
    AE: 'PRE_PAID',
    AF: 'COD_AMOUNT',
    AG: 'INSURANCE_AMOUNT',
    AH: 'PIP_AMOUNT',
    AI: 'FREIGHT_COST',
    AJ: 'SHIP_TO_CODE',
    AK: 'SHIP_TO_NAME',
    AL: 'SHIP_TO_ADDR1',
    AM: 'SHIP_TO_ADDR2',
    AN: 'SHIP_TO_ADDR3',
    AO: 'SHIP_TO_CITY',
    AP: 'SHIP_TO_STATE',
    AQ: 'SHIP_TO_ZIP',
    AR: 'SHIP_TO_COUNTRY_CODE',
    AS: 'SHIP_TO_COUNTRY_NAME',
    AT: 'SHIP_TO_PHONE',
    AU: 'BILL_TO_CODE',
    AV: 'BILL_TO_NAME',
    AW: 'BILL_TO_ADDR1',
    AX: 'BILL_TO_ADDR2',
    AY: 'BILL_TO_ADDR3',
    AZ: 'BILL_TO_CITY',
    BA: 'BILL_TO_STATE',
    BB: 'BILL_TO_ZIP',
    BC: 'BILL_TO_COUNTRY_CODE',
    BD: 'BILL_TO_COUNTRY_NAME',
    BE: 'BILL_TO_PHONE',
    BF: 'DELIVERY_NAME',
    BG: 'DELIVERY_ADDR1',
    BH: 'DELIVERY_ADDR2',
    BI: 'DELIVERY_ADDR3',
    BJ: 'DELIVERY_CITY',
    BK: 'DELIVERY_STATE',
    BL: 'DELIVERY_ZIP',
    BM: 'DELIVERY_COUNTRY_CODE',
    BN: 'DELIVERY_COUNTRY_NAME',
    BO: 'DELIVERY_PHONE',
    BP: 'BILL_FRGHT_TO_CODE',
    BQ: 'BILL_FRGHT_TO_NAME',
    BR: 'BILL_FRGHT_TO_ADDR1',
    BS: 'BILL_FRGHT_TO_ADDR2',
    BT: 'BILL_FRGHT_TO_ADDR3',
    BU: 'BILL_FRGHT_TO_CITY',
    BV: 'BILL_FRGHT_TO_STATE',
    BW: 'BILL_FRGHT_TO_ZIP',
    BX: 'BILL_FRGHT_TO_COUNTRY_CODE',
    BY: 'BILL_FRGHT_TO_COUNTRY_NAME',
    BZ: 'BILL_FRGHT_TO_PHONE',
    CA: 'CARTON_LABEL',
    CB: 'VER_FLAG',
    CC: 'Y',
    CD: 'EARLIEST_SHIP_DATE',
    CE: 'LATEST_SHIP_DATE',
    CF: 'EARLIEST_DELIVERY_DATE',
    CG: 'LATEST_DELIVERY_DATE',
    CH: 'TEMP_LINK_ID',
    CI: 'SERVICE_LEVEL',
    CJ: 'SHIP_VIA',
    CK: 'SHIP_TO_ATTENTION',
    CL: 'N',
    CM: 'N',
    CN: 'N',
    CO: 'N',
    CP: 'N',
    CQ: 'N',
    CR: 'N',
    CS: 'BILL_FRGHT_TO_ATTENTION',
    CT: 'N',
    CU: 'CARRIER_MODE',
    CV: 'EARLIEST_APPT_TIME',
    CW: 'LATEST_APPT_TIME',
  };
  Object.entries(map).forEach(([col, val]) => {
    const idx = colLetterToIndex(col);
    if (idx < arr.length) arr[idx] = val;
  });
  return arr;
})();

export const QR_PRINT_HEADERS = [
  'Order No',
  'DISPLAY_ORDER_NUMBER',
  'DISPLAY_ITEM_NUMBER',
  'GEN_ATTRIBUTE_VALUE1',
  'GEN_ATTRIBUTE_VALUE2',
  'GEN_ATTRIBUTE_VALUE3',
  'PICK QTY',
  'Free Issue',
  'TrackingCode',
  'Status',
  'Location',
];

export const SUMMARY_HEADERS = [
  'DISPLAY_ORDER_NUMBER',
  'DISPLAY_ITEM_NUMBER',
  'GEN_ATTRIBUTE_VALUE',
  'GEN_ATTRIBUTE_VALUE',
  'GEN_ATTRIBUTE_VALUE',
  'PICK QTY',
  'HJ Inventory QTY',
  'Variances',
  'Status',
  'Location',
  'PICK ID',
  'Remak',
];

export const MRP_HEADERS = [
  'SKU#',
  'GTIN #',
  'Product',
  'SL Style #',
  'Range /Collection',
  'Colour',
  'SIZE',
  'MRP',
  'Net Qty',
  'HUID',
  'CTN NO',
  'Available LOCATION',
  'HJ Status',
  'PICK ID',
];

export const SKU_HEADERS = [
  'Sales Part No',
  'Description',
  'Sales Gtin No',
  'Inventory Part',
  'Inventory Gtin No',
  'Product Family',
  'Hsn',
  'Accounting Group Desc',
  'Ind Sku',
  'Global Sku Code',
  'Global Style Code',
  'Brand Code',
  'Color Code',
  'Color Description',
  'Fgm Size',
  'Size Description',
  'MRP without TAX',
  'MRP with TAX',
  'Cost Inr',
  'Fob Usd',
  'Extra Column',
  'Item Key',
];
