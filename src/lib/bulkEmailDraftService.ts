import ExcelJS from 'exceljs';
import {
  BulkWorkbookState,
  BulkButtonSummary,
  NEW_CUSTOMER_ORDER_HEADERS,
  BULK_SUMMARY_HEADERS,
  cleanString,
  addStyledButtonSheet,
} from './bulkMacroEngine';
import {
  buildMimeEmlBlob,
  downloadEmlFile,
  EMAIL_STYLES,
  EmlAttachment,
} from './emlDraftService';

export { downloadEmlFile };

export interface BulkEmailSettings {
  to: string;
  cc: string;
  greeting: string;
  customSubjectPrefix?: string;
}

export const DEFAULT_BULK_EMAIL_SETTINGS: BulkEmailSettings = {
  to: '',
  cc: '',
  greeting:
    "Dear All,\n\nPlease find the attached Amante Bulk Pick sheets and order allocation summary below for today's dispatch:",
  customSubjectPrefix: 'AMANTE Bulk Pick',
};

const STORAGE_KEY = 'efl_bulk_email_settings';

export function loadBulkEmailSettings(): BulkEmailSettings {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      return { ...DEFAULT_BULK_EMAIL_SETTINGS, ...JSON.parse(raw) };
    }
  } catch (err) {
    console.error('Failed to load Bulk email settings from localStorage:', err);
  }
  return { ...DEFAULT_BULK_EMAIL_SETTINGS };
}

export function saveBulkEmailSettings(settings: BulkEmailSettings): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
  } catch (err) {
    console.error('Failed to save Bulk email settings to localStorage:', err);
  }
}

/**
 * Auto-generates subject according to format:
 * "AMANTE Bulk Pick - <Base PO> - <Total Qty> Pcs (<Total POs> POs)"
 */
export function generateBulkEmailSubject(
  state: BulkWorkbookState,
  prefix = 'AMANTE Bulk Pick'
): string {
  const basePO =
    state.buttonSummary?.rows[0]?.pickId ||
    state.newCustomerOrder[0]?.originalPONo ||
    'ORDERS';

  const totalQty = (state.buttonSummary?.grandTotalQty || 0).toLocaleString();
  const totalPOs = state.buttonSummary?.totalPOsCount || 0;

  const cleanPrefix = (prefix || 'AMANTE Bulk Pick').trim();
  return `${cleanPrefix} - ${basePO} - ${totalQty} Pcs (${totalPOs} POs)`;
}

/**
 * Builds professional styled HTML tables for Bulk Email Body matching corporate Outlook standards.
 * Refined, compact typography, subtle borders, and executive slate/navy palette.
 */
export function buildBulkEmailHtml(options: {
  greeting: string;
  buttonSummary: BulkButtonSummary | null;
  summaryRows: any[];
  isMRN?: boolean;
}): string {
  const { greeting, buttonSummary, summaryRows, isMRN } = options;

  const greetingHtml = (greeting || DEFAULT_BULK_EMAIL_SETTINGS.greeting)
    .trim()
    .replace(/\r\n/g, '<br/>')
    .replace(/\n/g, '<br/>');

  let body = `<div style="${EMAIL_STYLES.container}">`;
  body += `<p style="${EMAIL_STYLES.greeting}">${greetingHtml}</p>`;

  // 1. BUTTON SUMMARY TABLE (Executive Corporate Theme)
  if (buttonSummary && buttonSummary.rows.length > 0) {
    body += `<div style="margin-bottom:16px;">`;
    body += `<div style="${EMAIL_STYLES.sectionTitle}">${
      isMRN ? 'MRN PICK SUMMARY' : 'BULK PICK SUMMARY TABLE'
    }</div>`;
    body += `<table style="${EMAIL_STYLES.table}">
      <thead>
        <tr>
          <th style="${EMAIL_STYLES.thNavy}">PICK ID</th>
          <th style="${EMAIL_STYLES.thNavy}">PICK QTY</th>
          <th style="${EMAIL_STYLES.thNavy}">GTIN</th>
          <th style="${EMAIL_STYLES.thNavy};text-align:left;">STYLE</th>
        </tr>
      </thead>
      <tbody>`;

    buttonSummary.rows.forEach((r, idx) => {
      const bg = idx % 2 === 1 ? 'background-color:#F8FAFC;' : 'background-color:#FFFFFF;';
      body += `<tr style="${bg}">
        <td style="${EMAIL_STYLES.tdBold};text-align:center;font-family:Consolas,monospace;">${r.pickId}</td>
        <td style="${EMAIL_STYLES.tdNum}">${r.pickQty.toLocaleString()}</td>
        <td style="${EMAIL_STYLES.tdNum};text-align:center;">${r.gtinCount}</td>
        <td style="${EMAIL_STYLES.td};text-align:left;">${r.styleList}</td>
      </tr>`;
    });

    // Grand Total Row
    body += `<tr style="${EMAIL_STYLES.totalRow}">
      <td style="${EMAIL_STYLES.tdBold};text-align:center;">GRAND TOTAL</td>
      <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${buttonSummary.grandTotalQty.toLocaleString()}</td>
      <td style="${EMAIL_STYLES.tdNum};text-align:center;font-weight:700;">${buttonSummary.grandTotalGtin.toLocaleString()}</td>
      <td style="${EMAIL_STYLES.td};font-weight:700;">${buttonSummary.totalPOsCount} POs</td>
    </tr>`;

    body += `</tbody></table></div>`;
  }

  // 2. SHORTAGE / VARIANCE ALERT (If any items in summary have negative variance)
  const shortageItems = (summaryRows || []).filter((r) => Number(r.variance ?? 0) < 0);
  if (shortageItems.length > 0) {
    body += `<div style="margin-bottom:16px;padding:8px 12px;background-color:#FFF1F2;border:1px solid #FECDD3;border-radius:6px;font-size:11px;color:#9F1239;max-width:850px;">
      <strong>Notice:</strong> ${shortageItems.length} SKU(s) have inventory shortages. Please review the attached Excel workbook (Summery sheet) for itemized variance details.
    </div>`;
  }

  // Footer / Signature
  body += `<div style="${EMAIL_STYLES.footer}">`;
  body += `Best Regards,<br/>`;
  body += `<strong style="color:#0f172a;">EFL 3PL Logistics Operations Team</strong><br/>`;
  body += `<span style="${EMAIL_STYLES.footerBrand}">Generated via Amante Automation Portal</span>`;
  body += `</div>`;
  body += `</div>`;

  return body;
}

/**
 * Generates an RFC-822 .eml draft file containing:
 * - Pre-configured To, CC
 * - Auto-generated Subject
 * - X-Unsent: 1 (Opens directly in Outlook Compose/Draft mode)
 * - Rich HTML formatted table body with greetings & executive styling
 * - Generated Excel attachments: Bulk Pick Workbook + MRP Workbooks
 */
export async function createBulkEmlDraftBlob(
  state: BulkWorkbookState,
  masterMrpRows: string[][],
  settings: BulkEmailSettings,
  isMRN = false
): Promise<{ blob: Blob; filename: string; subject: string; attachedFiles: string[] }> {
  const attachedFiles: string[] = [];
  const attachments: EmlAttachment[] = [];

  const basePO =
    state.buttonSummary?.rows[0]?.pickId ||
    state.newCustomerOrder[0]?.originalPONo ||
    'ORDERS';

  // 1. Build Main Bulk Pick Workbook (6 Sheets matching VBA)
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

  // Sheet 5: New Customer Order
  const wsNCO = wb.addWorksheet('NEW CUSTOMER ORDER');
  const nH = wsNCO.addRow(NEW_CUSTOMER_ORDER_HEADERS);
  nH.font = { bold: true };
  nH.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFDCDCDC' },
  };

  for (const item of state.newCustomerOrder) {
    wsNCO.addRow([
      item.salesPartNo,
      item.globalStyleCode,
      item.reservedQty,
      item.inventoryGtinNo,
      item.fgmSize,
      item.originalPONo,
      item.newPONo,
      item.poSerialNo,
    ]);
  }

  // Sheet 6: SKU
  if (state.skuSheet && state.skuSheet.length > 0) {
    const wsSku = wb.addWorksheet('SKU');
    state.skuSheet.forEach((r, idx) => {
      const row = wsSku.addRow(r);
      if (idx === 0) {
        row.font = { bold: true };
        row.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFDCDCDC' },
        };
      }
    });
  }

  const mainFileName = `${basePO} - ${isMRN ? 'MRN' : 'AMANTE BULK'} PICK.xlsx`.replace(
    /[\\/:*?"<>|]/g,
    '_'
  );
  const mainBuf = await wb.xlsx.writeBuffer();
  attachments.push({
    filename: mainFileName,
    contentType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    data: mainBuf,
  });
  attachedFiles.push(mainFileName);

  // 2. Build MRP Export Workbooks (if any MRP POs exist and master MRP is loaded)
  const mrpNewPOs = new Set<string>();
  for (const row of state.newCustomerOrder) {
    if (row.newPONo.toUpperCase().includes('MRP')) {
      mrpNewPOs.add(row.newPONo);
    }
  }

  if (
    state.processMode !== 'normal' &&
    mrpNewPOs.size > 0 &&
    masterMrpRows &&
    masterMrpRows.length > 1
  ) {
    try {
      const mrpHeaderRow = masterMrpRows[0];
      const mrpDataMap = new Map<string, string[]>();

      for (let r = 1; r < masterMrpRows.length; r++) {
        const part = cleanString(masterMrpRows[r][0]);
        if (part && !mrpDataMap.has(part)) {
          mrpDataMap.set(part, masterMrpRows[r]);
        }
      }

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
            for (let k = 0; k < qty; k++) {
              wsMrp.addRow(mrpRowData);
            }
          }
        }

        wsMrp.columns.forEach((col) => {
          col.alignment = { horizontal: 'center' };
        });

        const mrpFileName = `${mrpPO}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
        const mrpBuf = await mrpWb.xlsx.writeBuffer();
        attachments.push({
          filename: mrpFileName,
          contentType:
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          data: mrpBuf,
        });
        attachedFiles.push(mrpFileName);
      }
    } catch (mrpErr) {
      console.warn('Silent skip of Bulk MRP files attachment:', mrpErr);
    }
  }

  // 3. Prepare Subject & HTML Body
  const subject = generateBulkEmailSubject(
    state,
    isMRN ? 'AMANTE MRN Pick' : settings.customSubjectPrefix
  );
  const htmlBody = buildBulkEmailHtml({
    greeting: settings.greeting,
    buttonSummary: state.buttonSummary,
    summaryRows: state.summary,
    isMRN,
  });

  // 4. Build EML Blob
  const blob = buildMimeEmlBlob({
    to: settings.to,
    cc: settings.cc,
    subject,
    htmlBody,
    attachments,
  });

  const filename = `${basePO}_${isMRN ? 'MRN' : 'BULK'}_PICK_EMAIL_DRAFT.eml`.replace(
    /[\\/:*?"<>|]/g,
    '_'
  );

  return { blob, filename, subject, attachedFiles };
}
