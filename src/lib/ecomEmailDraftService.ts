import {
  WorkbookState,
  buildPickAndQrWorkbooks,
  buildAllocatedMrpWorkbooks,
  ButtonSummaryGroup,
  FreeIssueStatusRow,
  PkInputRow,
} from './darazMacroEngine';
import {
  buildMimeEmlBlob,
  downloadEmlFile,
  EMAIL_STYLES,
  EmlAttachment,
} from './emlDraftService';

export { downloadEmlFile };

export interface EcomEmailSettings {
  to: string;
  cc: string;
  greeting: string;
  customSubjectPrefix?: string;
}

export const DEFAULT_ECOM_EMAIL_SETTINGS: EcomEmailSettings = {
  to: '',
  cc: '',
  greeting:
    "Dear All,\n\nPlease find the attached Amante ECOM Pick sheets, QR barcodes, allocated MRP sheets, and order load summary below for today's dispatch:",
  customSubjectPrefix: 'ECOM Pick',
};

const STORAGE_KEY = 'efl_ecom_email_settings';

export function loadEcomEmailSettings(): EcomEmailSettings {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      return { ...DEFAULT_ECOM_EMAIL_SETTINGS, ...JSON.parse(raw) };
    }
  } catch (err) {
    console.error('Failed to load ECOM email settings from localStorage:', err);
  }
  return { ...DEFAULT_ECOM_EMAIL_SETTINGS };
}

export function saveEcomEmailSettings(settings: EcomEmailSettings): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
  } catch (err) {
    console.error('Failed to save ECOM email settings to localStorage:', err);
  }
}

/**
 * Auto-generates subject according to format:
 * "ECOM Pick - <Active PK Number(s)> - <Order No(s)>"
 */
export function generateEcomEmailSubject(state: WorkbookState, prefix = 'ECOM Pick'): string {
  const pkNos = (state.pkInputs || [])
    .map((p) => p.pkNo.trim())
    .filter((p) => p && p.toLowerCase() !== 'total');
  const pkStr = pkNos.length > 0 ? pkNos.join(', ') : 'Orders';

  // Extract unique order numbers from Button Summary Groups
  const orderNos = Array.from(
    new Set(
      (state.buttonSummaryGroups || [])
        .flatMap((g) => g.rows.map((r) => r.orderNo.trim()))
        .filter(Boolean)
    )
  );

  let ordersStr = '';
  if (orderNos.length === 0) {
    const totalOrders = state.grandTotalOrders || 0;
    ordersStr = totalOrders > 0 ? `${totalOrders} Orders` : 'Dispatch';
  } else if (orderNos.length <= 6) {
    ordersStr = orderNos.join(', ');
  } else {
    ordersStr = `${orderNos.slice(0, 6).join(', ')} (+${orderNos.length - 6} more)`;
  }

  const cleanPrefix = (prefix || 'ECOM Pick').trim();
  return `${cleanPrefix} - ${pkStr} - ${ordersStr}`;
}

/**
 * Builds professional styled HTML tables for Email Body matching corporate Outlook standards.
 * Refined, compact typography, subtle borders, and executive slate/navy palette.
 */
export function buildEcomEmailHtml(options: {
  greeting: string;
  pkInputs: PkInputRow[];
  grandTotalQty: number | '';
  grandTotalOrders: number | '';
  buttonSummaryGroups: ButtonSummaryGroup[];
  freeIssueStatusTable: FreeIssueStatusRow[];
}): string {
  const {
    greeting,
    pkInputs,
    grandTotalQty,
    grandTotalOrders,
    buttonSummaryGroups,
    freeIssueStatusTable,
  } = options;

  const activePkRows = (pkInputs || []).filter((r) => r.pkNo.trim() !== '');
  const hasFreeIssues = Array.isArray(freeIssueStatusTable) && freeIssueStatusTable.length > 0;
  const hasPicklists = activePkRows.length > 0;
  const hasSummary = Array.isArray(buttonSummaryGroups) && buttonSummaryGroups.length > 0;

  const greetingHtml = (greeting || DEFAULT_ECOM_EMAIL_SETTINGS.greeting)
    .trim()
    .replace(/\r\n/g, '<br/>')
    .replace(/\n/g, '<br/>');

  let body = `<div style="${EMAIL_STYLES.container}">`;
  body += `<p style="${EMAIL_STYLES.greeting}">${greetingHtml}</p>`;

  // 1. FREE ISSUE STATUS TABLE (If exists)
  if (hasFreeIssues) {
    body += `<div style="margin-bottom:16px;">`;
    body += `<div style="${EMAIL_STYLES.sectionTitle}">FREE ISSUE STATUS</div>`;
    body += `<table style="${EMAIL_STYLES.tableCompact}">
      <thead>
        <tr>
          <th style="${EMAIL_STYLES.thNavy}">ORDER NO</th>
          <th style="${EMAIL_STYLES.thNavy}">FREE SKU</th>
          <th style="${EMAIL_STYLES.thNavy}">QTY</th>
          <th style="${EMAIL_STYLES.thNavy}">MRN NO</th>
        </tr>
      </thead>
      <tbody>`;

    freeIssueStatusTable.forEach((r, idx) => {
      const bg = idx % 2 === 1 ? 'background-color:#F8FAFC;' : 'background-color:#FFFFFF;';
      body += `<tr style="${bg}">
        <td style="${EMAIL_STYLES.tdBold}">${r.orderNo}</td>
        <td style="${EMAIL_STYLES.td}">${r.freeSku}</td>
        <td style="${EMAIL_STYLES.tdNum}">${r.qty}</td>
        <td style="${EMAIL_STYLES.td}">${r.mrnNo || '-'}</td>
      </tr>`;
    });
    body += `</tbody></table></div>`;
  }

  // 2. ACTIVE PICKLIST QUEUE TABLE
  if (hasPicklists) {
    body += `<div style="margin-bottom:16px;">`;
    body += `<div style="${EMAIL_STYLES.sectionTitle}">ACTIVE PICKLIST QUEUE</div>`;
    body += `<table style="${EMAIL_STYLES.tableCompact}">
      <thead>
        <tr>
          <th style="${EMAIL_STYLES.thSlate}">PK NUMBER</th>
          <th style="${EMAIL_STYLES.thSlate}">PICK QTY</th>
          <th style="${EMAIL_STYLES.thSlate}">ORDERS</th>
        </tr>
      </thead>
      <tbody>`;

    activePkRows.forEach((r, idx) => {
      const bg = idx % 2 === 1 ? 'background-color:#F8FAFC;' : 'background-color:#FFFFFF;';
      body += `<tr style="${bg}">
        <td style="${EMAIL_STYLES.tdBold}">${r.pkNo}</td>
        <td style="${EMAIL_STYLES.tdNum}">${Number(r.qty ?? 0).toLocaleString()}</td>
        <td style="${EMAIL_STYLES.tdNum}">${Number(r.orders ?? 0).toLocaleString()}</td>
      </tr>`;
    });

    // Grand Total Row
    body += `<tr style="${EMAIL_STYLES.totalRow}">
      <td style="${EMAIL_STYLES.tdBold}">TOTAL PICK SUMMARY</td>
      <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${
      grandTotalQty !== '' ? Number(grandTotalQty).toLocaleString() : 0
    }</td>
      <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${
      grandTotalOrders !== '' ? Number(grandTotalOrders).toLocaleString() : 0
    }</td>
    </tr>`;

    body += `</tbody></table></div>`;
  }

  // 3. ORDER LOAD SUMMARY TABLE (Merged cells & totals)
  if (hasSummary) {
    body += `<div style="margin-bottom:16px;">`;
    body += `<div style="${EMAIL_STYLES.sectionTitle}">ORDER LOAD SUMMARY TABLE</div>`;
    body += `<table style="${EMAIL_STYLES.table}">
      <thead>
        <tr>
          <th style="${EMAIL_STYLES.thNavy}">LOAD ID</th>
          <th style="${EMAIL_STYLES.thNavy}">ORDER NO</th>
          <th style="${EMAIL_STYLES.thNavy}">PICK QTY</th>
          <th style="${EMAIL_STYLES.thNavy}">SUM OF QTY</th>
          <th style="${EMAIL_STYLES.thNavy}">SUM OF ORDERS</th>
          <th style="${EMAIL_STYLES.thNavy}">TRACKING NO</th>
        </tr>
      </thead>
      <tbody>`;

    for (const grp of buttonSummaryGroups) {
      const span = grp.rows.length;
      grp.rows.forEach((r, idx) => {
        const bg = idx % 2 === 1 ? 'background-color:#F8FAFC;' : 'background-color:#FFFFFF;';
        body += `<tr style="${bg}">`;
        if (idx === 0) {
          body += `<td rowspan="${span}" style="${EMAIL_STYLES.tdBold};text-align:center;vertical-align:middle;background-color:#F1F5F9;">${grp.loadId}</td>`;
        }
        body += `<td style="${EMAIL_STYLES.td}">${r.orderNo}</td>`;
        body += `<td style="${EMAIL_STYLES.tdNum}">${Number(r.pickQty ?? 0).toLocaleString()}</td>`;
        if (idx === 0) {
          body += `<td rowspan="${span}" style="${EMAIL_STYLES.tdNum};text-align:center;vertical-align:middle;font-weight:700;background-color:#F1F5F9;">${Number(grp.sumOfQty ?? 0).toLocaleString()}</td>`;
          body += `<td rowspan="${span}" style="${EMAIL_STYLES.tdNum};text-align:center;vertical-align:middle;font-weight:700;background-color:#F1F5F9;">${Number(grp.sumOfOrderCount ?? 0).toLocaleString()}</td>`;
        }
        body += `<td style="${EMAIL_STYLES.td}">${r.trackingNo || '-'}</td>`;
        body += `</tr>`;
      });
    }

    body += `</tbody></table></div>`;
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
 * - Generated Excel attachments: Pick sheet, QR Print, and Allocated MRP sheet(s)
 */
export async function createEcomEmlDraftBlob(
  state: WorkbookState,
  settings: EcomEmailSettings
): Promise<{ blob: Blob; filename: string; subject: string; attachedFiles: string[] }> {
  const attachedFiles: string[] = [];

  // 1. Build the Excel Workbooks
  const { wbPick, file1Name, wbQr, file2Name, pkId } = await buildPickAndQrWorkbooks(state);

  const [bufPick, bufQr] = await Promise.all([
    wbPick.xlsx.writeBuffer(),
    wbQr.xlsx.writeBuffer(),
  ]);

  const attachments: EmlAttachment[] = [
    {
      filename: file1Name,
      contentType:
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      data: bufPick,
    },
    {
      filename: file2Name,
      contentType:
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      data: bufQr,
    },
  ];
  attachedFiles.push(file1Name, file2Name);

  // 2. Build and attach Allocated MRP Workbooks (if Master MRP data is loaded)
  try {
    const mrpWorkbooks = await buildAllocatedMrpWorkbooks(state);
    for (const item of mrpWorkbooks) {
      const mrpBuf = await item.wb.xlsx.writeBuffer();
      attachments.push({
        filename: item.fileName,
        contentType:
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        data: mrpBuf,
      });
      attachedFiles.push(item.fileName);
    }
  } catch (mrpErr) {
    console.warn('Silent skip of MRP workbook attachment:', mrpErr);
  }

  // 3. Prepare Subject & HTML Body
  const subject = generateEcomEmailSubject(state, settings.customSubjectPrefix);
  const htmlBody = buildEcomEmailHtml({
    greeting: settings.greeting,
    pkInputs: state.pkInputs,
    grandTotalQty: state.grandTotalQty,
    grandTotalOrders: state.grandTotalOrders,
    buttonSummaryGroups: state.buttonSummaryGroups,
    freeIssueStatusTable: state.freeIssueStatusTable,
  });

  // 4. Build EML Blob
  const blob = buildMimeEmlBlob({
    to: settings.to,
    cc: settings.cc,
    subject,
    htmlBody,
    attachments,
  });

  const filename = `${pkId}_AMANTE_ECOM_PICK_EMAIL_DRAFT.eml`.replace(
    /[\\/:*?"<>|]/g,
    '_'
  );

  return { blob, filename, subject, attachedFiles };
}
