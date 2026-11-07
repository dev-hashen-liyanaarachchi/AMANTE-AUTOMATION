import {
  EcomGdnProcessResult,
  exportEcomGdnExcel,
  exportUniwareUploadCsv,
  formatDateTime,
} from './ecomGdnEngine';
import {
  buildMimeEmlBlob,
  downloadEmlFile,
  EMAIL_STYLES,
  EmlAttachment,
} from './emlDraftService';

export { downloadEmlFile };

export interface GdnEmailSettings {
  to: string;
  cc: string;
  greeting: string;
  customSubjectPrefix?: string;
}

export const DEFAULT_GDN_EMAIL_SETTINGS: GdnEmailSettings = {
  to: '',
  cc: '',
  greeting:
    "Dear All,\n\nPlease find the attached ECOM Reconciliation Excel workbook, Uniware upload file, and dispatch summary below for today's orders:",
  customSubjectPrefix: 'ECOM GDN Reconciliation',
};

const STORAGE_KEY = 'efl_gdn_email_settings';

export function loadGdnEmailSettings(): GdnEmailSettings {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      return { ...DEFAULT_GDN_EMAIL_SETTINGS, ...JSON.parse(raw) };
    }
  } catch (err) {
    console.error('Failed to load GDN email settings from localStorage:', err);
  }
  return { ...DEFAULT_GDN_EMAIL_SETTINGS };
}

export function saveGdnEmailSettings(settings: GdnEmailSettings): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
  } catch (err) {
    console.error('Failed to save GDN email settings to localStorage:', err);
  }
}

/**
 * Auto-generates subject according to format:
 * "ECOM GDN Reconciliation - <Date> - <Dispatched Pcs> Pcs (<Dispatched Orders> Orders)"
 */
export function generateGdnEmailSubject(
  result: EcomGdnProcessResult,
  prefix = 'ECOM GDN Reconciliation'
): string {
  const dt = formatDateTime();
  const totDispPCS = result.summaryRows.reduce((sum, r) => sum + r.dispPCS, 0);
  const totDispOrders = result.summaryRows.reduce((sum, r) => sum + r.dispOrders, 0);

  const cleanPrefix = (prefix || 'ECOM GDN Reconciliation').trim();
  return `${cleanPrefix} - ${dt} - ${totDispPCS.toLocaleString()} Pcs (${totDispOrders.toLocaleString()} Orders)`;
}

/**
 * Builds professional styled HTML tables for GDN Email Body matching corporate Outlook standards.
 * Refined, compact typography, subtle borders, and executive slate/navy palette.
 */
export function buildGdnEmailHtml(options: {
  greeting: string;
  result: EcomGdnProcessResult;
}): string {
  const { greeting, result } = options;
  const { summaryRows, reconRows } = result;

  const greetingHtml = (greeting || DEFAULT_GDN_EMAIL_SETTINGS.greeting)
    .trim()
    .replace(/\r\n/g, '<br/>')
    .replace(/\n/g, '<br/>');

  let body = `<div style="${EMAIL_STYLES.container}">`;
  body += `<p style="${EMAIL_STYLES.greeting}">${greetingHtml}</p>`;

  // 1. GDN DISPATCH SUMMARY TABLE (Executive Corporate Theme)
  if (summaryRows && summaryRows.length > 0) {
    body += `<div style="margin-bottom:16px;">`;
    body += `<div style="${EMAIL_STYLES.sectionTitle}">ECOM DISPATCH & RECONCILIATION SUMMARY</div>`;
    body += `<table style="${EMAIL_STYLES.table}">
      <thead>
        <tr>
          <th style="${EMAIL_STYLES.thNavy}">DATE</th>
          <th style="${EMAIL_STYLES.thNavy}">PICK ID</th>
          <th style="${EMAIL_STYLES.thNavy}">REQ PCS</th>
          <th style="${EMAIL_STYLES.thNavy}">REQ ORDERS</th>
          <th style="${EMAIL_STYLES.thNavy}">DISP PCS</th>
          <th style="${EMAIL_STYLES.thNavy}">DISP ORDERS</th>
          <th style="${EMAIL_STYLES.thNavy}">STATUS</th>
        </tr>
      </thead>
      <tbody>`;

    let totReqPCS = 0;
    let totReqOrders = 0;
    let totDispPCS = 0;
    let totDispOrders = 0;

    summaryRows.forEach((r, idx) => {
      totReqPCS += r.reqPCS;
      totReqOrders += r.reqOrders;
      totDispPCS += r.dispPCS;
      totDispOrders += r.dispOrders;

      const bg = idx % 2 === 1 ? 'background-color:#F8FAFC;' : 'background-color:#FFFFFF;';
      const isOk = r.status === 'No Issue';
      const badgeStyle = isOk ? EMAIL_STYLES.badgeOk : EMAIL_STYLES.badgeIssue;

      body += `<tr style="${bg}">
        <td style="${EMAIL_STYLES.tdCenter}">${r.date}</td>
        <td style="${EMAIL_STYLES.tdBold};text-align:center;font-family:Consolas,monospace;">${r.pickId}</td>
        <td style="${EMAIL_STYLES.tdNum}">${r.reqPCS.toLocaleString()}</td>
        <td style="${EMAIL_STYLES.tdNum}">${r.reqOrders.toLocaleString()}</td>
        <td style="${EMAIL_STYLES.tdNum}">${r.dispPCS.toLocaleString()}</td>
        <td style="${EMAIL_STYLES.tdNum}">${r.dispOrders.toLocaleString()}</td>
        <td style="${EMAIL_STYLES.tdCenter}"><span style="${badgeStyle}">${r.status}</span></td>
      </tr>`;
    });

    // Grand Total Row
    body += `<tr style="${EMAIL_STYLES.totalRow}">
      <td colspan="2" style="${EMAIL_STYLES.tdBold};text-align:center;">GRAND TOTAL</td>
      <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${totReqPCS.toLocaleString()}</td>
      <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${totReqOrders.toLocaleString()}</td>
      <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${totDispPCS.toLocaleString()}</td>
      <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${totDispOrders.toLocaleString()}</td>
      <td style="${EMAIL_STYLES.tdCenter};font-weight:700;">${
      totDispPCS === totReqPCS ? '100% OK' : 'VARIANCE'
    }</td>
    </tr>`;

    body += `</tbody></table></div>`;
  }

  // 2. SHORTAGE / VARIANCE ALERT (If any reconciliation lines have discrepancies)
  const issueLines = (reconRows || []).filter((r) => r.status === 'Issue' || r.variance !== 0);
  if (issueLines.length > 0) {
    body += `<div style="margin-bottom:16px;padding:8px 12px;background-color:#FFF1F2;border:1px solid #FECDD3;border-radius:6px;font-size:11px;color:#9F1239;max-width:850px;">
      <strong>Notice:</strong> ${issueLines.length} line item(s) have variance issues. Please review the attached Excel workbook (Reconciliation Report sheet) for line-by-line order discrepancies.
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
 * - The 2 Excel/CSV attachments:
 *     1. ECOM RECONCILATION_<dt>.xlsx
 *     2. UNIWARE UPLOAD_<dt>.csv
 */
export async function createGdnEmlDraftBlob(
  result: EcomGdnProcessResult,
  settings: GdnEmailSettings
): Promise<{ blob: Blob; filename: string; subject: string; attachedFiles: string[] }> {
  const attachedFiles: string[] = [];
  const attachments: EmlAttachment[] = [];

  const dtClean = formatDateTime().replace(/:/g, '-');

  // 1. Export Reconciled Excel Workbook (Attachment 1)
  const excelBlob = await exportEcomGdnExcel(result);
  const file1Name = `ECOM RECONCILATION ${dtClean}.xlsx`;
  const excelBuf = await excelBlob.arrayBuffer();
  attachments.push({
    filename: file1Name,
    contentType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    data: excelBuf,
  });
  attachedFiles.push(file1Name);

  // 2. Export Uniware Upload CSV (Attachment 2)
  const csvBlob = exportUniwareUploadCsv(result);
  const file2Name = `UNIWARE UPLOAD ${dtClean}.csv`;
  const csvBuf = await csvBlob.arrayBuffer();
  attachments.push({
    filename: file2Name,
    contentType: 'text/csv;charset=utf-8;',
    data: csvBuf,
  });
  attachedFiles.push(file2Name);

  // 3. Prepare Subject & HTML Body
  const subject = generateGdnEmailSubject(result, settings.customSubjectPrefix);
  const htmlBody = buildGdnEmailHtml({
    greeting: settings.greeting,
    result,
  });

  // 4. Build EML Blob
  const blob = buildMimeEmlBlob({
    to: settings.to,
    cc: settings.cc,
    subject,
    htmlBody,
    attachments,
  });

  const filename = `ECOM_GDN_RECONCILIATION_${dtClean}.eml`.replace(
    /[\\/:*?"<>|]/g,
    '_'
  );

  return { blob, filename, subject, attachedFiles };
}
