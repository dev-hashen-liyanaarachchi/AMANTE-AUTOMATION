import {
  AsnProcessResult,
  exportMailShareAsnWorkbook,
  exportAdvPackingListWorkbook,
} from './amanteAsnEngine';
import {
  buildMimeEmlBlob,
  downloadEmlFile,
  EMAIL_STYLES,
  EmlAttachment,
} from './emlDraftService';

export { downloadEmlFile };

export interface AsnEmailSettings {
  to: string;
  cc: string;
  greeting: string;
  customSubjectPrefix?: string;
}

export const DEFAULT_ASN_EMAIL_SETTINGS: AsnEmailSettings = {
  to: '',
  cc: '',
  greeting:
    "Dear All,\n\nPlease find the attached Amante Inbound ASN Details and Advance Packing List files along with the shipment summary below:",
  customSubjectPrefix: 'AMANTE Inbound ASN',
};

const STORAGE_KEY = 'efl_asn_email_settings';

export function loadAsnEmailSettings(): AsnEmailSettings {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      return { ...DEFAULT_ASN_EMAIL_SETTINGS, ...JSON.parse(raw) };
    }
  } catch (err) {
    console.error('Failed to load ASN email settings from localStorage:', err);
  }
  return { ...DEFAULT_ASN_EMAIL_SETTINGS };
}

export function saveAsnEmailSettings(settings: AsnEmailSettings): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
  } catch (err) {
    console.error('Failed to save ASN email settings to localStorage:', err);
  }
}

/**
 * Auto-generates subject according to format:
 * "AMANTE Inbound ASN - <Invoice/PO(s)> - <Total Pieces> Pcs (<Total Cartons> CTN)"
 */
export function generateAsnEmailSubject(
  result: AsnProcessResult,
  prefix = 'AMANTE Inbound ASN'
): string {
  const { kpis, invoiceNumber, distinctOrders } = result;
  const ordersDisplay =
    distinctOrders && distinctOrders.length > 0
      ? distinctOrders.join(', ')
      : invoiceNumber || 'INBOUND';

  const pieces = (kpis?.totalPieces || 0).toLocaleString();
  const cartons = kpis?.totalCartons || 0;

  const cleanPrefix = (prefix || 'AMANTE Inbound ASN').trim();
  return `${cleanPrefix} - ${ordersDisplay} - ${pieces} Pcs (${cartons} CTN)`;
}

/**
 * Builds professional styled HTML tables for ASN Email Body matching corporate Outlook standards.
 * Refined, compact typography, subtle borders, and executive slate/navy palette.
 */
export function buildAsnEmailHtml(options: {
  greeting: string;
  result: AsnProcessResult;
}): string {
  const { greeting, result } = options;
  const { kpis, invoiceNumber, distinctOrders } = result;
  const whId = (result.poMasterRows && result.poMasterRows[1] && result.poMasterRows[1][4]) || 'NUGE';
  const clientCode = (result.poMasterRows && result.poMasterRows[1] && result.poMasterRows[1][5]) || 'AMANTE';

  const ordersDisplay =
    distinctOrders && distinctOrders.length > 0
      ? distinctOrders.join(', ')
      : invoiceNumber || 'INBOUND';

  const greetingHtml = (greeting || DEFAULT_ASN_EMAIL_SETTINGS.greeting)
    .trim()
    .replace(/\r\n/g, '<br/>')
    .replace(/\n/g, '<br/>');

  let body = `<div style="${EMAIL_STYLES.container}">`;
  body += `<p style="${EMAIL_STYLES.greeting}">${greetingHtml}</p>`;

  // INBOUND SUMMARY CARD / TABLE
  body += `<div style="margin-bottom:16px;">`;
  body += `<div style="${EMAIL_STYLES.sectionTitle}">INBOUND SHIPMENT SUMMARY</div>`;
  body += `<table style="${EMAIL_STYLES.tableCompact};width:360px;">
    <thead>
      <tr>
        <th colspan="2" style="${EMAIL_STYLES.thNavy}">AMANTE - ${ordersDisplay}</th>
      </tr>
    </thead>
    <tbody>
      <tr style="background-color:#FFFFFF;">
        <td style="${EMAIL_STYLES.tdBold}">PCS QTY:</td>
        <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${(
    kpis?.totalPieces || 0
  ).toLocaleString()}</td>
      </tr>
      <tr style="background-color:#F8FAFC;">
        <td style="${EMAIL_STYLES.tdBold}">CTN:</td>
        <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${
    kpis?.totalCartons || 0
  }</td>
      </tr>
      <tr style="background-color:#FFFFFF;">
        <td style="${EMAIL_STYLES.tdBold}">SKU COUNT:</td>
        <td style="${EMAIL_STYLES.tdNum};font-weight:700;">${
    kpis?.uniqueSkus || 0
  }</td>
      </tr>
      <tr style="background-color:#F8FAFC;">
        <td style="${EMAIL_STYLES.tdBold}">PO / INVOICE:</td>
        <td style="${EMAIL_STYLES.td};text-align:right;">${ordersDisplay}</td>
      </tr>
      <tr style="background-color:#FFFFFF;">
        <td style="${EMAIL_STYLES.tdBold}">WAREHOUSE:</td>
        <td style="${EMAIL_STYLES.td};text-align:right;">${
    whId
  }</td>
      </tr>
      <tr style="background-color:#F8FAFC;">
        <td style="${EMAIL_STYLES.tdBold}">CLIENT:</td>
        <td style="${EMAIL_STYLES.td};text-align:right;">${
    clientCode || 'AMANTE'
  }</td>
      </tr>
    </tbody>
  </table>
  </div>`;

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
 * - Rich HTML formatted summary card with greetings & executive styling
 * - The 2 Mail Share Excel attachments:
 *     1. ASN_DETAIL_<invoice>.xlsx
 *     2. BULK TO ADV PL CONVERTER_<invoice>.xlsx
 */
export async function createAsnEmlDraftBlob(
  result: AsnProcessResult,
  settings: AsnEmailSettings
): Promise<{ blob: Blob; filename: string; subject: string; attachedFiles: string[] }> {
  const attachedFiles: string[] = [];
  const attachments: EmlAttachment[] = [];

  const invoiceNo = result.invoiceNumber || 'INBOUND';

  // 1. Export Mail Share ASN Workbook (Attachment 1)
  const blobMail = await exportMailShareAsnWorkbook(result);
  const file1Name = `ASN_DETAIL_${invoiceNo}.xlsx`.replace(/[\\/:*?"<>|]/g, '_');
  const bufMail = await blobMail.arrayBuffer();
  attachments.push({
    filename: file1Name,
    contentType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    data: bufMail,
  });
  attachedFiles.push(file1Name);

  // 2. Export Converted ADV Packing List Workbook (Attachment 2)
  const blobAdv = await exportAdvPackingListWorkbook(result);
  const file2Name = `BULK TO ADV PL CONVERTER_${invoiceNo}.xlsx`.replace(
    /[\\/:*?"<>|]/g,
    '_'
  );
  const bufAdv = await blobAdv.arrayBuffer();
  attachments.push({
    filename: file2Name,
    contentType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    data: bufAdv,
  });
  attachedFiles.push(file2Name);

  // 3. Prepare Subject & HTML Body
  const subject = generateAsnEmailSubject(result, settings.customSubjectPrefix);
  const htmlBody = buildAsnEmailHtml({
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

  const filename = `${invoiceNo}_AMANTE_INBOUND_ASN_EMAIL_DRAFT.eml`.replace(
    /[\\/:*?"<>|]/g,
    '_'
  );

  return { blob, filename, subject, attachedFiles };
}
