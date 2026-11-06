import {
  WorkbookState,
  buildPickAndQrWorkbooks,
  ButtonSummaryGroup,
  FreeIssueStatusRow,
  PkInputRow,
} from './darazMacroEngine';

export interface EcomEmailSettings {
  to: string;
  cc: string;
  greeting: string;
  customSubjectPrefix?: string;
}

export const DEFAULT_ECOM_EMAIL_SETTINGS: EcomEmailSettings = {
  to: '',
  cc: '',
  greeting: "Dear All,\n\nPlease find the attached Amante ECOM Pick sheets and order load summary below for today's dispatch:",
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
 * Builds professional styled HTML tables for Email Body matching Outlook requirements.
 */
export function buildEcomEmailHtml(options: {
  greeting: string;
  pkInputs: PkInputRow[];
  grandTotalQty: number | '';
  grandTotalOrders: number | '';
  buttonSummaryGroups: ButtonSummaryGroup[];
  freeIssueStatusTable: FreeIssueStatusRow[];
}): string {
  const { greeting, pkInputs, grandTotalQty, grandTotalOrders, buttonSummaryGroups, freeIssueStatusTable } = options;

  const activePkRows = (pkInputs || []).filter((r) => r.pkNo.trim() !== '');
  const hasFreeIssues = Array.isArray(freeIssueStatusTable) && freeIssueStatusTable.length > 0;
  const hasPicklists = activePkRows.length > 0;
  const hasSummary = Array.isArray(buttonSummaryGroups) && buttonSummaryGroups.length > 0;

  const greetingHtml = (greeting || DEFAULT_ECOM_EMAIL_SETTINGS.greeting)
    .trim()
    .replace(/\r\n/g, '<br/>')
    .replace(/\n/g, '<br/>');

  let body = `<div style="font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;color:#1e293b;line-height:1.5;">`;
  body += `<p style="margin-bottom:16px;font-size:11pt;">${greetingHtml}</p>`;

  // 1. FREE ISSUE STATUS TABLE (If exists)
  if (hasFreeIssues) {
    body += `<div style="margin-bottom:20px;">`;
    body += `<div style="font-size:11pt;font-weight:bold;margin-bottom:6px;color:#1e3a8a;">FREE ISSUE STATUS</div>`;
    body += `<table style="border-collapse:collapse;font-size:10.5pt;border:1px solid #000000;margin-bottom:12px;">
      <thead>
        <tr style="background-color:#B8CCE4;font-weight:bold;text-align:center;">
          <th colspan="4" style="border:1px solid #000000;padding:5px 12px;">FREE ISSUE STATUS</th>
        </tr>
        <tr style="background-color:#F2F2F2;font-weight:bold;text-align:center;">
          <th style="border:1px solid #000000;padding:5px 12px;">ORDER NO</th>
          <th style="border:1px solid #000000;padding:5px 12px;">FREE SKU</th>
          <th style="border:1px solid #000000;padding:5px 12px;">QTY</th>
          <th style="border:1px solid #000000;padding:5px 12px;">MRN NO</th>
        </tr>
      </thead>
      <tbody>`;

    for (const r of freeIssueStatusTable) {
      body += `<tr>
        <td style="border:1px solid #000000;padding:4px 10px;">${r.orderNo}</td>
        <td style="border:1px solid #000000;padding:4px 10px;">${r.freeSku}</td>
        <td style="border:1px solid #000000;padding:4px 10px;text-align:right;">${r.qty}</td>
        <td style="border:1px solid #000000;padding:4px 10px;">${r.mrnNo}</td>
      </tr>`;
    }
    body += `</tbody></table></div>`;
  }

  // 2. ACTIVE PICKLIST QUEUE TABLE
  if (hasPicklists) {
    body += `<div style="margin-bottom:20px;">`;
    body += `<div style="font-size:11pt;font-weight:bold;margin-bottom:6px;color:#1e3a8a;">ACTIVE PICKLIST QUEUE</div>`;
    body += `<table style="border-collapse:collapse;font-size:10.5pt;border:1px solid #000000;margin-bottom:12px;">
      <thead>
        <tr style="background-color:#DCE6F1;font-weight:bold;text-align:center;">
          <th style="border:1px solid #000000;padding:5px 14px;">PK NUMBER</th>
          <th style="border:1px solid #000000;padding:5px 14px;">PICK QTY</th>
          <th style="border:1px solid #000000;padding:5px 14px;">ORDERS</th>
        </tr>
      </thead>
      <tbody>`;

    for (const r of activePkRows) {
      body += `<tr>
        <td style="border:1px solid #000000;padding:4px 12px;font-weight:600;">${r.pkNo}</td>
        <td style="border:1px solid #000000;padding:4px 12px;text-align:right;">${r.qty ?? 0}</td>
        <td style="border:1px solid #000000;padding:4px 12px;text-align:right;">${r.orders ?? 0}</td>
      </tr>`;
    }

    // Grand Total Row
    body += `<tr style="background-color:#FDE9D9;font-weight:bold;">
      <td style="border:1px solid #000000;padding:5px 12px;">TOTAL PICK SUMMARY</td>
      <td style="border:1px solid #000000;padding:5px 12px;text-align:right;">${grandTotalQty !== '' ? grandTotalQty : 0}</td>
      <td style="border:1px solid #000000;padding:5px 12px;text-align:right;">${grandTotalOrders !== '' ? grandTotalOrders : 0}</td>
    </tr>`;

    body += `</tbody></table></div>`;
  }

  // 3. ORDER LOAD SUMMARY TABLE (Merged cells & totals)
  if (hasSummary) {
    body += `<div style="margin-bottom:20px;">`;
    body += `<div style="font-size:11pt;font-weight:bold;margin-bottom:6px;color:#1e3a8a;">ORDER LOAD SUMMARY TABLE</div>`;
    body += `<table style="border-collapse:collapse;font-size:10.5pt;border:1px solid #000000;margin-bottom:12px;">
      <thead>
        <tr style="background-color:#C4D79B;font-weight:bold;text-align:center;">
          <th style="border:1px solid #000000;padding:5px 12px;">LOAD ID</th>
          <th style="border:1px solid #000000;padding:5px 12px;">ORDER NO</th>
          <th style="border:1px solid #000000;padding:5px 12px;">PICK QTY</th>
          <th style="border:1px solid #000000;padding:5px 12px;">SUM OF QTY</th>
          <th style="border:1px solid #000000;padding:5px 12px;">SUM OF ORDER COUNT</th>
          <th style="border:1px solid #000000;padding:5px 12px;">TRACKING NO</th>
        </tr>
      </thead>
      <tbody>`;

    for (const grp of buttonSummaryGroups) {
      const span = grp.rows.length;
      grp.rows.forEach((r, idx) => {
        body += `<tr>`;
        if (idx === 0) {
          body += `<td rowspan="${span}" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:bold;background-color:#FAFAFA;">${grp.loadId}</td>`;
        }
        body += `<td style="border:1px solid #000000;padding:4px 10px;text-align:left;">${r.orderNo}</td>`;
        body += `<td style="border:1px solid #000000;padding:4px 10px;text-align:right;">${r.pickQty}</td>`;
        if (idx === 0) {
          body += `<td rowspan="${span}" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:bold;background-color:#FAFAFA;">${grp.sumOfQty}</td>`;
          body += `<td rowspan="${span}" style="border:1px solid #000000;padding:4px 10px;text-align:center;vertical-align:middle;font-weight:bold;background-color:#FAFAFA;">${grp.sumOfOrderCount}</td>`;
        }
        body += `<td style="border:1px solid #000000;padding:4px 10px;text-align:left;">${r.trackingNo || '-'}</td>`;
        body += `</tr>`;
      });
    }

    body += `</tbody></table></div>`;
  }

  // Footer / Signature
  body += `<br/>`;
  body += `<div style="font-size:10.5pt;color:#334155;">`;
  body += `Best Regards,<br/>`;
  body += `<strong>EFL 3PL Logistics Operations Team</strong><br/>`;
  body += `<span style="font-size:9.5pt;color:#64748b;">Generated via Amante Automation Portal</span>`;
  body += `</div>`;
  body += `</div>`;

  return body;
}

/**
 * Converts ArrayBuffer to Base64 safely avoiding call stack limits.
 */
function arrayBufferToBase64(buffer: ArrayBuffer): string {
  let binary = '';
  const bytes = new Uint8Array(buffer);
  const len = bytes.byteLength;
  const chunkSize = 8192;
  for (let i = 0; i < len; i += chunkSize) {
    const chunk = bytes.subarray(i, Math.min(i + chunkSize, len));
    binary += String.fromCharCode.apply(null, chunk as unknown as number[]);
  }
  return btoa(binary);
}

/**
 * Chunks a base64 string into 76 characters per line (RFC 2045 standard).
 */
function chunkBase64(b64: string): string {
  let res = '';
  for (let i = 0; i < b64.length; i += 76) {
    res += b64.substring(i, i + 76) + '\r\n';
  }
  return res;
}

/**
 * Encodes Subject header using RFC 2047 UTF-8 Base64 if needed.
 */
function encodeMimeSubject(subject: string): string {
  if (/^[\x20-\x7E]+$/.test(subject)) {
    return subject;
  }
  const utf8Bytes = new TextEncoder().encode(subject);
  let binary = '';
  for (let i = 0; i < utf8Bytes.length; i++) {
    binary += String.fromCharCode(utf8Bytes[i]);
  }
  return `=?UTF-8?B?${btoa(binary)}?=`;
}

/**
 * Generates an RFC-822 .eml draft file containing:
 * - Pre-configured To, CC
 * - Auto-generated Subject
 * - X-Unsent: 1 (Opens directly in Outlook Compose/Draft mode)
 * - Rich HTML formatted table body with greetings
 * - Generated Excel attachments (Pick & QR workbooks)
 */
export async function createEcomEmlDraftBlob(
  state: WorkbookState,
  settings: EcomEmailSettings
): Promise<{ blob: Blob; filename: string; subject: string }> {
  // 1. Build the Excel Workbooks
  const { wbPick, file1Name, wbQr, file2Name, pkId } = await buildPickAndQrWorkbooks(state);

  const [bufPick, bufQr] = await Promise.all([
    wbPick.xlsx.writeBuffer(),
    wbQr.xlsx.writeBuffer(),
  ]);

  const b64Pick = arrayBufferToBase64(bufPick);
  const b64Qr = arrayBufferToBase64(bufQr);

  // 2. Prepare Subject & HTML Body
  const subject = generateEcomEmailSubject(state, settings.customSubjectPrefix);
  const htmlBody = buildEcomEmailHtml({
    greeting: settings.greeting,
    pkInputs: state.pkInputs,
    grandTotalQty: state.grandTotalQty,
    grandTotalOrders: state.grandTotalOrders,
    buttonSummaryGroups: state.buttonSummaryGroups,
    freeIssueStatusTable: state.freeIssueStatusTable,
  });

  // 3. Construct RFC-822 MIME Multipart
  const boundary = `----=_NextPart_${Math.random().toString(36).substring(2)}_${Date.now()}`;
  const now = new Date();
  const dateStr = now.toUTCString();

  let eml = '';
  eml += 'MIME-Version: 1.0\r\n';
  eml += 'X-Unsent: 1\r\n'; // Triggers Outlook Compose Mode
  eml += `Date: ${dateStr}\r\n`;

  const toClean = (settings.to || '').replace(/;/g, ',').trim();
  const ccClean = (settings.cc || '').replace(/;/g, ',').trim();

  if (toClean) eml += `To: ${toClean}\r\n`;
  if (ccClean) eml += `Cc: ${ccClean}\r\n`;

  eml += `Subject: ${encodeMimeSubject(subject)}\r\n`;
  eml += `Content-Type: multipart/mixed; boundary="${boundary}"\r\n\r\n`;

  // --- PART 1: HTML BODY ---
  eml += `--${boundary}\r\n`;
  eml += 'Content-Type: text/html; charset="UTF-8"\r\n';
  eml += 'Content-Transfer-Encoding: 8bit\r\n\r\n';
  eml += `<!DOCTYPE html><html><head><meta charset="utf-8"/></head><body>${htmlBody}</body></html>\r\n\r\n`;

  // --- PART 2: ATTACHMENT 1 (Pick Workbook) ---
  eml += `--${boundary}\r\n`;
  eml += `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; name="${file1Name}"\r\n`;
  eml += `Content-Disposition: attachment; filename="${file1Name}"\r\n`;
  eml += 'Content-Transfer-Encoding: base64\r\n\r\n';
  eml += chunkBase64(b64Pick);
  eml += '\r\n';

  // --- PART 3: ATTACHMENT 2 (QR Print Workbook) ---
  eml += `--${boundary}\r\n`;
  eml += `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; name="${file2Name}"\r\n`;
  eml += `Content-Disposition: attachment; filename="${file2Name}"\r\n`;
  eml += 'Content-Transfer-Encoding: base64\r\n\r\n';
  eml += chunkBase64(b64Qr);
  eml += '\r\n';

  // End Boundary
  eml += `--${boundary}--\r\n`;

  const blob = new Blob([eml], { type: 'message/rfc822' });
  const filename = `${pkId}_AMANTE_ECOM_PICK_EMAIL_DRAFT.eml`.replace(/[\\/:*?"<>|]/g, '_');

  return { blob, filename, subject };
}

/**
 * Triggers client-side browser download / execution of .eml file.
 */
export function downloadEmlFile(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
