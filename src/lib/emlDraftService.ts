/**
 * Shared RFC-822 MIME EML Draft Engine for Microsoft Outlook Classic & Modern
 * Generates RFC-822 format .eml files that trigger Outlook compose/draft mode
 * with corporate executive styling and binary attachments.
 */

export interface EmlAttachment {
  filename: string;
  contentType: string; // e.g. application/vnd.openxmlformats-officedocument.spreadsheetml.sheet or text/csv
  data: ArrayBuffer | Uint8Array | string;
}

export interface EmlDraftOptions {
  to?: string;
  cc?: string;
  bcc?: string;
  subject: string;
  htmlBody: string;
  attachments?: EmlAttachment[];
}

/**
 * Standard Corporate Email Styles for all Outlook Summary Tables
 * Refined, compact typography, subtle borders, and executive slate/navy palette.
 */
export const EMAIL_STYLES = {
  container:
    "font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Calibri,Arial,sans-serif;font-size:11.5px;color:#1e293b;line-height:1.45;",
  greeting:
    'font-size:12px;margin-bottom:14px;color:#1e293b;line-height:1.5;',
  sectionTitle:
    'font-size:11px;font-weight:700;color:#1e3a8a;text-transform:uppercase;letter-spacing:0.5px;margin-bottom:6px;',
  table:
    'border-collapse:collapse;font-size:11px;border:1px solid #cbd5e1;margin-bottom:16px;width:100%;max-width:850px;',
  tableCompact:
    'border-collapse:collapse;font-size:11px;border:1px solid #cbd5e1;margin-bottom:16px;',
  thSlate:
    'border:1px solid #cbd5e1;padding:6px 10px;background-color:#1e293b;color:#ffffff;font-weight:700;font-size:10.5px;text-transform:uppercase;letter-spacing:0.5px;text-align:center;',
  thNavy:
    'border:1px solid #cbd5e1;padding:6px 10px;background-color:#1e3a8a;color:#ffffff;font-weight:700;font-size:10.5px;text-transform:uppercase;letter-spacing:0.5px;text-align:center;',
  thSubtle:
    'border:1px solid #cbd5e1;padding:5px 8px;background-color:#f1f5f9;color:#334155;font-weight:700;font-size:10px;text-transform:uppercase;letter-spacing:0.5px;text-align:center;',
  td: 'border:1px solid #cbd5e1;padding:4.5px 9px;color:#0f172a;font-size:11px;',
  tdBold:
    'border:1px solid #cbd5e1;padding:4.5px 9px;color:#0f172a;font-size:11px;font-weight:700;',
  tdCenter:
    'border:1px solid #cbd5e1;padding:4.5px 9px;color:#0f172a;font-size:11px;text-align:center;',
  tdNum:
    'border:1px solid #cbd5e1;padding:4.5px 9px;color:#0f172a;font-size:11px;text-align:right;font-variant-numeric:tabular-nums;',
  totalRow:
    'background-color:#f1f5f9;font-weight:700;color:#0f172a;border-top:2px solid #94a3b8;',
  badgeOk:
    'display:inline-block;padding:2px 7px;border-radius:4px;font-weight:700;font-size:10px;background-color:#ecfdf5;color:#065f46;border:1px solid #a7f3d0;',
  badgeIssue:
    'display:inline-block;padding:2px 7px;border-radius:4px;font-weight:700;font-size:10px;background-color:#fff1f2;color:#9f1239;border:1px solid #fecdd3;',
  footer:
    'margin-top:18px;font-size:11px;color:#475569;line-height:1.4;',
  footerBrand: 'font-size:10px;color:#94a3b8;',
};

/**
 * Converts ArrayBuffer to Base64 safely avoiding call stack limits.
 */
export function arrayBufferToBase64(buffer: ArrayBuffer): string {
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
export function chunkBase64(b64: string): string {
  let res = '';
  for (let i = 0; i < b64.length; i += 76) {
    res += b64.substring(i, i + 76) + '\r\n';
  }
  return res;
}

/**
 * Encodes Subject header using RFC 2047 UTF-8 Base64 if needed.
 */
export function encodeMimeSubject(subject: string): string {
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
 * Assembles an RFC-822 MIME message with X-Unsent: 1 (Outlook compose draft mode).
 */
export function buildMimeEmlBlob(options: EmlDraftOptions): Blob {
  const boundary = `----=_NextPart_${Math.random().toString(36).substring(2)}_${Date.now()}`;
  const now = new Date();
  const dateStr = now.toUTCString();

  let eml = '';
  eml += 'MIME-Version: 1.0\r\n';
  eml += 'X-Unsent: 1\r\n'; // Triggers Outlook Compose Mode
  eml += `Date: ${dateStr}\r\n`;

  const toClean = (options.to || '').replace(/;/g, ',').trim();
  const ccClean = (options.cc || '').replace(/;/g, ',').trim();
  const bccClean = (options.bcc || '').replace(/;/g, ',').trim();

  if (toClean) eml += `To: ${toClean}\r\n`;
  if (ccClean) eml += `Cc: ${ccClean}\r\n`;
  if (bccClean) eml += `Bcc: ${bccClean}\r\n`;

  eml += `Subject: ${encodeMimeSubject(options.subject)}\r\n`;
  eml += `Content-Type: multipart/mixed; boundary="${boundary}"\r\n\r\n`;

  // --- PART 1: HTML BODY ---
  eml += `--${boundary}\r\n`;
  eml += 'Content-Type: text/html; charset="UTF-8"\r\n';
  eml += 'Content-Transfer-Encoding: 8bit\r\n\r\n';
  eml += `<!DOCTYPE html><html><head><meta charset="utf-8"/><title>${options.subject}</title></head><body>${options.htmlBody}</body></html>\r\n\r\n`;

  // --- ATTACHMENTS ---
  if (options.attachments && options.attachments.length > 0) {
    for (const att of options.attachments) {
      let b64 = '';
      if (typeof att.data === 'string') {
        // Base64 or plain string
        if (/^[A-Za-z0-9+/=]+$/.test(att.data.replace(/\s+/g, ''))) {
          b64 = att.data.replace(/\s+/g, '');
        } else {
          b64 = btoa(unescape(encodeURIComponent(att.data)));
        }
      } else if (att.data instanceof ArrayBuffer) {
        b64 = arrayBufferToBase64(att.data);
      } else if (att.data instanceof Uint8Array) {
        b64 = arrayBufferToBase64(att.data.buffer as ArrayBuffer);
      }

      eml += `--${boundary}\r\n`;
      eml += `Content-Type: ${att.contentType}; name="${att.filename}"\r\n`;
      eml += `Content-Disposition: attachment; filename="${att.filename}"\r\n`;
      eml += 'Content-Transfer-Encoding: base64\r\n\r\n';
      eml += chunkBase64(b64);
      eml += '\r\n';
    }
  }

  eml += `--${boundary}--\r\n`;
  return new Blob([eml], { type: 'message/rfc822' });
}

/**
 * Triggers client-side browser download of .eml file.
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
