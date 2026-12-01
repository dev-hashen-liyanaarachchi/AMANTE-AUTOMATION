// ============================================================================
// Pure-TypeScript PDF 1.4 Vector Letter Generator
// Generates exact, crisp, searchable A4 PDF letters matching:
// "Temporary Authorization for Rider (Manpower) - Valid for One Month Only"
// Zero external dependencies — uses PDF Standard Type1 Helvetica & Helvetica-Bold
// ============================================================================

export interface AuthorizationLetterData {
  fullName: string;
  designation: string;
  employeeNic: string;
  supplier: string;
  validFromFormatted: string; // e.g. "[10/29/2026]"
  validToFormatted: string;   // e.g. "[11/29/2026]"
  title?: string;
  companyName?: string;
  signatoryName?: string;
  signatoryTitle?: string;
}

// Standard Adobe AFM glyph widths (1/1000 em) for Helvetica (ASCII 32..126)
const HELVETICA_WIDTHS: Record<number, number> = {
  32: 278, 33: 278, 34: 355, 35: 556, 36: 556, 37: 889, 38: 667, 39: 191,
  40: 333, 41: 333, 42: 389, 43: 584, 44: 278, 45: 333, 46: 278, 47: 278,
  48: 556, 49: 556, 50: 556, 51: 556, 52: 556, 53: 556, 54: 556, 55: 556,
  56: 556, 57: 556, 58: 278, 59: 278, 60: 584, 61: 584, 62: 584, 63: 556,
  64: 1015, 65: 667, 66: 667, 67: 722, 68: 722, 69: 667, 70: 611, 71: 778,
  72: 722, 73: 278, 74: 500, 75: 667, 76: 556, 77: 833, 78: 722, 79: 778,
  80: 667, 81: 778, 82: 722, 83: 667, 84: 611, 85: 722, 86: 667, 87: 944,
  88: 667, 89: 667, 90: 611, 91: 278, 92: 278, 93: 278, 94: 469, 95: 556,
  96: 333, 97: 556, 98: 556, 99: 500, 100: 556, 101: 556, 102: 278, 103: 556,
  104: 556, 105: 222, 106: 222, 107: 500, 108: 222, 109: 833, 110: 556, 111: 556,
  112: 556, 113: 556, 114: 333, 115: 500, 116: 278, 117: 556, 118: 500, 119: 722,
  120: 500, 121: 500, 122: 500, 123: 334, 124: 260, 125: 334, 126: 584,
  0x2022: 350, // bullet
};

// Standard Adobe AFM glyph widths (1/1000 em) for Helvetica-Bold (ASCII 32..126)
const HELVETICA_BOLD_WIDTHS: Record<number, number> = {
  32: 278, 33: 333, 34: 474, 35: 556, 36: 556, 37: 889, 38: 722, 39: 238,
  40: 333, 41: 333, 42: 389, 43: 584, 44: 278, 45: 333, 46: 278, 47: 278,
  48: 556, 49: 556, 50: 556, 51: 556, 52: 556, 53: 556, 54: 556, 55: 556,
  56: 556, 57: 556, 58: 333, 59: 333, 60: 584, 61: 584, 62: 584, 63: 611,
  64: 975, 65: 722, 66: 722, 67: 722, 68: 722, 69: 667, 70: 611, 71: 778,
  72: 722, 73: 278, 74: 556, 75: 722, 76: 611, 77: 833, 78: 722, 79: 778,
  80: 667, 81: 778, 82: 722, 83: 667, 84: 611, 85: 722, 86: 667, 87: 944,
  88: 667, 89: 667, 90: 611, 91: 333, 92: 278, 93: 333, 94: 584, 95: 556,
  96: 333, 97: 556, 98: 611, 99: 556, 100: 611, 101: 556, 102: 333, 103: 611,
  104: 611, 105: 278, 106: 278, 107: 556, 108: 278, 109: 889, 110: 611, 111: 611,
  112: 611, 113: 611, 114: 389, 115: 556, 116: 333, 117: 611, 118: 556, 119: 778,
  120: 556, 121: 556, 122: 500, 123: 389, 124: 280, 125: 389, 126: 584,
  0x2022: 350, // bullet
};

const WIN_ANSI_MAP: Record<number, number> = {
  0x20ac: 0x80, // €
  0x201a: 0x82, // ‚
  0x0192: 0x83, // ƒ
  0x201e: 0x84, // „
  0x2026: 0x85, // …
  0x2020: 0x86, // †
  0x2021: 0x87, // ‡
  0x02c6: 0x88, // ˆ
  0x2030: 0x89, // ‰
  0x0160: 0x8a, // Š
  0x2039: 0x8b, // ‹
  0x0152: 0x8c, // Œ
  0x017d: 0x8e, // Ž
  0x2018: 0x91, // ‘
  0x2019: 0x92, // ’
  0x201c: 0x93, // “
  0x201d: 0x94, // ”
  0x2022: 0x95, // •
  0x2013: 0x96, // –
  0x2014: 0x97, // —
  0x02dc: 0x98, // ˜
  0x2122: 0x99, // ™
  0x0161: 0x9a, // š
  0x203a: 0x9b, // ›
  0x0153: 0x9c, // œ
  0x017e: 0x9e, // ž
  0x0178: 0x9f, // Ÿ
  0x00a0: 0x20, // NBSP -> space
};

function sanitizeText(input: string): string {
  return String(input ?? '')
    .replace(/\r\n|\r|\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function measureText(text: string, fontSize: number, bold: boolean): number {
  const table = bold ? HELVETICA_BOLD_WIDTHS : HELVETICA_WIDTHS;
  let total = 0;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    const w = table[code] ?? 556;
    total += w;
  }
  return (total / 1000) * fontSize;
}

function wrapText(text: string, maxWidth: number, fontSize: number, bold: boolean): string[] {
  const cleaned = sanitizeText(text);
  if (!cleaned) return [''];
  const words = cleaned.split(' ');
  const lines: string[] = [];
  let current = '';

  for (const word of words) {
    const candidate = current ? `${current} ${word}` : word;
    if (measureText(candidate, fontSize, bold) <= maxWidth) {
      current = candidate;
    } else {
      if (current) {
        lines.push(current);
      }
      // If a single word is wider than maxWidth, break it safely
      if (measureText(word, fontSize, bold) > maxWidth) {
        let chunk = '';
        for (let i = 0; i < word.length; i++) {
          const ch = word[i];
          if (chunk && measureText(chunk + ch, fontSize, bold) > maxWidth) {
            lines.push(chunk);
            chunk = ch;
          } else {
            chunk += ch;
          }
        }
        current = chunk;
      } else {
        current = word;
      }
    }
  }
  if (current) lines.push(current);
  return lines;
}

function encodePdfLiteral(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    let byte: number;
    if (code >= 0x20 && code <= 0x7e) {
      byte = code;
    } else if (WIN_ANSI_MAP[code] !== undefined) {
      byte = WIN_ANSI_MAP[code];
    } else if (code >= 0xa1 && code <= 0xff) {
      byte = code;
    } else {
      byte = 0x3f; // '?'
    }

    if (byte === 0x5c) {
      out += '\\\\';
    } else if (byte === 0x28) {
      out += '\\(';
    } else if (byte === 0x29) {
      out += '\\)';
    } else if (byte < 0x20 || byte > 0x7e) {
      out += '\\' + byte.toString(8).padStart(3, '0');
    } else {
      out += String.fromCharCode(byte);
    }
  }
  return out;
}

function fmtNum(n: number): string {
  return Number.isInteger(n) ? String(n) : n.toFixed(2);
}

function stringToBytes(str: string): Uint8Array {
  const bytes = new Uint8Array(str.length);
  for (let i = 0; i < str.length; i++) {
    bytes[i] = str.charCodeAt(i) & 0xff;
  }
  return bytes;
}

function formatPdfDate(d: Date): string {
  const yyyy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const hh = String(d.getUTCHours()).padStart(2, '0');
  const mi = String(d.getUTCMinutes()).padStart(2, '0');
  const ss = String(d.getUTCSeconds()).padStart(2, '0');
  return `D:${yyyy}${mm}${dd}${hh}${mi}${ss}Z`;
}

/**
 * Generates a single A4 PDF byte buffer for one Temporary Authorization Letter,
 * matching the exact typography, wording, bullet format, and spacing of the official template.
 */
export function generateRiderAuthorizationPdf(data: AuthorizationLetterData): Uint8Array {
  // A4 dimensions in PDF points (72 pt = 1 inch)
  const PAGE_W = 595.28;
  const PAGE_H = 841.89;
  const MARGIN_X = 52;
  const CONTENT_W = PAGE_W - MARGIN_X * 2; // 491.28 pt
  const BULLET_INDENT = 16;

  const title =
    sanitizeText(data.title || '') ||
    'Temporary Authorization for Rider (Manpower) - Valid for One Month Only';
  const companyName = sanitizeText(data.companyName || '') || 'Logistics Park (Pvt) Limited';
  const signatoryName = sanitizeText(data.signatoryName || '') || 'Janitha Adikari';
  const signatoryTitle =
    sanitizeText(data.signatoryTitle || '') || 'Senior Manager - System Support';

  const fullName = sanitizeText(data.fullName);
  const designation = sanitizeText(data.designation);
  const employeeNic = sanitizeText(data.employeeNic);
  const supplier = sanitizeText(data.supplier);
  const validFrom = sanitizeText(data.validFromFormatted);
  const validTo = sanitizeText(data.validToFormatted);

  const ops: string[] = [];
  // Crisp dark charcoal-black ink (matches rendered document)
  ops.push('0.08 0.08 0.08 rg');

  let y = PAGE_H - 68; // Top margin ~68pt

  const drawText = (
    text: string,
    x: number,
    yPos: number,
    fontSize: number,
    bold: boolean
  ) => {
    const fontKey = bold ? '/F2' : '/F1';
    ops.push(
      `BT ${fontKey} ${fmtNum(fontSize)} Tf 1 0 0 1 ${fmtNum(x)} ${fmtNum(yPos)} Tm (${encodePdfLiteral(
        text
      )}) Tj ET`
    );
  };

  // 1. Document Title (Bold, 14pt)
  const titleSize = 14;
  const titleLines = wrapText(title, CONTENT_W, titleSize, true);
  for (const line of titleLines) {
    drawText(line, MARGIN_X, y, titleSize, true);
    y -= 20;
  }

  // Space after title
  y -= 24;

  // 2. Salutation
  const bodySize = 10.5;
  const bodyLeading = 16.5;
  drawText('Dear Sir/Madam,', MARGIN_X, y, bodySize, false);
  y -= 24;

  // 3. Opening Paragraph
  const introText = `This is to certify that the following person is currently working with ${companyName} and is authorized to pass through the security checkpoint for official duties:`;
  const introLines = wrapText(introText, CONTENT_W, bodySize, false);
  for (const line of introLines) {
    drawText(line, MARGIN_X, y, bodySize, false);
    y -= bodyLeading;
  }

  // Space before bullet list
  y -= 14;

  // 4. Bullet Items (• Bold Label: Regular Value)
  const bullets: { label: string; value: string }[] = [
    { label: 'Full Name:', value: fullName },
    { label: 'Designation:', value: designation },
    { label: 'Employee NIC:', value: employeeNic },
    { label: 'Supplier:', value: supplier },
    {
      label: 'Validity:',
      value: `This authorization letter is valid only for one month, from ${validFrom} to ${validTo}.`,
    },
  ];

  const bulletX = MARGIN_X + BULLET_INDENT;
  const bulletPrefix = '\u2022 ';
  const bulletPrefixWidth = measureText(bulletPrefix, bodySize, true);

  for (const item of bullets) {
    const boldPrefix = `${bulletPrefix}${item.label} `;
    const boldPrefixWidth = measureText(boldPrefix, bodySize, true);
    const firstLineMaxW = Math.max(120, MARGIN_X + CONTENT_W - (bulletX + boldPrefixWidth));
    const contX = bulletX + bulletPrefixWidth;
    const contMaxW = MARGIN_X + CONTENT_W - contX;

    // Wrap value cleanly: first segment fits next to bold label, overflow wraps aligned under label
    const valueWords = sanitizeText(item.value).split(' ');
    let firstLineVal = '';
    let idx = 0;
    while (idx < valueWords.length) {
      const candidate = firstLineVal ? `${firstLineVal} ${valueWords[idx]}` : valueWords[idx];
      if (measureText(candidate, bodySize, false) <= firstLineMaxW || !firstLineVal) {
        firstLineVal = candidate;
        idx++;
      } else {
        break;
      }
    }

    // Emit bullet + bold label + first value segment in one BT/ET block for exact native kerning & spacing
    ops.push(
      `BT 1 0 0 1 ${fmtNum(bulletX)} ${fmtNum(y)} Tm /F2 ${fmtNum(
        bodySize
      )} Tf (${encodePdfLiteral(boldPrefix)}) Tj /F1 ${fmtNum(
        bodySize
      )} Tf (${encodePdfLiteral(firstLineVal)}) Tj ET`
    );
    y -= 21;

    if (idx < valueWords.length) {
      const remaining = valueWords.slice(idx).join(' ');
      const extraLines = wrapText(remaining, contMaxW, bodySize, false);
      // Adjust vertical gap slightly tighter for wrapped continuation lines
      y += 5;
      for (const extra of extraLines) {
        drawText(extra, contX, y, bodySize, false);
        y -= bodyLeading;
      }
      y -= 5;
    }
  }

  // Space after bullet list
  y -= 12;

  // 5. Expiry Notice
  const expiryText =
    'After the expiry date, this letter will no longer be valid, and fresh authorization will be required.';
  const expiryLines = wrapText(expiryText, CONTENT_W, bodySize, false);
  for (const line of expiryLines) {
    drawText(line, MARGIN_X, y, bodySize, false);
    y -= bodyLeading;
  }

  y -= 10;

  // 6. Thank you line
  drawText('Thank you for your cooperation.', MARGIN_X, y, bodySize, false);

  // Space before signature block
  y -= 48;

  // 7. Sign-off & Signatory
  drawText('Yours sincerely,', MARGIN_X, y, bodySize, false);
  y -= 24;

  drawText(signatoryName, MARGIN_X, y, bodySize, true);
  y -= 22;

  drawText(signatoryTitle, MARGIN_X, y, bodySize, false);
  y -= 22;

  drawText(companyName, MARGIN_X, y, bodySize, false);

  // Assemble PDF stream & objects
  const streamContent = ops.join('\n') + '\n';
  const streamBytes = stringToBytes(streamContent);

  const infoTitle = encodePdfLiteral(`Temporary Authorization - ${fullName || 'Rider'}`);
  const infoAuthor = encodePdfLiteral(signatoryName);
  const infoCreator = encodePdfLiteral('EFL 3PL Automation Portal');
  const creationDate = formatPdfDate(new Date());

  const objects: string[] = [
    `1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n`,
    `2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n`,
    `3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fmtNum(PAGE_W)} ${fmtNum(
      PAGE_H
    )}] /Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >>\nendobj\n`,
    `4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n`,
    `5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>\nendobj\n`,
    `6 0 obj\n<< /Length ${streamBytes.length} >>\nstream\n${streamContent}endstream\nendobj\n`,
    `7 0 obj\n<< /Title (${infoTitle}) /Author (${infoAuthor}) /Creator (${infoCreator}) /CreationDate (${creationDate}) >>\nendobj\n`,
  ];

  // Build full PDF binary string with exact byte offsets
  const header = '%PDF-1.4\n%\xE2\xE3\xCF\xD3\n';
  const chunks: string[] = [header];
  const offsets: number[] = [0]; // object 0
  let byteOffset = header.length;

  for (const obj of objects) {
    offsets.push(byteOffset);
    chunks.push(obj);
    byteOffset += obj.length;
  }

  const xrefOffset = byteOffset;
  let xref = `xref\n0 ${objects.length + 1}\n`;
  xref += '0000000000 65535 f \n';
  for (let i = 1; i <= objects.length; i++) {
    xref += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }

  const trailer = `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R /Info 7 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`;
  chunks.push(xref, trailer);

  return stringToBytes(chunks.join(''));
}
