import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import {
  AuthorizationLetterData,
  generateRiderAuthorizationPdf,
} from './pdfLetterGenerator';

// ============================================================================
// EFL OTHER — Rider (Manpower) Authorization Engine
// Parses Manpower Excel sheets, formats monthly date ranges, and exports
// user-wise PDF letters individually or bundled into a ZIP archive.
// ============================================================================

export interface RiderManpowerRecord {
  id: string;
  rowNumber: number;
  fullName: string;
  designation: string;
  employeeNic: string;
  supplier: string;
  isValid: boolean;
  validationIssue?: string;
}

export type DateDisplayFormat =
  | 'bracket_mdy'  // [10/29/2026] (exact match to official template)
  | 'plain_mdy'    // 10/29/2026
  | 'bracket_dmy'  // [29/10/2026]
  | 'plain_dmy';   // 29/10/2026

export type ZipLayoutMode =
  | 'flat'          // All user PDFs directly in ZIP root
  | 'by-supplier'   // Grouped into folders by Supplier name
  | 'user-folders'; // Individual folder per user inside ZIP

export interface LetterTemplateOptions {
  validFrom: string; // YYYY-MM-DD
  validTo: string;   // YYYY-MM-DD
  dateFormat: DateDisplayFormat;
  title: string;
  companyName: string;
  signatoryName: string;
  signatoryTitle: string;
  zipLayout: ZipLayoutMode;
}

export interface ParsedManpowerResult {
  sheetNames: string[];
  activeSheet: string;
  headerRowIndex: number;
  detectedColumns: {
    fullName: string;
    designation: string;
    employeeNic: string;
    supplier: string;
  };
  records: RiderManpowerRecord[];
  suppliers: string[];
}

export const DEFAULT_LETTER_OPTIONS: LetterTemplateOptions = {
  validFrom: getTodayIsoDate(),
  validTo: addOneMonthIsoDate(getTodayIsoDate()),
  dateFormat: 'bracket_mdy',
  title: 'Temporary Authorization for Rider (Manpower) - Valid for One Month Only',
  companyName: 'Logistics Park (Pvt) Limited',
  signatoryName: 'Janitha Adikari',
  signatoryTitle: 'Senior Manager - System Support',
  zipLayout: 'flat',
};

export function getTodayIsoDate(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/**
 * Adds exactly 1 calendar month to a YYYY-MM-DD date string
 * (e.g., 2026-10-29 -> 2026-11-29; handles end-of-month clamping cleanly).
 */
export function addOneMonthIsoDate(isoDate: string): string {
  const parts = isoDate.split('-').map(Number);
  if (parts.length !== 3 || parts.some((n) => Number.isNaN(n))) {
    return getTodayIsoDate();
  }
  const [year, month, day] = parts;
  // Target month (0-based): current month (1-based) becomes next month's 0-based index
  const targetYear = month === 12 ? year + 1 : year;
  const targetMonthIndex = month === 12 ? 0 : month; // 0-based
  const lastDayOfTargetMonth = new Date(targetYear, targetMonthIndex + 1, 0).getDate();
  const clampedDay = Math.min(day, lastDayOfTargetMonth);

  const y = String(targetYear);
  const m = String(targetMonthIndex + 1).padStart(2, '0');
  const d = String(clampedDay).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/**
 * Formats YYYY-MM-DD according to selected display format.
 */
export function formatAuthorizationDate(isoDate: string, format: DateDisplayFormat): string {
  if (!isoDate) return '';
  const parts = isoDate.split('-');
  if (parts.length !== 3) return isoDate;
  const [yyyy, mm, dd] = parts;

  switch (format) {
    case 'bracket_mdy':
      return `[${mm}/${dd}/${yyyy}]`;
    case 'plain_mdy':
      return `${mm}/${dd}/${yyyy}`;
    case 'bracket_dmy':
      return `[${dd}/${mm}/${yyyy}]`;
    case 'plain_dmy':
      return `${dd}/${mm}/${yyyy}`;
    default:
      return `[${mm}/${dd}/${yyyy}]`;
  }
}

/**
 * Safely converts an Excel cell value to a clean string without scientific notation
 * for 12-digit numeric NICs (e.g., 200230202503).
 */
function cellToCleanString(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return '';
    return Number.isInteger(value) ? value.toFixed(0) : String(value).trim();
  }
  if (value instanceof Date) {
    const y = value.getFullYear();
    const m = String(value.getMonth() + 1).padStart(2, '0');
    const d = String(value.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  return String(value).replace(/\s+/g, ' ').trim();
}

function normalizeHeader(raw: string): string {
  return raw
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

/**
 * Parses an uploaded Excel/CSV file (or specific sheet) into RiderManpowerRecord rows.
 * Handles header typos such as "FULLL NAME(MP)" as well as standard variations.
 */
export async function parseManpowerExcelFile(
  file: File,
  preferredSheetName?: string
): Promise<ParsedManpowerResult> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', raw: true });
  const sheetNames = workbook.SheetNames || [];

  if (sheetNames.length === 0) {
    throw new Error('Uploaded Excel file contains no worksheets.');
  }

  const activeSheet =
    preferredSheetName && sheetNames.includes(preferredSheetName)
      ? preferredSheetName
      : sheetNames[0];

  const worksheet = workbook.Sheets[activeSheet];
  const rawRows: unknown[][] = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: true,
    defval: '',
  });

  if (rawRows.length === 0) {
    throw new Error(`Worksheet "${activeSheet}" is empty.`);
  }

  // Locate header row within the first 10 rows
  let headerRowIndex = 0;
  let colName = -1;
  let colDesig = -1;
  let colNic = -1;
  let colSupplier = -1;

  const scanLimit = Math.min(rawRows.length, 10);
  for (let r = 0; r < scanLimit; r++) {
    const row = rawRows[r] || [];
    let foundName = -1;
    let foundDesig = -1;
    let foundNic = -1;
    let foundSup = -1;

    for (let c = 0; c < row.length; c++) {
      const norm = normalizeHeader(cellToCleanString(row[c]));
      if (!norm) continue;

      if (
        foundName === -1 &&
        (norm.includes('FULLNAME') ||
          norm.includes('FULLLNAME') ||
          norm.includes('EMPLOYEENAME') ||
          norm.includes('RIDERNAME') ||
          norm.includes('NAMEMP') ||
          norm === 'NAME')
      ) {
        foundName = c;
      } else if (
        foundDesig === -1 &&
        (norm.includes('DESIGNATION') ||
          norm.includes('DESIG') ||
          norm.includes('POSITION') ||
          norm.includes('JOBTITLE') ||
          norm.includes('ROLE'))
      ) {
        foundDesig = c;
      } else if (
        foundNic === -1 &&
        (norm.includes('EMPLOYEENIC') ||
          norm.includes('NIC') ||
          norm.includes('NATIONALID') ||
          norm === 'IDNO')
      ) {
        foundNic = c;
      } else if (
        foundSup === -1 &&
        (norm.includes('SUPPLIER') ||
          norm.includes('VENDOR') ||
          norm.includes('AGENCY') ||
          norm.includes('MANPOWER'))
      ) {
        foundSup = c;
      }
    }

    const matchCount = [foundName, foundDesig, foundNic, foundSup].filter((i) => i !== -1).length;
    if (matchCount >= 2) {
      headerRowIndex = r;
      colName = foundName;
      colDesig = foundDesig;
      colNic = foundNic;
      colSupplier = foundSup;
      break;
    }
  }

  // Fallback to columns A, B, C, D if headers didn't match standard keywords
  if (colName === -1) colName = 0;
  if (colDesig === -1) colDesig = 1;
  if (colNic === -1) colNic = 2;
  if (colSupplier === -1) colSupplier = 3;

  const headerRow = rawRows[headerRowIndex] || [];
  const detectedColumns = {
    fullName: cellToCleanString(headerRow[colName]) || 'Column A (Full Name)',
    designation: cellToCleanString(headerRow[colDesig]) || 'Column B (Designation)',
    employeeNic: cellToCleanString(headerRow[colNic]) || 'Column C (Employee NIC)',
    supplier: cellToCleanString(headerRow[colSupplier]) || 'Column D (Supplier)',
  };

  const records: RiderManpowerRecord[] = [];
  const supplierSet = new Set<string>();

  for (let r = headerRowIndex + 1; r < rawRows.length; r++) {
    const row = rawRows[r] || [];
    const fullName = cellToCleanString(row[colName]);
    const designation = cellToCleanString(row[colDesig]);
    const employeeNic = cellToCleanString(row[colNic]);
    const supplier = cellToCleanString(row[colSupplier]);

    // Skip completely empty rows
    if (!fullName && !designation && !employeeNic && !supplier) {
      continue;
    }

    const missing: string[] = [];
    if (!fullName) missing.push('Full Name');
    if (!employeeNic) missing.push('Employee NIC');

    if (supplier) {
      supplierSet.add(supplier);
    }

    records.push({
      id: `row-${r + 1}-${employeeNic || 'no-nic'}`,
      rowNumber: r + 1,
      fullName,
      designation,
      employeeNic,
      supplier,
      isValid: missing.length === 0,
      validationIssue: missing.length > 0 ? `Missing ${missing.join(' & ')}` : undefined,
    });
  }

  return {
    sheetNames,
    activeSheet,
    headerRowIndex,
    detectedColumns,
    records,
    suppliers: Array.from(supplierSet).sort((a, b) => a.localeCompare(b)),
  };
}

/**
 * Sanitizes a name/NIC string for cross-platform safe ZIP/PDF filenames.
 */
export function sanitizeFilenameSegment(input: string, fallback = 'UNKNOWN'): string {
  const cleaned = String(input ?? '')
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/\.+$/, '');
  return cleaned || fallback;
}

export function buildLetterDataForRecord(
  record: RiderManpowerRecord,
  options: LetterTemplateOptions
): AuthorizationLetterData {
  return {
    fullName: record.fullName,
    designation: record.designation,
    employeeNic: record.employeeNic,
    supplier: record.supplier,
    validFromFormatted: formatAuthorizationDate(options.validFrom, options.dateFormat),
    validToFormatted: formatAuthorizationDate(options.validTo, options.dateFormat),
    title: options.title,
    companyName: options.companyName,
    signatoryName: options.signatoryName,
    signatoryTitle: options.signatoryTitle,
  };
}

function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Generates and downloads a single user's PDF authorization letter.
 */
export function downloadSingleRiderPdf(
  record: RiderManpowerRecord,
  options: LetterTemplateOptions
): void {
  const pdfBytes = generateRiderAuthorizationPdf(buildLetterDataForRecord(record, options));
  const safeName = sanitizeFilenameSegment(record.fullName, `Row_${record.rowNumber}`);
  const safeNic = sanitizeFilenameSegment(record.employeeNic, '');
  const filename = safeNic ? `${safeName} - ${safeNic}.pdf` : `${safeName}.pdf`;
  const blob = new Blob([pdfBytes.buffer as ArrayBuffer], { type: 'application/pdf' });
  triggerBlobDownload(blob, filename);
}

/**
 * Generates individual PDFs for all selected users and downloads them inside a single ZIP archive.
 * Automatically disambiguates duplicate names by appending NIC (and numeric suffix if needed).
 */
export async function exportRiderAuthorizationsZip(
  records: RiderManpowerRecord[],
  options: LetterTemplateOptions,
  onProgress?: (current: number, total: number) => void
): Promise<{ totalGenerated: number; zipFilename: string }> {
  if (records.length === 0) {
    throw new Error('No employees selected for PDF generation.');
  }

  const zip = new JSZip();
  const usedPaths = new Map<string, number>();

  // Detect duplicate Full Names so filenames are clean and collision-free
  const nameCounts = new Map<string, number>();
  for (const r of records) {
    const key = sanitizeFilenameSegment(r.fullName, 'UNKNOWN').toUpperCase();
    nameCounts.set(key, (nameCounts.get(key) || 0) + 1);
  }

  const makeUniquePath = (baseDir: string, baseFileName: string, ext: string): string => {
    const prefix = baseDir ? `${baseDir}/` : '';
    const candidate = `${prefix}${baseFileName}${ext}`;
    const lowerKey = candidate.toLowerCase();
    const count = usedPaths.get(lowerKey) || 0;
    usedPaths.set(lowerKey, count + 1);
    if (count === 0) return candidate;
    return `${prefix}${baseFileName}_${count + 1}${ext}`;
  };

  for (let i = 0; i < records.length; i++) {
    const rec = records[i];
    const pdfBytes = generateRiderAuthorizationPdf(buildLetterDataForRecord(rec, options));

    const safeName = sanitizeFilenameSegment(rec.fullName, `Row_${rec.rowNumber}`);
    const safeNic = sanitizeFilenameSegment(rec.employeeNic, '');
    const safeSupplier = sanitizeFilenameSegment(rec.supplier, 'UNASSIGNED');

    const baseLabel = safeNic ? `${safeName} - ${safeNic}` : safeName;

    let zipPath: string;
    if (options.zipLayout === 'by-supplier') {
      zipPath = makeUniquePath(safeSupplier, baseLabel, '.pdf');
    } else if (options.zipLayout === 'user-folders') {
      zipPath = makeUniquePath(baseLabel, baseLabel, '.pdf');
    } else {
      zipPath = makeUniquePath('', baseLabel, '.pdf');
    }

    zip.file(zipPath, pdfBytes);

    if (onProgress && (i % 10 === 0 || i === records.length - 1)) {
      onProgress(i + 1, records.length);
    }
  }

  const zipBlob = await zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const fromSlug = options.validFrom || 'START';
  const toSlug = options.validTo || 'END';
  const zipFilename = `EFL_OTHER_Rider_Authorizations_${fromSlug}_to_${toSlug}.zip`;
  triggerBlobDownload(zipBlob, zipFilename);

  return {
    totalGenerated: records.length,
    zipFilename,
  };
}

/**
 * Downloads a ready-to-use Excel template matching the exact expected columns.
 */
export function downloadManpowerSampleTemplate(): void {
  const sampleRows = [
    ['FULLL NAME(MP)', 'DESIGNATION', 'EMPLOYEE NIC', 'SUPPLIER'],
    ['K DAYABARAM', 'DATA ENTRY (4 YRS)', '199924210220', 'EXIM'],
    ['J M LAKSHAN JAYASEKARA', 'DATA ENTRY (1 YRS)', '200230202503', 'DILIGENT'],
    ['S.A.A.S.SAMARATHUNGA', 'DATA ENTRY (4 YRS)', '200059202130', 'TASMA'],
    ['JANITH DILSHAN', 'SYSTEMOPERATOR(1)', '200008901814', 'DHARMASIRI'],
  ];

  const ws = XLSX.utils.aoa_to_sheet(sampleRows);
  ws['!cols'] = [{ wch: 30 }, { wch: 24 }, { wch: 18 }, { wch: 16 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Manpower');
  XLSX.writeFile(wb, 'EFL_OTHER_Manpower_Template.xlsx');
}
