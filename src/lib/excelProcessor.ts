import * as XLSX from 'xlsx';
import type { LoadedExcelData } from '../types/confirmation';

function sanitizeCellValue(value: unknown): string {
  if (value === null || value === undefined) {
    return '';
  }
  if (typeof value === 'number' && Number.isNaN(value)) {
    return '';
  }
  const str = String(value);
  return str === 'NaN' ? '' : str;
}

const EMAIL_HEADER_CANDIDATES = new Set([
  'email',
  'email_id',
  'email id',
  'emailid',
  'client_email',
  'client email',
  'client_email_id',
  'client email id',
  'mail',
  'mail_id',
  'mail id',
  'e-mail',
  'e-mail_id',
  'e-mail id',
  'email_address',
  'email address',
  'party_email',
  'party email',
]);

export function detectEmailHeader(headers: string[]): string | null {
  for (const header of headers) {
    if (EMAIL_HEADER_CANDIDATES.has(header.toLowerCase().trim())) {
      return header;
    }
  }
  return null;
}

/**
 * Reads the first sheet of an Excel (.xlsx / .xls) file using SheetJS,
 * trims header names, converts all cell values to strings, and replaces
 * null, undefined, and NaN with empty strings.
 */
export function parseExcelBytes(
  bytes: Uint8Array,
  fileName: string,
  source: 'local' | 'drive' = 'local'
): LoadedExcelData {
  try {
    const workbook = XLSX.read(bytes, { type: 'array' });
    if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
      throw new Error('The Excel workbook contains no worksheets.');
    }

    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];
    if (!worksheet) {
      throw new Error('Could not read the first worksheet in the Excel file.');
    }

    const matrix = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      defval: '',
      raw: false,
    });

    if (matrix.length === 0) {
      return {
        fileName,
        sheetName: firstSheetName,
        headers: [],
        rows: [],
        detectedEmailColumn: null,
        source,
      };
    }

    const rawHeaderRow = matrix[0] ?? [];
    const headerEntries: Array<{ index: number; name: string }> = [];
    const headers: string[] = [];

    for (let colIdx = 0; colIdx < rawHeaderRow.length; colIdx++) {
      const trimmed = sanitizeCellValue(rawHeaderRow[colIdx]).trim();
      if (trimmed.length > 0) {
        headerEntries.push({ index: colIdx, name: trimmed });
        headers.push(trimmed);
      }
    }

    const rows: Record<string, string>[] = [];
    for (let rowIdx = 1; rowIdx < matrix.length; rowIdx++) {
      const rawRow = matrix[rowIdx] ?? [];
      const rowObj: Record<string, string> = {};
      let hasAnyValue = false;

      for (const { index, name } of headerEntries) {
        const strVal = sanitizeCellValue(rawRow[index]);
        if (strVal.trim().length > 0) {
          hasAnyValue = true;
        }
        rowObj[name] = strVal;
      }

      if (hasAnyValue) {
        rows.push(rowObj);
      }
    }

    return {
      fileName,
      sheetName: firstSheetName,
      headers,
      rows,
      detectedEmailColumn: detectEmailHeader(headers),
      source,
    };
  } catch (err) {
    if (err instanceof Error && err.message.startsWith('The Excel workbook')) {
      throw err;
    }
    const detail = err instanceof Error ? err.message : 'Unknown spreadsheet error';
    throw new Error(
      `Could not read Excel file. Ensure it is a valid .xlsx or .xls workbook. (${detail})`
    );
  }
}

/**
 * Generates an .xlsx workbook whose header row is exactly the detected
 * template field names plus File_Name and Email_ID columns, followed by
 * one blank data row, and triggers a browser download.
 */
export function downloadSampleExcel(templateFields: string[], templateFileName?: string): void {
  const headers = [...templateFields];
  if (!headers.includes('File_Name')) {
    headers.push('File_Name');
  }
  if (!detectEmailHeader(headers)) {
    headers.push('Email_ID');
  }

  const blankRow = headers.map(() => '');
  const sheetData = [headers, blankRow];

  const worksheet = XLSX.utils.aoa_to_sheet(sheetData);
  worksheet['!cols'] = headers.map((header) => ({
    wch: Math.max(header.length + 4, 18),
  }));

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'ConfirmationData');

  const arrayBuffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  const blob = new Blob([arrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  const baseName = templateFileName
    ? templateFileName.replace(/\.(docx|pdf)$/i, '').replace(/[\\/*?:"<>|]/g, '').trim()
    : 'Sample';
  const downloadName = `${baseName || 'Sample'}_SampleData.xlsx`;

  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = downloadName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
