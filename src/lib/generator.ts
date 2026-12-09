import JSZip from 'jszip';
import type {
  GeneratedFileResult,
  LoadedExcelData,
  LoadedTemplate,
  ValidationReport,
} from '../types/confirmation';
import { fillDocxRow } from './docxProcessor';
import { fillPdfRow } from './pdfProcessor';

const PDF_MIME = 'application/pdf';
const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const ZIP_MIME = 'application/zip';

/**
 * Computes the validation report comparing the loaded template fields
 * against the loaded Excel headers and rows.
 */
export function buildValidationReport(
  template: LoadedTemplate,
  excel: LoadedExcelData
): ValidationReport {
  const headerSet = new Set(excel.headers);
  const missingFileNameColumn = !headerSet.has('File_Name');
  const missingHeaders = template.fields.filter((field) => !headerSet.has(field));
  const zeroPlaceholders = template.fields.length === 0;
  const noDataRows = excel.rows.length === 0;

  const isValid =
    !missingFileNameColumn && missingHeaders.length === 0 && !noDataRows;

  return {
    format: template.format,
    totalRows: excel.rows.length,
    fieldCount: template.fields.length,
    fields: template.fields,
    missingFileNameColumn,
    missingHeaders,
    zeroPlaceholders,
    noDataRows,
    isValid,
  };
}

/**
 * Sanitizes a File_Name value by stripping \ / * ? : " < > | and trimming.
 * Falls back to Document_<rowIndex> when empty, and appends _2, _3, ... if
 * the sanitized name was already used in this batch.
 */
export function resolveUniqueFileName(
  rawFileName: string | undefined,
  rowIndex: number,
  extension: '.pdf' | '.docx',
  usedNamesLower: Set<string>
): string {
  let cleaned = (rawFileName ?? '').replace(/[\\/*?:"<>|]/g, '').trim();

  if (cleaned.toLowerCase().endsWith(extension)) {
    cleaned = cleaned.slice(0, -extension.length).trim();
  }

  const baseName = cleaned.length > 0 ? cleaned : `Document_${rowIndex}`;

  let candidate = baseName;
  let suffix = 2;
  while (usedNamesLower.has(candidate.toLowerCase())) {
    candidate = `${baseName}_${suffix}`;
    suffix += 1;
  }

  usedNamesLower.add(candidate.toLowerCase());
  return `${candidate}${extension}`;
}

/**
 * Generates one filled PDF or DOCX per Excel row in order, yielding to the
 * browser event loop on every row so the UI and progress bar stay responsive.
 * Errors on individual rows are recorded and never abort the remaining rows.
 */
export async function runBulkGeneration(
  template: LoadedTemplate,
  excel: LoadedExcelData,
  flattenPdf: boolean,
  onProgress: (info: {
    processed: number;
    total: number;
    succeeded: number;
    failed: number;
  }) => void
): Promise<GeneratedFileResult[]> {
  const extension: '.pdf' | '.docx' = template.format === 'PDF' ? '.pdf' : '.docx';
  const mimeType = template.format === 'PDF' ? PDF_MIME : DOCX_MIME;
  const total = excel.rows.length;
  const usedNamesLower = new Set<string>();
  const results: GeneratedFileResult[] = [];

  let succeeded = 0;
  let failed = 0;

  onProgress({ processed: 0, total, succeeded: 0, failed: 0 });

  for (let i = 0; i < total; i++) {
    const rowNumber = i + 1;
    const row = excel.rows[i];
    const fileName = resolveUniqueFileName(
      row['File_Name'],
      rowNumber,
      extension,
      usedNamesLower
    );
    const initialEmail = excel.detectedEmailColumn
      ? (row[excel.detectedEmailColumn] ?? '').trim()
      : '';

    try {
      const outputBytes =
        template.format === 'PDF'
          ? await fillPdfRow(template.bytes, template.fields, row, flattenPdf)
          : await fillDocxRow(template.bytes, row);

      succeeded += 1;
      results.push({
        rowNumber,
        fileName,
        status: 'success',
        bytes: outputBytes,
        mimeType,
        rowData: row,
        clientEmail: initialEmail,
        mailStatus: 'idle',
      });
    } catch (err) {
      failed += 1;
      const message =
        err instanceof Error
          ? err.message
          : 'Unexpected error while generating this document.';
      results.push({
        rowNumber,
        fileName,
        status: 'error',
        errorMessage: message,
        mimeType,
        rowData: row,
        clientEmail: initialEmail,
        mailStatus: 'idle',
      });
    }

    onProgress({
      processed: rowNumber,
      total,
      succeeded,
      failed,
    });

    // Yield to browser so progress bar and UI remain responsive
    await new Promise((resolve) => setTimeout(resolve, 0));
  }

  return results;
}

/**
 * Builds GeneratedDocuments.zip containing all successfully generated files.
 */
export async function buildZipArchive(
  results: GeneratedFileResult[]
): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const item of results) {
    if (item.status === 'success' && item.bytes) {
      zip.file(item.fileName, item.bytes);
    }
  }
  return await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

/**
 * Triggers a browser file download from raw bytes without opening popups.
 */
export function triggerBrowserDownload(
  bytes: Uint8Array,
  fileName: string,
  mimeType: string
): void {
  const blob = new Blob([new Uint8Array(bytes)], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export async function downloadAllAsZip(
  results: GeneratedFileResult[]
): Promise<void> {
  const zipBytes = await buildZipArchive(results);
  triggerBrowserDownload(zipBytes, 'GeneratedDocuments.zip', ZIP_MIME);
}
