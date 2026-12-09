export type TemplateFormat = 'PDF' | 'DOCX';

export interface LoadedTemplate {
  fileName: string;
  format: TemplateFormat;
  bytes: Uint8Array;
  fields: string[];
  source: 'local' | 'drive';
}

export interface LoadedExcelData {
  fileName: string;
  sheetName: string;
  headers: string[];
  rows: Record<string, string>[];
  detectedEmailColumn: string | null;
  source: 'local' | 'drive';
}

export interface ValidationReport {
  format: TemplateFormat;
  totalRows: number;
  fieldCount: number;
  fields: string[];
  missingFileNameColumn: boolean;
  missingHeaders: string[];
  zeroPlaceholders: boolean;
  noDataRows: boolean;
  isValid: boolean;
}

export type MailDispatchStatus = 'idle' | 'sending' | 'drafted' | 'sent' | 'error';

export interface GeneratedFileResult {
  rowNumber: number;
  fileName: string;
  status: 'success' | 'error';
  errorMessage?: string;
  bytes?: Uint8Array;
  mimeType: string;
  rowData: Record<string, string>;
  clientEmail: string;
  mailStatus: MailDispatchStatus;
  mailError?: string;
  gmailDraftMessageId?: string;
}

export interface GenerationProgress {
  isGenerating: boolean;
  processed: number;
  total: number;
  succeeded: number;
  failed: number;
}

export interface DriveFileItem {
  id: string;
  name: string;
  mimeType: string;
  modifiedTime?: string;
  size?: string;
}
