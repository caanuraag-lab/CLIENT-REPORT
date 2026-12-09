import { useEffect, useMemo, useRef, useState, type ChangeEvent } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertTriangle,
  Archive,
  CheckCircle2,
  CloudUpload,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FolderUp,
  HardDrive,
  Loader2,
  LogOut,
  Mail,
  Play,
  Send,
  Upload,
  XCircle,
} from 'lucide-react';
import type {
  DriveFileItem,
  GeneratedFileResult,
  GenerationProgress,
  LoadedExcelData,
  LoadedTemplate,
  TemplateFormat,
} from './types/confirmation';
import { extractPdfFields } from './lib/pdfProcessor';
import { extractDocxFields } from './lib/docxProcessor';
import { downloadSampleExcel, parseExcelBytes } from './lib/excelProcessor';
import {
  buildValidationReport,
  buildZipArchive,
  downloadAllAsZip,
  runBulkGeneration,
  triggerBrowserDownload,
} from './lib/generator';
import {
  createDriveFolder,
  disconnectGoogleDrive,
  downloadDriveFileBytes,
  initGoogleDriveAuth,
  signInWithGoogleDrive,
  uploadFileToDrive,
} from './lib/googleDrive';
import {
  createGmailDraftWithAttachment,
  interpolateEmailTemplate,
  isValidEmailInput,
  parseValidEmails,
  sendGmailWithAttachment,
} from './lib/gmailService';
import { DrivePickerModal } from './components/DrivePickerModal';
import {
  DriveUploadConfirmModal,
  type DriveUploadRequest,
} from './components/DriveUploadConfirmModal';
import {
  EmailDispatchConfirmModal,
  type EmailDispatchItem,
  type EmailDispatchRequest,
} from './components/EmailDispatchConfirmModal';

const LARGE_BATCH_THRESHOLD = 500;
const DEFAULT_EMAIL_SUBJECT = 'Request for External Balance Confirmation — [File_Name]';
const DEFAULT_EMAIL_BODY = `Dear Sir/Madam,

In connection with our ongoing audit, please find attached the External Confirmation letter ([File_Name]) for your review and confirmation.

Kindly verify the balance/details mentioned in the attached document and reply directly to this email with your confirmation at your earliest convenience.

Thank you for your prompt assistance.

Best regards,
Audit Team`;

function detectTemplateFormat(fileName: string): TemplateFormat | null {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.pdf')) return 'PDF';
  if (lower.endsWith('.docx')) return 'DOCX';
  return null;
}

function isExcelFileName(fileName: string): boolean {
  const lower = fileName.toLowerCase();
  return lower.endsWith('.xlsx') || lower.endsWith('.xls');
}

function GoogleLogoSvg() {
  return (
    <svg
      version="1.1"
      xmlns="http://www.w3.org/2000/svg"
      viewBox="0 0 48 48"
      className="block h-full w-full"
      aria-hidden="true"
    >
      <path
        fill="#EA4335"
        d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
      />
      <path
        fill="#4285F4"
        d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
      />
      <path
        fill="#FBBC05"
        d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
      />
      <path
        fill="#34A853"
        d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
      />
      <path fill="none" d="M0 0h48v48H0z" />
    </svg>
  );
}

export default function App() {
  const templateInputRef = useRef<HTMLInputElement | null>(null);
  const excelInputRef = useRef<HTMLInputElement | null>(null);

  // Step 1: Template state
  const [template, setTemplate] = useState<LoadedTemplate | null>(null);
  const [templateLoading, setTemplateLoading] = useState(false);
  const [templateError, setTemplateError] = useState<string | null>(null);

  // Step 2: Excel state
  const [excelData, setExcelData] = useState<LoadedExcelData | null>(null);
  const [excelLoading, setExcelLoading] = useState(false);
  const [excelError, setExcelError] = useState<string | null>(null);

  // Step 4: Output & Generation state
  const [flattenPdf, setFlattenPdf] = useState(true);
  const [progress, setProgress] = useState<GenerationProgress>({
    isGenerating: false,
    processed: 0,
    total: 0,
    succeeded: 0,
    failed: 0,
  });
  const [results, setResults] = useState<GeneratedFileResult[]>([]);
  const [zipDownloading, setZipDownloading] = useState(false);
  const [generationError, setGenerationError] = useState<string | null>(null);

  // Optional Google Drive integration state
  const [driveUser, setDriveUser] = useState<User | null>(null);
  const [driveConnected, setDriveConnected] = useState(false);
  const [driveSigningIn, setDriveSigningIn] = useState(false);
  const [driveAuthError, setDriveAuthError] = useState<string | null>(null);
  const [pickerKind, setPickerKind] = useState<'template' | 'excel' | null>(null);
  const [uploadRequest, setUploadRequest] = useState<DriveUploadRequest | null>(null);
  const [isUploadingToDrive, setIsUploadingToDrive] = useState(false);
  const [driveUploadProgress, setDriveUploadProgress] = useState<string | undefined>(
    undefined
  );
  const [driveUploadStatus, setDriveUploadStatus] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);

  // Client Confirmation Email Dispatch state (Gmail with attachment)
  const emailSectionRef = useRef<HTMLDivElement | null>(null);
  const [emailSubject, setEmailSubject] = useState(DEFAULT_EMAIL_SUBJECT);
  const [emailBody, setEmailBody] = useState(DEFAULT_EMAIL_BODY);
  const [emailDispatchRequest, setEmailDispatchRequest] =
    useState<EmailDispatchRequest | null>(null);
  const [isDispatchingEmail, setIsDispatchingEmail] = useState(false);
  const [emailDispatchProgress, setEmailDispatchProgress] = useState<string | undefined>(
    undefined
  );
  const [bulkEmailStatus, setBulkEmailStatus] = useState<{
    type: 'success' | 'error';
    message: string;
    hasDrafts?: boolean;
  } | null>(null);

  useEffect(() => {
    const unsubscribe = initGoogleDriveAuth(
      (user) => {
        setDriveUser(user);
        setDriveConnected(true);
      },
      () => {
        setDriveUser(null);
        setDriveConnected(false);
      }
    );
    return unsubscribe;
  }, []);

  const validationReport = useMemo(() => {
    if (!template || !excelData) return null;
    return buildValidationReport(template, excelData);
  }, [template, excelData]);

  const successfulResults = useMemo(
    () => results.filter((r) => r.status === 'success' && r.bytes),
    [results]
  );

  const emailReadyResults = useMemo(
    () =>
      successfulResults.filter((r) => isValidEmailInput(r.clientEmail)),
    [successfulResults]
  );

  const loadTemplateFromBytes = async (
    bytes: Uint8Array,
    fileName: string,
    source: 'local' | 'drive'
  ) => {
    setTemplateError(null);
    setGenerationError(null);
    setDriveUploadStatus(null);

    const format = detectTemplateFormat(fileName);
    if (!format) {
      setTemplate(null);
      setTemplateError(
        `Unsupported file extension for "${fileName}". Please upload a .docx or .pdf template file.`
      );
      return;
    }

    setTemplateLoading(true);
    try {
      const fields =
        format === 'PDF'
          ? await extractPdfFields(bytes)
          : await extractDocxFields(bytes);

      setTemplate({
        fileName,
        format,
        bytes,
        fields,
        source,
      });
      setResults([]);
      setProgress({
        isGenerating: false,
        processed: 0,
        total: 0,
        succeeded: 0,
        failed: 0,
      });
    } catch (err) {
      setTemplate(null);
      setTemplateError(
        err instanceof Error
          ? err.message
          : 'Could not read the selected template file.'
      );
    } finally {
      setTemplateLoading(false);
    }
  };

  const handleTemplateFileChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    // Reset input value so selecting the same file again still triggers onChange
    e.target.value = '';
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      await loadTemplateFromBytes(new Uint8Array(buffer), file.name, 'local');
    } catch {
      setTemplate(null);
      setTemplateError('Failed to read the template file from your device.');
    }
  };

  const loadExcelFromBytes = (
    bytes: Uint8Array,
    fileName: string,
    source: 'local' | 'drive'
  ) => {
    setExcelError(null);
    setGenerationError(null);
    setDriveUploadStatus(null);

    if (!isExcelFileName(fileName)) {
      setExcelData(null);
      setExcelError(
        `Unsupported file extension for "${fileName}". Please upload an .xlsx or .xls spreadsheet file.`
      );
      return;
    }

    setExcelLoading(true);
    try {
      const parsed = parseExcelBytes(bytes, fileName, source);
      setExcelData(parsed);
      setResults([]);
      setProgress({
        isGenerating: false,
        processed: 0,
        total: 0,
        succeeded: 0,
        failed: 0,
      });
    } catch (err) {
      setExcelData(null);
      setExcelError(
        err instanceof Error
          ? err.message
          : 'Could not read the selected Excel file.'
      );
    } finally {
      setExcelLoading(false);
    }
  };

  const handleExcelFileChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      loadExcelFromBytes(new Uint8Array(buffer), file.name, 'local');
    } catch {
      setExcelData(null);
      setExcelError('Failed to read the Excel file from your device.');
    }
  };

  const handleStartGeneration = async () => {
    if (!template || !excelData || !validationReport?.isValid || progress.isGenerating) {
      return;
    }

    setGenerationError(null);
    setDriveUploadStatus(null);
    setResults([]);
    setProgress({
      isGenerating: true,
      processed: 0,
      total: excelData.rows.length,
      succeeded: 0,
      failed: 0,
    });

    try {
      const generated = await runBulkGeneration(
        template,
        excelData,
        flattenPdf,
        ({ processed, total, succeeded, failed }) => {
          setProgress({
            isGenerating: processed < total,
            processed,
            total,
            succeeded,
            failed,
          });
        }
      );
      setResults(generated);
      setProgress({
        isGenerating: false,
        processed: excelData.rows.length,
        total: excelData.rows.length,
        succeeded: generated.filter((r) => r.status === 'success').length,
        failed: generated.filter((r) => r.status === 'error').length,
      });
    } catch (err) {
      setGenerationError(
        err instanceof Error
          ? err.message
          : 'An unexpected error occurred during bulk generation.'
      );
      setProgress((prev) => ({ ...prev, isGenerating: false }));
    }
  };

  const handleDownloadAllZip = async () => {
    if (successfulResults.length === 0 || zipDownloading) return;
    setZipDownloading(true);
    setGenerationError(null);
    try {
      await downloadAllAsZip(successfulResults);
    } catch (err) {
      setGenerationError(
        err instanceof Error
          ? err.message
          : 'Could not build the ZIP archive in your browser.'
      );
    } finally {
      setZipDownloading(false);
    }
  };

  const handleDownloadSingleFile = (item: GeneratedFileResult) => {
    if (item.status !== 'success' || !item.bytes) return;
    triggerBrowserDownload(item.bytes, item.fileName, item.mimeType);
  };

  const handleGoogleSignIn = async () => {
    setDriveSigningIn(true);
    setDriveAuthError(null);
    try {
      const { user } = await signInWithGoogleDrive();
      setDriveUser(user);
      setDriveConnected(true);
    } catch (err) {
      setDriveAuthError(
        err instanceof Error ? err.message : 'Google Drive sign-in failed.'
      );
    } finally {
      setDriveSigningIn(false);
    }
  };

  const handleGoogleDisconnect = async () => {
    await disconnectGoogleDrive();
    setDriveUser(null);
    setDriveConnected(false);
    setDriveAuthError(null);
    setDriveUploadStatus(null);
  };

  const handleDriveFileSelect = async (file: DriveFileItem) => {
    const { bytes, resolvedName } = await downloadDriveFileBytes(file);
    if (pickerKind === 'template') {
      await loadTemplateFromBytes(bytes, resolvedName, 'drive');
    } else if (pickerKind === 'excel') {
      loadExcelFromBytes(bytes, resolvedName, 'drive');
    }
  };

  const requestDriveZipUpload = () => {
    if (successfulResults.length === 0) return;
    setUploadRequest({
      mode: 'zip',
      targetName: 'GeneratedDocuments.zip',
      fileCount: successfulResults.length,
      previewFileNames: successfulResults.map((r) => r.fileName),
    });
  };

  const requestDriveFolderUpload = () => {
    if (successfulResults.length === 0) return;
    const stamp = new Date().toISOString().slice(0, 16).replace('T', '_').replace(':', '-');
    setUploadRequest({
      mode: 'folder',
      targetName: `Confirmations_${stamp}`,
      fileCount: successfulResults.length,
      previewFileNames: successfulResults.map((r) => r.fileName),
    });
  };

  const handleConfirmDriveUpload = async () => {
    if (!uploadRequest || successfulResults.length === 0) return;

    setIsUploadingToDrive(true);
    setDriveUploadStatus(null);

    try {
      if (uploadRequest.mode === 'zip') {
        setDriveUploadProgress('Building GeneratedDocuments.zip...');
        const zipBytes = await buildZipArchive(successfulResults);
        setDriveUploadProgress('Uploading GeneratedDocuments.zip to Google Drive...');
        const created = await uploadFileToDrive(
          uploadRequest.targetName,
          zipBytes,
          'application/zip'
        );
        setDriveUploadStatus({
          type: 'success',
          message: `Saved "${created.name}" to your Google Drive.`,
        });
      } else {
        setDriveUploadProgress(`Creating folder "${uploadRequest.targetName}"...`);
        const folder = await createDriveFolder(uploadRequest.targetName);
        let uploadedCount = 0;
        for (const item of successfulResults) {
          if (!item.bytes) continue;
          uploadedCount += 1;
          setDriveUploadProgress(
            `Uploading ${uploadedCount} of ${successfulResults.length}: ${item.fileName}`
          );
          await uploadFileToDrive(item.fileName, item.bytes, item.mimeType, folder.id);
        }
        setDriveUploadStatus({
          type: 'success',
          message: `Uploaded ${uploadedCount} file${uploadedCount === 1 ? '' : 's'} into Google Drive folder "${folder.name}".`,
        });
      }
      setUploadRequest(null);
    } catch (err) {
      setDriveUploadStatus({
        type: 'error',
        message:
          err instanceof Error
            ? err.message
            : 'Could not upload generated files to Google Drive.',
      });
      setUploadRequest(null);
    } finally {
      setIsUploadingToDrive(false);
      setDriveUploadProgress(undefined);
    }
  };

  const handleClientEmailChange = (rowNumber: number, newEmail: string) => {
    setResults((prev) =>
      prev.map((item) =>
        item.rowNumber === rowNumber
          ? {
              ...item,
              clientEmail: newEmail,
              mailStatus: item.mailStatus === 'error' ? 'idle' : item.mailStatus,
              mailError: item.mailStatus === 'error' ? undefined : item.mailError,
            }
          : item
      )
    );
  };

  const requestEmailDispatch = (mode: 'draft' | 'send', singleRowNumber?: number) => {
    setBulkEmailStatus(null);
    if (!driveConnected) {
      setBulkEmailStatus({
        type: 'error',
        message: 'Please sign in with Google first to create Gmail drafts or send confirmation emails.',
      });
      return;
    }

    const candidates =
      singleRowNumber !== undefined
        ? successfulResults.filter((r) => r.rowNumber === singleRowNumber)
        : emailReadyResults;

    const dispatchItems: EmailDispatchItem[] = [];
    for (const item of candidates) {
      const validEmails = parseValidEmails(item.clientEmail);
      if (validEmails.length === 0) continue;
      const resolvedSubject =
        interpolateEmailTemplate(emailSubject, item.rowData, item.fileName).trim() ||
        `External Confirmation — ${item.fileName}`;
      dispatchItems.push({
        rowNumber: item.rowNumber,
        to: validEmails.join(', '),
        fileName: item.fileName,
        subjectPreview: resolvedSubject,
      });
    }

    if (dispatchItems.length === 0) {
      setBulkEmailStatus({
        type: 'error',
        message:
          singleRowNumber !== undefined
            ? 'Enter a valid client email address in this row before creating a draft or sending.'
            : 'No valid client email addresses found. Enter email IDs in the table below or include an Email_ID column in Excel.',
      });
      return;
    }

    setEmailDispatchRequest({
      mode,
      items: dispatchItems,
    });
  };

  const handleConfirmEmailDispatch = async () => {
    if (!emailDispatchRequest) return;

    const { mode, items } = emailDispatchRequest;
    setIsDispatchingEmail(true);
    setBulkEmailStatus(null);

    let completed = 0;
    let succeeded = 0;
    let failed = 0;

    for (const target of items) {
      const rowItem = results.find((r) => r.rowNumber === target.rowNumber);
      if (!rowItem || !rowItem.bytes) {
        failed += 1;
        continue;
      }

      completed += 1;
      setEmailDispatchProgress(
        mode === 'send'
          ? `Sending ${completed} of ${items.length}: ${target.to}`
          : `Creating draft ${completed} of ${items.length}: ${target.to}`
      );

      setResults((prev) =>
        prev.map((r) =>
          r.rowNumber === target.rowNumber
            ? { ...r, mailStatus: 'sending', mailError: undefined }
            : r
        )
      );

      try {
        const subject =
          interpolateEmailTemplate(emailSubject, rowItem.rowData, rowItem.fileName).trim() ||
          `External Confirmation — ${rowItem.fileName}`;
        const body = interpolateEmailTemplate(emailBody, rowItem.rowData, rowItem.fileName);

        if (mode === 'draft') {
          const created = await createGmailDraftWithAttachment({
            to: target.to,
            subject,
            body,
            attachmentName: rowItem.fileName,
            attachmentMimeType: rowItem.mimeType,
            attachmentBytes: rowItem.bytes,
          });
          succeeded += 1;
          setResults((prev) =>
            prev.map((r) =>
              r.rowNumber === target.rowNumber
                ? {
                    ...r,
                    mailStatus: 'drafted',
                    mailError: undefined,
                    gmailDraftMessageId: created.messageId,
                  }
                : r
            )
          );
        } else {
          await sendGmailWithAttachment({
            to: target.to,
            subject,
            body,
            attachmentName: rowItem.fileName,
            attachmentMimeType: rowItem.mimeType,
            attachmentBytes: rowItem.bytes,
          });
          succeeded += 1;
          setResults((prev) =>
            prev.map((r) =>
              r.rowNumber === target.rowNumber
                ? { ...r, mailStatus: 'sent', mailError: undefined }
                : r
            )
          );
        }
      } catch (err) {
        failed += 1;
        const message =
          err instanceof Error ? err.message : 'Failed to process Gmail request.';
        setResults((prev) =>
          prev.map((r) =>
            r.rowNumber === target.rowNumber
              ? { ...r, mailStatus: 'error', mailError: message }
              : r
          )
        );
      }

      await new Promise((resolve) => setTimeout(resolve, 0));
    }

    setEmailDispatchRequest(null);
    setIsDispatchingEmail(false);
    setEmailDispatchProgress(undefined);

    if (failed === 0) {
      setBulkEmailStatus({
        type: 'success',
        message:
          mode === 'draft'
            ? `Created ${succeeded} of ${items.length} Gmail draft${succeeded === 1 ? '' : 's'} with attachments.`
            : `Sent ${succeeded} of ${items.length} confirmation email${succeeded === 1 ? '' : 's'} with attachments.`,
        hasDrafts: mode === 'draft' && succeeded > 0,
      });
    } else {
      setBulkEmailStatus({
        type: 'error',
        message:
          mode === 'draft'
            ? `Created ${succeeded} of ${items.length} drafts (${failed} failed — see row status below).`
            : `Sent ${succeeded} of ${items.length} emails (${failed} failed — see row status below).`,
        hasDrafts: mode === 'draft' && succeeded > 0,
      });
    }
  };

  const scrollToEmailDispatch = () => {
    emailSectionRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const progressPercent =
    progress.total > 0 ? Math.round((progress.processed / progress.total) * 100) : 0;

  const canGenerate = Boolean(validationReport?.isValid) && !progress.isGenerating;
  const firstRow = excelData?.rows[0] ?? null;

  return (
    <div className="min-h-screen bg-[#0a0b0f] text-zinc-100">
      <div className="mx-auto max-w-6xl px-4 py-8 sm:px-6 lg:px-8">
        {/* Centred Header */}
        <header className="text-center">
          <h1 className="text-[28px] font-bold leading-tight tracking-tight text-white [text-wrap:balance]">
            External Confirmation Generator Pro
          </h1>
          <p className="mt-2 text-sm text-zinc-400">
            Bulk-create documents using .docx [tags] or .pdf form fields
          </p>

          {/* Optional Google Drive Connection Bar (100% browser-only local mode always works without signing in) */}
          <div className="mt-5 flex flex-wrap items-center justify-center gap-x-4 gap-y-2 border-y border-zinc-800/80 py-3 text-xs text-zinc-400">
            <span>Runs locally in your browser · No server uploads</span>
            <span aria-hidden="true" className="hidden sm:inline text-zinc-700">
              |
            </span>
            {driveConnected && driveUser ? (
              <div className="flex flex-wrap items-center justify-center gap-3">
                <span className="inline-flex items-center gap-1.5 text-zinc-200">
                  <HardDrive className="h-3.5 w-3.5 text-emerald-400" />
                  <span>Google Drive &amp; Gmail connected</span>
                  {driveUser.email && (
                    <>
                      <span aria-hidden="true" className="text-zinc-600">
                        ·
                      </span>
                      <span className="font-mono text-zinc-400">{driveUser.email}</span>
                    </>
                  )}
                </span>
                <button
                  type="button"
                  onClick={() => void handleGoogleDisconnect()}
                  className="inline-flex items-center gap-1 rounded-md px-2.5 py-1 text-xs font-medium text-zinc-300 transition-colors hover:bg-zinc-800 hover:text-white focus-visible:outline-2 focus-visible:outline-violet-500"
                >
                  <LogOut className="h-3.5 w-3.5" />
                  <span>Disconnect</span>
                </button>
              </div>
            ) : (
              <div className="flex items-center gap-2.5">
                <span className="text-zinc-500">Optional Google Drive &amp; Gmail:</span>
                <button
                  type="button"
                  onClick={() => void handleGoogleSignIn()}
                  disabled={driveSigningIn}
                  className="gsi-material-button"
                >
                  <div className="gsi-material-button-content-wrapper">
                    <div className="gsi-material-button-icon">
                      <GoogleLogoSvg />
                    </div>
                    <span className="gsi-material-button-contents">
                      {driveSigningIn ? 'Signing in...' : 'Sign in with Google'}
                    </span>
                  </div>
                </button>
              </div>
            )}
          </div>

          {driveAuthError && (
            <p
              role="alert"
              className="mx-auto mt-3 max-w-xl rounded-lg border border-red-500/30 bg-red-950/30 px-3.5 py-2 text-xs text-red-300"
            >
              {driveAuthError}
            </p>
          )}
        </header>

        {/* Two-Column Desktop Layout (Single Column on Mobile) */}
        <main className="mt-8 grid grid-cols-1 gap-6 lg:grid-cols-2 items-start">
          {/* LEFT COLUMN: Step 1 & Step 2 */}
          <div className="flex flex-col gap-6">
            {/* STEP 1 CARD - UPLOAD TEMPLATE */}
            <section className="rounded-xl border border-zinc-800/90 bg-[#14161f] p-6">
              <div className="flex items-center justify-between gap-3">
                <h2 className="text-base font-semibold text-white">
                  1. Upload Template (.docx / .pdf)
                </h2>
                {template && (
                  <span className="font-mono text-xs text-zinc-400">
                    {template.format}
                  </span>
                )}
              </div>
              <p className="mt-1 text-xs text-zinc-400">
                Select a Word document with <code className="text-zinc-300">[Placeholders]</code> or a fillable PDF with AcroForm text fields.
              </p>

              <input
                ref={templateInputRef}
                id="template-file-input"
                type="file"
                accept=".docx,.pdf"
                onChange={(e) => void handleTemplateFileChange(e)}
                className="sr-only"
              />

              <div className="mt-4 flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  disabled={templateLoading || progress.isGenerating}
                  onClick={() => templateInputRef.current?.click()}
                  className="inline-flex items-center gap-2 rounded-lg bg-[#8b5cf6] px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#7c3aed] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#8b5cf6] disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400 whitespace-nowrap shrink-0"
                >
                  {templateLoading ? (
                    <Loader2 className="h-4 w-4 animate-spin" />
                  ) : (
                    <Upload className="h-4 w-4" />
                  )}
                  <span>{templateLoading ? 'Reading Template...' : 'Choose Template'}</span>
                </button>

                {driveConnected && (
                  <button
                    type="button"
                    disabled={templateLoading || progress.isGenerating}
                    onClick={() => setPickerKind('template')}
                    className="inline-flex items-center gap-2 rounded-lg border border-zinc-700 bg-zinc-900 px-3.5 py-2.5 text-sm font-medium text-zinc-200 transition-colors hover:border-zinc-600 hover:bg-zinc-800 focus-visible:outline-2 focus-visible:outline-violet-500 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <HardDrive className="h-4 w-4 text-violet-400" />
                    <span>Pick from Drive</span>
                  </button>
                )}
              </div>

              {/* Status Line */}
              <div className="mt-4 border-t border-zinc-800/80 pt-3 text-sm">
                {template ? (
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex min-w-0 items-center gap-2 text-zinc-200">
                      <FileText className="h-4 w-4 shrink-0 text-violet-400" />
                      <span className="truncate font-mono text-xs">{template.fileName}</span>
                    </div>
                    <span className="font-mono text-xs text-zinc-400 tabular-nums shrink-0">
                      {template.fields.length}{' '}
                      {template.fields.length === 1 ? 'field' : 'fields'} detected
                      {template.source === 'drive' ? ' · Google Drive' : ''}
                    </span>
                  </div>
                ) : (
                  <p className="text-xs text-zinc-500">No file selected</p>
                )}
              </div>

              {templateError && (
                <div
                  role="alert"
                  className="mt-3 flex items-start gap-2 rounded-lg border border-red-500/30 bg-red-950/30 px-3.5 py-2.5 text-xs text-red-300"
                >
                  <XCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-400" />
                  <span>{templateError}</span>
                </div>
              )}
            </section>

            {/* STEP 2 CARD - UPLOAD EXCEL DATA */}
            <section className="rounded-xl border border-zinc-800/90 bg-[#14161f] p-6">
              <div className="flex items-center justify-between gap-3">
                <h2 className="text-base font-semibold text-white">
                  2. Upload Excel Data (.xlsx)
                </h2>
                {excelData && (
                  <span className="font-mono text-xs text-zinc-400 truncate max-w-[160px]">
                    Sheet: {excelData.sheetName}
                  </span>
                )}
              </div>
              <p className="mt-1 text-xs text-zinc-400">
                First row must contain exact field headers plus{' '}
                <code className="text-zinc-300">File_Name</code> (optional{' '}
                <code className="text-zinc-300">Email_ID</code> column auto-fills client emails).
              </p>

              <input
                ref={excelInputRef}
                id="excel-file-input"
                type="file"
                accept=".xlsx,.xls"
                onChange={(e) => void handleExcelFileChange(e)}
                className="sr-only"
              />

              <div className="mt-4 flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  disabled={excelLoading || progress.isGenerating}
                  onClick={() => excelInputRef.current?.click()}
                  className="inline-flex items-center gap-2 rounded-lg bg-[#6366f1] px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#4f46e5] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#6366f1] disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400 whitespace-nowrap shrink-0"
                >
                  {excelLoading ? (
                    <Loader2 className="h-4 w-4 animate-spin" />
                  ) : (
                    <Upload className="h-4 w-4" />
                  )}
                  <span>{excelLoading ? 'Reading Excel...' : 'Choose Excel File'}</span>
                </button>

                {driveConnected && (
                  <button
                    type="button"
                    disabled={excelLoading || progress.isGenerating}
                    onClick={() => setPickerKind('excel')}
                    className="inline-flex items-center gap-2 rounded-lg border border-zinc-700 bg-zinc-900 px-3.5 py-2.5 text-sm font-medium text-zinc-200 transition-colors hover:border-zinc-600 hover:bg-zinc-800 focus-visible:outline-2 focus-visible:outline-indigo-500 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <HardDrive className="h-4 w-4 text-indigo-400" />
                    <span>Pick from Drive</span>
                  </button>
                )}

                <button
                  type="button"
                  disabled={!template}
                  onClick={() =>
                    template && downloadSampleExcel(template.fields, template.fileName)
                  }
                  title={
                    template
                      ? 'Download an .xlsx file pre-filled with the exact headers from your uploaded template'
                      : 'Upload a template in Step 1 first'
                  }
                  className="inline-flex items-center gap-2 rounded-lg border border-zinc-700 bg-zinc-900 px-3.5 py-2.5 text-sm font-medium text-zinc-200 transition-colors hover:border-zinc-500 hover:bg-zinc-800 focus-visible:outline-2 focus-visible:outline-indigo-500 disabled:cursor-not-allowed disabled:border-zinc-800 disabled:bg-zinc-800/50 disabled:text-zinc-500 whitespace-nowrap shrink-0"
                >
                  <Download className="h-4 w-4" />
                  <span>Download sample Excel</span>
                </button>
              </div>

              {/* Status Line */}
              <div className="mt-4 border-t border-zinc-800/80 pt-3 text-sm">
                {excelData ? (
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex min-w-0 items-center gap-2 text-zinc-200">
                      <FileSpreadsheet className="h-4 w-4 shrink-0 text-indigo-400" />
                      <span className="truncate font-mono text-xs">{excelData.fileName}</span>
                    </div>
                    <span className="font-mono text-xs text-zinc-400 tabular-nums shrink-0">
                      {excelData.rows.length} rows detected
                      {excelData.detectedEmailColumn
                        ? ` · Email col: ${excelData.detectedEmailColumn}`
                        : ''}
                      {excelData.source === 'drive' ? ' · Google Drive' : ''}
                    </span>
                  </div>
                ) : (
                  <p className="text-xs text-zinc-500">No file selected</p>
                )}
              </div>

              {/* Row Counter Memory Warning (> 500 rows) */}
              {excelData && excelData.rows.length > LARGE_BATCH_THRESHOLD && (
                <div
                  role="status"
                  className="mt-3 flex items-start gap-2 rounded-lg border border-amber-500/30 bg-amber-950/30 px-3.5 py-2.5 text-xs text-amber-300"
                >
                  <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-400" />
                  <span>
                    Large dataset detected ({excelData.rows.length.toLocaleString()} rows).
                    Because all documents are generated inside your browser, available browser
                    memory is the limit. Consider splitting into batches of 500 rows or fewer.
                  </span>
                </div>
              )}

              {excelError && (
                <div
                  role="alert"
                  className="mt-3 flex items-start gap-2 rounded-lg border border-red-500/30 bg-red-950/30 px-3.5 py-2.5 text-xs text-red-300"
                >
                  <XCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-400" />
                  <span>{excelError}</span>
                </div>
              )}
            </section>
          </div>

          {/* RIGHT COLUMN: Step 3 & Step 4 */}
          <div className="flex flex-col gap-6">
            {/* STEP 3 CARD - VALIDATION */}
            <section className="rounded-xl border border-zinc-800/90 bg-[#14161f] p-6">
              <h2 className="text-base font-semibold text-white">3. Validation Status</h2>

              {/* Read-only Monospace Mapping Report Panel */}
              <div
                aria-label="Validation mapping report"
                className="mt-4 rounded-lg border border-zinc-800 bg-[#0c0e14] p-4 font-mono text-xs leading-relaxed text-zinc-300 overflow-x-auto"
              >
                {validationReport ? (
                  <div className="space-y-1">
                    <p className="font-semibold text-zinc-100">--- MAPPING REPORT ---</p>
                    <p>Format: {validationReport.format}</p>
                    <p className="tabular-nums">Total Rows: {validationReport.totalRows}</p>
                    <p className="tabular-nums">
                      Fields in Template: {validationReport.fieldCount}
                    </p>
                    <p className="break-words">
                      Tags Found:{' '}
                      {validationReport.fields.length > 0
                        ? validationReport.fields.join(', ')
                        : '(none)'}
                    </p>

                    <div className="pt-2 space-y-1">
                      {validationReport.missingFileNameColumn && (
                        <p className="text-red-400">
                          ✗ Error: Missing &apos;File_Name&apos; column in Excel.
                        </p>
                      )}

                      {validationReport.missingHeaders.length > 0 && (
                        <p className="text-red-400 break-words">
                          ✗ Error: Missing Excel headers for:{' '}
                          {validationReport.missingHeaders.join(', ')}
                        </p>
                      )}

                      {validationReport.noDataRows && (
                        <p className="text-red-400">
                          ✗ Error: Excel file contains 0 data rows.
                        </p>
                      )}

                      {validationReport.zeroPlaceholders && (
                        <p className="text-amber-400">
                          ⚠ Warning: 0 placeholders detected.
                        </p>
                      )}

                      {validationReport.isValid && (
                        <p className="text-emerald-400">
                          ✓ Success: All fields mapped. Ready to generate.
                        </p>
                      )}
                    </div>
                  </div>
                ) : (
                  <p className="text-zinc-500">
                    {!template && !excelData
                      ? 'Upload a template (Step 1) and an Excel file (Step 2) to inspect the field mapping report.'
                      : !template
                        ? 'Waiting for a .docx or .pdf template in Step 1...'
                        : 'Waiting for an .xlsx or .xls data file in Step 2...'}
                  </p>
                )}
              </div>

              {/* Preview Row 1 Table */}
              {validationReport && firstRow && (
                <div className="mt-5">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-xs font-semibold text-zinc-300">Preview row 1</h3>
                    {!validationReport.missingFileNameColumn && (
                      <span className="font-mono text-[11px] text-zinc-400 truncate max-w-[65%]">
                        File_Name: {firstRow['File_Name'] || 'Document_1'}
                      </span>
                    )}
                  </div>

                  {validationReport.fields.length > 0 ? (
                    <div className="mt-2 max-h-56 overflow-y-auto rounded-lg border border-zinc-800 bg-[#0c0e14]">
                      <table className="w-full border-collapse text-left text-xs">
                        <thead className="sticky top-0 bg-[#12141d] text-zinc-400 border-b border-zinc-800">
                          <tr>
                            <th className="px-3 py-2 font-medium">Template Field</th>
                            <th className="px-3 py-2 font-medium">Row 1 Value</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-zinc-800/70">
                          {validationReport.fields.map((field) => {
                            const isMissing = validationReport.missingHeaders.includes(field);
                            const val = firstRow[field] ?? '';
                            return (
                              <tr key={field} className="hover:bg-zinc-900/50">
                                <td className="px-3 py-2 font-mono text-zinc-200 align-top whitespace-nowrap">
                                  {field}
                                </td>
                                <td className="px-3 py-2 align-top break-words">
                                  {isMissing ? (
                                    <span className="text-red-400">Missing Excel header</span>
                                  ) : val.length > 0 ? (
                                    <span className="text-zinc-300">{val}</span>
                                  ) : (
                                    <span className="italic text-zinc-500">(empty)</span>
                                  )}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  ) : (
                    <p className="mt-2 text-xs text-zinc-500">
                      No template fields detected to preview.
                    </p>
                  )}
                </div>
              )}
            </section>

            {/* STEP 4 CARD - OUTPUT AND GENERATION */}
            <section className="rounded-xl border border-zinc-800/90 bg-[#14161f] p-6">
              <h2 className="text-base font-semibold text-white">4. Output</h2>

              <label className="mt-4 flex cursor-pointer items-start gap-3 text-sm text-zinc-200 select-none">
                <input
                  type="checkbox"
                  checked={flattenPdf}
                  onChange={(e) => setFlattenPdf(e.target.checked)}
                  disabled={progress.isGenerating}
                  className="mt-0.5 h-4 w-4 rounded border-zinc-600 bg-zinc-900 text-[#10b981] accent-[#10b981] focus:ring-2 focus:ring-[#10b981]"
                />
                <span>
                  Flatten output PDFs so values are visible in every viewer
                  {template?.format === 'DOCX' && (
                    <span className="block text-xs text-zinc-500">
                      Applies to PDF templates only
                    </span>
                  )}
                </span>
              </label>

              <div className="mt-5">
                <button
                  type="button"
                  disabled={!canGenerate}
                  onClick={() => void handleStartGeneration()}
                  className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-[#10b981] px-5 py-3 text-sm font-semibold text-white transition-colors hover:bg-[#059669] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#10b981] disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400"
                >
                  {progress.isGenerating ? (
                    <>
                      <Loader2 className="h-4 w-4 animate-spin" />
                      <span>
                        Generating ({progress.processed} / {progress.total})...
                      </span>
                    </>
                  ) : (
                    <>
                      <Play className="h-4 w-4" />
                      <span>Start Bulk Generation</span>
                    </>
                  )}
                </button>
              </div>

              {generationError && (
                <div
                  role="alert"
                  className="mt-3 flex items-start gap-2 rounded-lg border border-red-500/30 bg-red-950/30 px-3.5 py-2.5 text-xs text-red-300"
                >
                  <XCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-400" />
                  <span>{generationError}</span>
                </div>
              )}
            </section>
          </div>
        </main>

        {/* FULL-WIDTH PROGRESS BAR BELOW BOTH COLUMNS */}
        <section aria-label="Generation progress" className="mt-6">
          <div className="rounded-xl border border-zinc-800/90 bg-[#14161f] px-6 py-4">
            <div className="flex items-center justify-between gap-4 text-xs">
              <span className="font-medium text-zinc-300">
                {progress.isGenerating
                  ? 'Generating documents...'
                  : results.length > 0
                    ? `Generated ${progress.succeeded} of ${progress.total} files`
                    : 'Progress'}
              </span>
              <span className="font-mono text-zinc-400 tabular-nums">
                {progress.total > 0
                  ? `${progress.processed} / ${progress.total} (${progressPercent}%)`
                  : '0%'}
              </span>
            </div>
            <div
              role="progressbar"
              aria-valuenow={progressPercent}
              aria-valuemin={0}
              aria-valuemax={100}
              className="mt-2.5 h-2.5 w-full overflow-hidden rounded-full bg-zinc-800"
            >
              <div
                className="h-full rounded-full bg-[#10b981] transition-[width] duration-150 ease-out"
                style={{ width: `${progressPercent}%` }}
              />
            </div>
          </div>
        </section>

        {/* RESULTS SUMMARY, ZIP DOWNLOAD, DRIVE EXPORT, CLIENT EMAIL DISPATCH & TABLE */}
        {results.length > 0 && !progress.isGenerating && (
          <section className="mt-6 rounded-xl border border-zinc-800/90 bg-[#14161f] p-6">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div>
                <h2 className="text-base font-semibold text-white tabular-nums">
                  Generated {progress.succeeded} of {progress.total} files
                </h2>
                <p className="mt-0.5 text-xs text-zinc-400">
                  Click any file name to download individually, download the ZIP archive, or
                  dispatch confirmation emails with attachments below.
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  disabled={successfulResults.length === 0 || zipDownloading}
                  onClick={() => void handleDownloadAllZip()}
                  className="inline-flex items-center gap-2 rounded-lg bg-[#10b981] px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#059669] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#10b981] disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400 whitespace-nowrap shrink-0"
                >
                  {zipDownloading ? (
                    <Loader2 className="h-4 w-4 animate-spin" />
                  ) : (
                    <Archive className="h-4 w-4" />
                  )}
                  <span>
                    {zipDownloading ? 'Packaging ZIP...' : 'Download all as ZIP'}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={scrollToEmailDispatch}
                  className="inline-flex items-center gap-2 rounded-lg bg-[#6366f1] px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#4f46e5] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#6366f1] whitespace-nowrap shrink-0"
                >
                  <Mail className="h-4 w-4" />
                  <span>Send / Draft Client Mails</span>
                </button>

                {driveConnected && (
                  <>
                    <button
                      type="button"
                      disabled={successfulResults.length === 0 || isUploadingToDrive}
                      onClick={requestDriveZipUpload}
                      className="inline-flex items-center gap-2 rounded-lg border border-zinc-700 bg-zinc-900 px-3.5 py-2.5 text-sm font-medium text-zinc-200 transition-colors hover:border-zinc-500 hover:bg-zinc-800 focus-visible:outline-2 focus-visible:outline-emerald-500 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
                    >
                      <CloudUpload className="h-4 w-4 text-emerald-400" />
                      <span>Save ZIP to Drive</span>
                    </button>

                    <button
                      type="button"
                      disabled={successfulResults.length === 0 || isUploadingToDrive}
                      onClick={requestDriveFolderUpload}
                      className="inline-flex items-center gap-2 rounded-lg border border-zinc-700 bg-zinc-900 px-3.5 py-2.5 text-sm font-medium text-zinc-200 transition-colors hover:border-zinc-500 hover:bg-zinc-800 focus-visible:outline-2 focus-visible:outline-emerald-500 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
                    >
                      <FolderUp className="h-4 w-4 text-emerald-400" />
                      <span>Save Folder to Drive</span>
                    </button>
                  </>
                )}
              </div>
            </div>

            {driveUploadStatus && (
              <div
                role="status"
                className={`mt-4 flex items-center gap-2 rounded-lg border px-3.5 py-2.5 text-xs ${
                  driveUploadStatus.type === 'success'
                    ? 'border-emerald-500/30 bg-emerald-950/30 text-emerald-300'
                    : 'border-red-500/30 bg-red-950/30 text-red-300'
                }`}
              >
                {driveUploadStatus.type === 'success' ? (
                  <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-400" />
                ) : (
                  <XCircle className="h-4 w-4 shrink-0 text-red-400" />
                )}
                <span>{driveUploadStatus.message}</span>
              </div>
            )}

            {/* CLIENT CONFIRMATION EMAIL COMPOSER & BULK DISPATCH */}
            <div
              id="client-email-dispatch"
              ref={emailSectionRef}
              className="mt-6 border-t border-zinc-800 pt-6"
            >
              <div className="flex flex-wrap items-start justify-between gap-4">
                <div>
                  <h3 className="text-sm font-semibold text-white">
                    Client Confirmation Emails (with Attachment)
                  </h3>
                  <p className="mt-1 text-xs text-zinc-400">
                    Client email IDs are pre-filled from your Excel email column when present, or
                    you can enter/edit each client&apos;s email directly in the table below. Use{' '}
                    <code className="text-zinc-300">[File_Name]</code> or any Excel header in{' '}
                    <code className="text-zinc-300">[brackets]</code> to personalize each email.
                  </p>
                </div>

                <div className="font-mono text-xs text-zinc-400 tabular-nums shrink-0">
                  {emailReadyResults.length} of {successfulResults.length} clients ready with
                  email
                </div>
              </div>

              <div className="mt-4 grid grid-cols-1 gap-4 lg:grid-cols-2">
                <div>
                  <label
                    htmlFor="confirmation-email-subject"
                    className="block text-xs font-medium text-zinc-300"
                  >
                    Email Subject
                  </label>
                  <input
                    id="confirmation-email-subject"
                    type="text"
                    value={emailSubject}
                    onChange={(e) => setEmailSubject(e.target.value)}
                    disabled={isDispatchingEmail}
                    placeholder="Request for External Balance Confirmation — [File_Name]"
                    className="mt-1.5 w-full rounded-lg border border-zinc-800 bg-[#0c0e14] px-3 py-2 text-xs text-zinc-100 placeholder:text-zinc-500 focus:border-indigo-500 focus:outline-none disabled:opacity-60"
                  />

                  <div className="mt-4 flex flex-wrap items-center gap-3">
                    {driveConnected ? (
                      <>
                        <button
                          type="button"
                          disabled={emailReadyResults.length === 0 || isDispatchingEmail}
                          onClick={() => requestEmailDispatch('draft')}
                          className="inline-flex items-center gap-2 rounded-lg bg-[#6366f1] px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#4f46e5] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#6366f1] disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400 whitespace-nowrap shrink-0"
                        >
                          <Mail className="h-4 w-4" />
                          <span>
                            Create Draft Mails ({emailReadyResults.length})
                          </span>
                        </button>

                        <button
                          type="button"
                          disabled={emailReadyResults.length === 0 || isDispatchingEmail}
                          onClick={() => requestEmailDispatch('send')}
                          className="inline-flex items-center gap-2 rounded-lg bg-[#10b981] px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#059669] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#10b981] disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400 whitespace-nowrap shrink-0"
                        >
                          <Send className="h-4 w-4" />
                          <span>Send All Mails ({emailReadyResults.length})</span>
                        </button>

                        <a
                          href="https://mail.google.com/mail/u/0/#drafts"
                          target="_blank"
                          rel="noopener noreferrer"
                          className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-300 transition-colors hover:text-indigo-200 hover:underline whitespace-nowrap shrink-0"
                        >
                          <span>Open Gmail Drafts</span>
                          <ExternalLink className="h-3.5 w-3.5" />
                        </a>
                      </>
                    ) : (
                      <div className="flex flex-wrap items-center gap-3">
                        <button
                          type="button"
                          onClick={() => void handleGoogleSignIn()}
                          disabled={driveSigningIn}
                          className="gsi-material-button"
                        >
                          <div className="gsi-material-button-content-wrapper">
                            <div className="gsi-material-button-icon">
                              <GoogleLogoSvg />
                            </div>
                            <span className="gsi-material-button-contents">
                              {driveSigningIn ? 'Signing in...' : 'Sign in with Google'}
                            </span>
                          </div>
                        </button>
                        <span className="text-xs text-zinc-400">
                          Sign in with Google to create Gmail drafts or send confirmation emails
                          with attachments.
                        </span>
                      </div>
                    )}
                  </div>
                </div>

                <div>
                  <label
                    htmlFor="confirmation-email-body"
                    className="block text-xs font-medium text-zinc-300"
                  >
                    Draft Confirmation Email Body
                  </label>
                  <textarea
                    id="confirmation-email-body"
                    rows={5}
                    value={emailBody}
                    onChange={(e) => setEmailBody(e.target.value)}
                    disabled={isDispatchingEmail}
                    className="mt-1.5 w-full rounded-lg border border-zinc-800 bg-[#0c0e14] px-3 py-2 text-xs leading-relaxed text-zinc-100 placeholder:text-zinc-500 focus:border-indigo-500 focus:outline-none disabled:opacity-60"
                  />
                </div>
              </div>

              {bulkEmailStatus && (
                <div
                  role="status"
                  className={`mt-4 flex flex-wrap items-center justify-between gap-3 rounded-lg border px-3.5 py-2.5 text-xs ${
                    bulkEmailStatus.type === 'success'
                      ? 'border-emerald-500/30 bg-emerald-950/30 text-emerald-300'
                      : 'border-red-500/30 bg-red-950/30 text-red-300'
                  }`}
                >
                  <div className="flex items-center gap-2">
                    {bulkEmailStatus.type === 'success' ? (
                      <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-400" />
                    ) : (
                      <XCircle className="h-4 w-4 shrink-0 text-red-400" />
                    )}
                    <span>{bulkEmailStatus.message}</span>
                  </div>
                  {bulkEmailStatus.hasDrafts && (
                    <a
                      href="https://mail.google.com/mail/u/0/#drafts"
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1 font-semibold text-emerald-200 underline hover:text-white whitespace-nowrap shrink-0"
                    >
                      <span>Review &amp; Send in Gmail Drafts</span>
                      <ExternalLink className="h-3.5 w-3.5" />
                    </a>
                  )}
                </div>
              )}
            </div>

            {/* GENERATED FILES & CLIENT EMAIL TABLE */}
            <div className="mt-5 max-h-[28rem] overflow-auto rounded-lg border border-zinc-800 bg-[#0c0e14]">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 z-10 bg-[#12141d] text-zinc-400 border-b border-zinc-800">
                  <tr>
                    <th className="w-16 px-4 py-2.5 font-medium">Row #</th>
                    <th className="px-4 py-2.5 font-medium">Output File Name</th>
                    <th className="min-w-[230px] px-4 py-2.5 font-medium">Client Email ID</th>
                    <th className="px-4 py-2.5 font-medium">Status</th>
                    <th className="px-4 py-2.5 font-medium">Mail with Attachment</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-zinc-800/70">
                  {results.map((item) => {
                    const trimmedEmail = item.clientEmail.trim();
                    const emailValid = isValidEmailInput(trimmedEmail);
                    const hasInvalidInput = trimmedEmail.length > 0 && !emailValid;
                    const canMailRow =
                      item.status === 'success' &&
                      Boolean(item.bytes) &&
                      emailValid &&
                      driveConnected &&
                      !isDispatchingEmail &&
                      item.mailStatus !== 'sending';

                    return (
                      <tr key={item.rowNumber} className="hover:bg-zinc-900/50">
                        <td className="px-4 py-2.5 font-mono text-zinc-400 tabular-nums align-middle">
                          {item.rowNumber}
                        </td>
                        <td className="px-4 py-2.5 font-mono align-middle">
                          {item.status === 'success' && item.bytes ? (
                            <button
                              type="button"
                              onClick={() => handleDownloadSingleFile(item)}
                              className="inline-flex items-center gap-1.5 text-left text-violet-300 transition-colors hover:text-violet-200 hover:underline focus-visible:outline-2 focus-visible:outline-violet-500"
                            >
                              <Download className="h-3.5 w-3.5 shrink-0" />
                              <span>{item.fileName}</span>
                            </button>
                          ) : (
                            <span className="text-zinc-400">{item.fileName}</span>
                          )}
                        </td>
                        <td className="px-4 py-2 align-middle">
                          {item.status === 'success' ? (
                            <div>
                              <input
                                type="email"
                                aria-label={`Client email for row ${item.rowNumber}`}
                                value={item.clientEmail}
                                onChange={(e) =>
                                  handleClientEmailChange(item.rowNumber, e.target.value)
                                }
                                disabled={isDispatchingEmail || item.mailStatus === 'sending'}
                                placeholder="client@company.com"
                                className={`w-full rounded-md border bg-[#14161f] px-2.5 py-1.5 text-xs text-zinc-100 placeholder:text-zinc-600 focus:outline-none disabled:opacity-60 ${
                                  hasInvalidInput
                                    ? 'border-red-500/60 focus:border-red-400'
                                    : 'border-zinc-700/80 focus:border-indigo-500'
                                }`}
                              />
                              {hasInvalidInput && (
                                <p className="mt-1 text-[11px] text-red-400">
                                  Enter a valid email address
                                </p>
                              )}
                            </div>
                          ) : (
                            <span className="text-zinc-600">—</span>
                          )}
                        </td>
                        <td className="px-4 py-2.5 align-middle">
                          {item.status === 'success' ? (
                            <span className="inline-flex items-center gap-1.5 text-emerald-400 whitespace-nowrap">
                              <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                              <span>Generated</span>
                            </span>
                          ) : (
                            <span className="inline-flex items-start gap-1.5 text-red-400">
                              <XCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                              <span>{item.errorMessage ?? 'Failed to generate'}</span>
                            </span>
                          )}
                        </td>
                        <td className="px-4 py-2.5 align-middle">
                          {item.status !== 'success' ? (
                            <span className="text-zinc-600">—</span>
                          ) : item.mailStatus === 'sending' ? (
                            <span className="inline-flex items-center gap-1.5 text-indigo-300 whitespace-nowrap">
                              <Loader2 className="h-3.5 w-3.5 animate-spin" />
                              <span>Processing...</span>
                            </span>
                          ) : item.mailStatus === 'sent' ? (
                            <span className="inline-flex items-center gap-1.5 text-emerald-400 whitespace-nowrap">
                              <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                              <span>Sent</span>
                            </span>
                          ) : item.mailStatus === 'drafted' ? (
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="inline-flex items-center gap-1 text-indigo-300 whitespace-nowrap">
                                <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                                <span>Draft saved</span>
                              </span>
                              <a
                                href={
                                  item.gmailDraftMessageId
                                    ? `https://mail.google.com/mail/u/0/#drafts?compose=${encodeURIComponent(item.gmailDraftMessageId)}`
                                    : 'https://mail.google.com/mail/u/0/#drafts'
                                }
                                target="_blank"
                                rel="noopener noreferrer"
                                className="inline-flex items-center gap-1 text-[11px] font-medium text-violet-300 hover:text-violet-200 hover:underline whitespace-nowrap"
                              >
                                <span>Open</span>
                                <ExternalLink className="h-3 w-3" />
                              </a>
                            </div>
                          ) : (
                            <div className="flex flex-col gap-1">
                              <div className="flex items-center gap-2">
                                <button
                                  type="button"
                                  disabled={!canMailRow}
                                  onClick={() =>
                                    requestEmailDispatch('draft', item.rowNumber)
                                  }
                                  title={
                                    !driveConnected
                                      ? 'Sign in with Google first'
                                      : !emailValid
                                        ? 'Enter a valid email ID'
                                        : 'Create Gmail draft with this attachment'
                                  }
                                  className="inline-flex items-center gap-1 rounded-md border border-zinc-700 bg-zinc-900 px-2.5 py-1 text-[11px] font-medium text-zinc-200 transition-colors hover:border-indigo-500 hover:text-white disabled:cursor-not-allowed disabled:opacity-40 whitespace-nowrap"
                                >
                                  <Mail className="h-3 w-3 text-indigo-400" />
                                  <span>Draft</span>
                                </button>
                                <button
                                  type="button"
                                  disabled={!canMailRow}
                                  onClick={() =>
                                    requestEmailDispatch('send', item.rowNumber)
                                  }
                                  title={
                                    !driveConnected
                                      ? 'Sign in with Google first'
                                      : !emailValid
                                        ? 'Enter a valid email ID'
                                        : 'Send email with this attachment via Gmail'
                                  }
                                  className="inline-flex items-center gap-1 rounded-md border border-zinc-700 bg-zinc-900 px-2.5 py-1 text-[11px] font-medium text-zinc-200 transition-colors hover:border-emerald-500 hover:text-white disabled:cursor-not-allowed disabled:opacity-40 whitespace-nowrap"
                                >
                                  <Send className="h-3 w-3 text-emerald-400" />
                                  <span>Send</span>
                                </button>
                              </div>
                              {item.mailStatus === 'error' && item.mailError && (
                                <span className="text-[11px] text-red-400">
                                  {item.mailError}
                                </span>
                              )}
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        )}
      </div>

      {/* Google Drive File Picker Modal */}
      <DrivePickerModal
        isOpen={pickerKind !== null}
        kind={pickerKind ?? 'template'}
        onClose={() => setPickerKind(null)}
        onSelectFile={handleDriveFileSelect}
      />

      {/* Explicit User Confirmation Dialog before Uploading to Google Drive */}
      <DriveUploadConfirmModal
        request={uploadRequest}
        isUploading={isUploadingToDrive}
        progressText={driveUploadProgress}
        onConfirm={() => void handleConfirmDriveUpload()}
        onCancel={() => {
          if (!isUploadingToDrive) setUploadRequest(null);
        }}
      />

      {/* Explicit User Confirmation Dialog before Creating Drafts or Sending Emails via Gmail */}
      <EmailDispatchConfirmModal
        request={emailDispatchRequest}
        isDispatching={isDispatchingEmail}
        progressText={emailDispatchProgress}
        onConfirm={() => void handleConfirmEmailDispatch()}
        onCancel={() => {
          if (!isDispatchingEmail) setEmailDispatchRequest(null);
        }}
      />
    </div>
  );
}
