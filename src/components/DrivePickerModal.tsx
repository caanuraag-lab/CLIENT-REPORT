import { useEffect, useState } from 'react';
import { FileSpreadsheet, FileText, Loader2, Search, X } from 'lucide-react';
import type { DriveFileItem } from '../types/confirmation';
import { listDriveFiles } from '../lib/googleDrive';

interface DrivePickerModalProps {
  isOpen: boolean;
  kind: 'template' | 'excel';
  onClose: () => void;
  onSelectFile: (file: DriveFileItem) => Promise<void>;
}

function formatBytes(rawSize?: string): string {
  if (!rawSize) return 'Google Doc/Sheet';
  const num = Number(rawSize);
  if (!Number.isFinite(num) || num <= 0) return '—';
  if (num < 1024) return `${num} B`;
  if (num < 1024 * 1024) return `${(num / 1024).toFixed(1)} KB`;
  return `${(num / (1024 * 1024)).toFixed(1)} MB`;
}

function formatDate(iso?: string): string {
  if (!iso) return '';
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '';
  return date.toLocaleDateString(undefined, {
    year: 'numeric',
    month: 'short',
    day: 'numeric',
  });
}

function fileTypeLabel(mimeType: string): string {
  if (mimeType === 'application/pdf') return 'PDF';
  if (mimeType.includes('wordprocessingml')) return 'DOCX';
  if (mimeType === 'application/vnd.google-apps.document') return 'Google Doc → DOCX';
  if (mimeType.includes('spreadsheetml')) return 'XLSX';
  if (mimeType === 'application/vnd.ms-excel') return 'XLS';
  if (mimeType === 'application/vnd.google-apps.spreadsheet') return 'Google Sheet → XLSX';
  return 'File';
}

export function DrivePickerModal({
  isOpen,
  kind,
  onClose,
  onSelectFile,
}: DrivePickerModalProps) {
  const [search, setSearch] = useState('');
  const [files, setFiles] = useState<DriveFileItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [downloadingId, setDownloadingId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const loadFiles = async (query: string) => {
    setLoading(true);
    setError(null);
    try {
      const result = await listDriveFiles(kind, query);
      setFiles(result);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Failed to load files from Google Drive.'
      );
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (isOpen) {
      setSearch('');
      setDownloadingId(null);
      void loadFiles('');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isOpen, kind]);

  if (!isOpen) return null;

  const title =
    kind === 'template'
      ? 'Select Template from Google Drive'
      : 'Select Excel Data from Google Drive';
  const subtitle =
    kind === 'template'
      ? 'Showing .pdf, .docx, and Google Docs files from your Drive'
      : 'Showing .xlsx, .xls, and Google Sheets files from your Drive';

  const handleChoose = async (file: DriveFileItem) => {
    setDownloadingId(file.id);
    setError(null);
    try {
      await onSelectFile(file);
      onClose();
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Could not load the selected file.'
      );
    } finally {
      setDownloadingId(null);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="drive-picker-title"
    >
      <div className="w-full max-w-2xl rounded-xl border border-zinc-800 bg-[#14161f] shadow-2xl">
        <div className="flex items-start justify-between gap-4 border-b border-zinc-800 px-6 py-4">
          <div>
            <h2 id="drive-picker-title" className="text-lg font-semibold text-white">
              {title}
            </h2>
            <p className="mt-0.5 text-xs text-zinc-400">{subtitle}</p>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={downloadingId !== null}
            className="rounded-lg p-1.5 text-zinc-400 transition-colors hover:bg-zinc-800 hover:text-white focus-visible:outline-2 focus-visible:outline-violet-500 disabled:opacity-50"
            aria-label="Close Google Drive picker"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        <div className="px-6 py-4">
          <form
            onSubmit={(e) => {
              e.preventDefault();
              void loadFiles(search);
            }}
            className="flex items-center gap-2"
          >
            <div className="relative flex-1">
              <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-zinc-500" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search by file name..."
                className="w-full rounded-lg border border-zinc-800 bg-[#0d0f16] py-2 pl-9 pr-3 text-sm text-zinc-100 placeholder:text-zinc-500 focus:border-violet-500 focus:outline-none"
              />
            </div>
            <button
              type="submit"
              disabled={loading}
              className="shrink-0 whitespace-nowrap rounded-lg bg-zinc-800 px-4 py-2 text-sm font-medium text-zinc-100 transition-colors hover:bg-zinc-700 disabled:opacity-50"
            >
              Search
            </button>
          </form>

          {error && (
            <div className="mt-3 rounded-lg border border-red-500/30 bg-red-950/30 px-3.5 py-2.5 text-sm text-red-300">
              {error}
            </div>
          )}

          <div className="mt-4 max-h-80 overflow-y-auto divide-y divide-zinc-800/80 rounded-lg border border-zinc-800 bg-[#0d0f16]">
            {loading ? (
              <div className="flex items-center justify-center gap-2 py-12 text-sm text-zinc-400">
                <Loader2 className="h-4 w-4 animate-spin" />
                <span>Loading Google Drive files...</span>
              </div>
            ) : files.length === 0 ? (
              <div className="py-12 text-center text-sm text-zinc-400">
                No matching files found in your Google Drive.
              </div>
            ) : (
              files.map((file) => {
                const isBusy = downloadingId === file.id;
                return (
                  <button
                    key={file.id}
                    type="button"
                    disabled={downloadingId !== null}
                    onClick={() => void handleChoose(file)}
                    className="flex w-full items-center justify-between gap-4 px-4 py-3 text-left transition-colors hover:bg-zinc-800/60 focus-visible:bg-zinc-800/80 focus-visible:outline-none disabled:opacity-50"
                  >
                    <div className="flex min-w-0 items-center gap-3">
                      {kind === 'template' ? (
                        <FileText className="h-4 w-4 shrink-0 text-violet-400" />
                      ) : (
                        <FileSpreadsheet className="h-4 w-4 shrink-0 text-indigo-400" />
                      )}
                      <div className="min-w-0">
                        <p className="truncate text-sm font-medium text-zinc-100">
                          {file.name}
                        </p>
                        <p className="mt-0.5 text-xs text-zinc-500 tabular-nums">
                          {fileTypeLabel(file.mimeType)}
                          {' · '}
                          {formatBytes(file.size)}
                          {file.modifiedTime ? ` · Modified ${formatDate(file.modifiedTime)}` : ''}
                        </p>
                      </div>
                    </div>
                    <span className="shrink-0 whitespace-nowrap text-xs font-medium text-violet-400">
                      {isBusy ? 'Loading...' : 'Select'}
                    </span>
                  </button>
                );
              })
            )}
          </div>
        </div>

        <div className="flex justify-end border-t border-zinc-800 px-6 py-3">
          <button
            type="button"
            onClick={onClose}
            disabled={downloadingId !== null}
            className="rounded-lg px-4 py-2 text-sm font-medium text-zinc-300 transition-colors hover:bg-zinc-800 hover:text-white disabled:opacity-50"
          >
            Cancel
          </button>
        </div>
      </div>
    </div>
  );
}
