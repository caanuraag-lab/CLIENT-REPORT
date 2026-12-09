import { Loader2, X } from 'lucide-react';

export interface DriveUploadRequest {
  mode: 'zip' | 'folder';
  targetName: string;
  fileCount: number;
  previewFileNames: string[];
}

interface DriveUploadConfirmModalProps {
  request: DriveUploadRequest | null;
  isUploading: boolean;
  progressText?: string;
  onConfirm: () => void;
  onCancel: () => void;
}

export function DriveUploadConfirmModal({
  request,
  isUploading,
  progressText,
  onConfirm,
  onCancel,
}: DriveUploadConfirmModalProps) {
  if (!request) return null;

  const isZip = request.mode === 'zip';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="drive-upload-confirm-title"
    >
      <div className="w-full max-w-md rounded-xl border border-zinc-800 bg-[#14161f] shadow-2xl">
        <div className="flex items-start justify-between gap-4 border-b border-zinc-800 px-6 py-4">
          <h2 id="drive-upload-confirm-title" className="text-base font-semibold text-white">
            {isZip
              ? 'Save ZIP Archive to Google Drive?'
              : `Create Folder & Upload ${request.fileCount} File${request.fileCount === 1 ? '' : 's'}?`}
          </h2>
          <button
            type="button"
            onClick={onCancel}
            disabled={isUploading}
            className="rounded-lg p-1 text-zinc-400 transition-colors hover:bg-zinc-800 hover:text-white disabled:opacity-50"
            aria-label="Close confirmation dialog"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="px-6 py-4 text-sm text-zinc-300 space-y-3">
          {isZip ? (
            <p>
              This will create a new file named{' '}
              <span className="font-mono text-white">{request.targetName}</span> in
              your Google Drive containing{' '}
              <span className="font-semibold text-white tabular-nums">
                {request.fileCount}
              </span>{' '}
              generated document{request.fileCount === 1 ? '' : 's'}.
            </p>
          ) : (
            <p>
              This will create a new folder named{' '}
              <span className="font-mono text-white">{request.targetName}</span> in
              your Google Drive and upload{' '}
              <span className="font-semibold text-white tabular-nums">
                {request.fileCount}
              </span>{' '}
              individual confirmation file{request.fileCount === 1 ? '' : 's'} into it.
            </p>
          )}

          {request.previewFileNames.length > 0 && (
            <div className="rounded-lg border border-zinc-800 bg-[#0d0f16] p-3">
              <p className="text-xs text-zinc-400">
                Files to include ({request.fileCount} total):
              </p>
              <ul className="mt-1.5 space-y-1 font-mono text-xs text-zinc-200">
                {request.previewFileNames.slice(0, 5).map((name) => (
                  <li key={name} className="truncate">
                    {name}
                  </li>
                ))}
                {request.fileCount > 5 && (
                  <li className="text-zinc-500">
                    ...and {request.fileCount - 5} more file
                    {request.fileCount - 5 === 1 ? '' : 's'}
                  </li>
                )}
              </ul>
            </div>
          )}

          {isUploading && progressText && (
            <div className="flex items-center gap-2 text-xs text-emerald-400">
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
              <span>{progressText}</span>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-3 border-t border-zinc-800 px-6 py-3.5">
          <button
            type="button"
            onClick={onCancel}
            disabled={isUploading}
            className="rounded-lg px-4 py-2 text-sm font-medium text-zinc-300 transition-colors hover:bg-zinc-800 hover:text-white disabled:opacity-50"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={onConfirm}
            disabled={isUploading}
            className="inline-flex items-center gap-2 rounded-lg bg-[#10b981] px-4 py-2 text-sm font-semibold text-white transition-colors hover:bg-[#059669] disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400"
          >
            {isUploading && <Loader2 className="h-4 w-4 animate-spin" />}
            <span>{isUploading ? 'Uploading...' : 'Confirm Upload'}</span>
          </button>
        </div>
      </div>
    </div>
  );
}
