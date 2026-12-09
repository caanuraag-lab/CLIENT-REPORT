import { AlertTriangle, Loader2, Mail, Send, X } from 'lucide-react';

export interface EmailDispatchItem {
  rowNumber: number;
  to: string;
  fileName: string;
  subjectPreview: string;
}

export interface EmailDispatchRequest {
  mode: 'draft' | 'send';
  items: EmailDispatchItem[];
}

interface EmailDispatchConfirmModalProps {
  request: EmailDispatchRequest | null;
  isDispatching: boolean;
  progressText?: string;
  onConfirm: () => void;
  onCancel: () => void;
}

export function EmailDispatchConfirmModal({
  request,
  isDispatching,
  progressText,
  onConfirm,
  onCancel,
}: EmailDispatchConfirmModalProps) {
  if (!request) return null;

  const isSend = request.mode === 'send';
  const count = request.items.length;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="email-dispatch-confirm-title"
    >
      <div className="w-full max-w-lg rounded-xl border border-zinc-800 bg-[#14161f] shadow-2xl">
        <div className="flex items-start justify-between gap-4 border-b border-zinc-800 px-6 py-4">
          <div className="flex items-center gap-2.5">
            {isSend ? (
              <Send className="h-4 w-4 shrink-0 text-emerald-400" />
            ) : (
              <Mail className="h-4 w-4 shrink-0 text-indigo-400" />
            )}
            <h2
              id="email-dispatch-confirm-title"
              className="text-base font-semibold text-white"
            >
              {isSend
                ? `Send ${count} Confirmation Email${count === 1 ? '' : 's'} via Gmail?`
                : `Create ${count} Gmail Draft${count === 1 ? '' : 's'} with Attachment${count === 1 ? '' : 's'}?`}
            </h2>
          </div>
          <button
            type="button"
            onClick={onCancel}
            disabled={isDispatching}
            className="rounded-lg p-1 text-zinc-400 transition-colors hover:bg-zinc-800 hover:text-white disabled:opacity-50"
            aria-label="Close confirmation dialog"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="px-6 py-4 text-sm text-zinc-300 space-y-3">
          {isSend ? (
            <div className="flex items-start gap-2.5 rounded-lg border border-amber-500/30 bg-amber-950/30 px-3.5 py-2.5 text-xs text-amber-200">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-400" />
              <span>
                This will immediately send{' '}
                <strong className="font-semibold text-white tabular-nums">{count}</strong>{' '}
                email{count === 1 ? '' : 's'} from your connected Gmail account with each
                client&apos;s confirmation document attached. Sent emails cannot be undone.
              </span>
            </div>
          ) : (
            <p className="text-xs text-zinc-300">
              This will create{' '}
              <strong className="font-semibold text-white tabular-nums">{count}</strong>{' '}
              draft email{count === 1 ? '' : 's'} in your Gmail Drafts folder with each
              client&apos;s generated confirmation document attached, ready for you to
              review and send.
            </p>
          )}

          <div className="rounded-lg border border-zinc-800 bg-[#0c0e14] p-3">
            <p className="text-xs text-zinc-400">
              Recipients &amp; Attachments ({count}):
            </p>
            <ul className="mt-2 max-h-48 space-y-2 overflow-y-auto text-xs">
              {request.items.map((item) => (
                <li
                  key={item.rowNumber}
                  className="flex flex-col gap-0.5 border-b border-zinc-800/70 pb-2 last:border-b-0 last:pb-0"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="truncate font-medium text-zinc-100">
                      {item.to}
                    </span>
                    <span className="shrink-0 font-mono text-[11px] text-violet-300">
                      {item.fileName}
                    </span>
                  </div>
                  <span className="truncate text-[11px] text-zinc-500">
                    Subject: {item.subjectPreview}
                  </span>
                </li>
              ))}
            </ul>
          </div>

          {isDispatching && progressText && (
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
            disabled={isDispatching}
            className="rounded-lg px-4 py-2 text-sm font-medium text-zinc-300 transition-colors hover:bg-zinc-800 hover:text-white disabled:opacity-50"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={onConfirm}
            disabled={isDispatching}
            className={`inline-flex items-center gap-2 rounded-lg px-4 py-2 text-sm font-semibold text-white transition-colors disabled:cursor-not-allowed disabled:bg-zinc-700 disabled:text-zinc-400 ${
              isSend
                ? 'bg-[#10b981] hover:bg-[#059669]'
                : 'bg-[#6366f1] hover:bg-[#4f46e5]'
            }`}
          >
            {isDispatching && <Loader2 className="h-4 w-4 animate-spin" />}
            <span>
              {isDispatching
                ? isSend
                  ? 'Sending...'
                  : 'Creating Drafts...'
                : isSend
                  ? `Confirm & Send (${count})`
                  : `Confirm & Create Draft${count === 1 ? '' : 's'} (${count})`}
            </span>
          </button>
        </div>
      </div>
    </div>
  );
}
