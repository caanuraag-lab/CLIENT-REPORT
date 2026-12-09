import { getCachedDriveAccessToken } from './googleDrive';

const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

/**
 * Validates one or more comma/semicolon-separated email addresses.
 */
export function parseValidEmails(raw: string): string[] {
  const parts = raw
    .split(/[,;]+/)
    .map((s) => s.trim())
    .filter((s) => s.length > 0);
  if (parts.length === 0) return [];
  return parts.every((email) => EMAIL_PATTERN.test(email)) ? parts : [];
}

export function isValidEmailInput(raw: string): boolean {
  return parseValidEmails(raw).length > 0;
}

/**
 * Replaces [FieldName] tokens inside an email subject or body using
 * the client's Excel row values plus [File_Name].
 */
export function interpolateEmailTemplate(
  templateText: string,
  rowData: Record<string, string>,
  fileName: string
): string {
  const baseName = fileName.replace(/\.(pdf|docx)$/i, '');
  return templateText.replace(/\[\s*([A-Za-z0-9_ ]+?)\s*\]/g, (match, rawKey: string) => {
    const key = rawKey.trim();
    if (key === 'File_Name') {
      return rowData['File_Name']?.trim() || baseName;
    }
    if (Object.prototype.hasOwnProperty.call(rowData, key)) {
      return rowData[key] ?? '';
    }
    return match;
  });
}

/**
 * Converts arbitrary binary bytes to standard base64 using safe chunking
 * so large PDF/DOCX files never overflow the JS call stack.
 */
function uint8ArrayToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  const chunks: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
    let binary = '';
    for (let j = 0; j < slice.length; j++) {
      binary += String.fromCharCode(slice[j]);
    }
    chunks.push(binary);
  }
  return btoa(chunks.join(''));
}

function utf8ToBase64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  return uint8ArrayToBase64(bytes);
}

function wrapBase64Lines(base64: string, lineLength = 76): string {
  const lines: string[] = [];
  for (let i = 0; i < base64.length; i += lineLength) {
    lines.push(base64.slice(i, i + lineLength));
  }
  return lines.join('\r\n');
}

function sanitizeHeaderValue(value: string): string {
  return value.replace(/[\r\n]+/g, ' ').trim();
}

function encodeMimeWordUtf8(value: string): string {
  const clean = sanitizeHeaderValue(value);
  return `=?UTF-8?B?${utf8ToBase64(clean)}?=`;
}

/**
 * Builds an RFC 2822 multipart/mixed email with UTF-8 plain text body and a
 * base64-encoded binary attachment, then encodes the full message as base64url
 * ready for the Gmail REST API (`raw` field).
 */
export function buildRawMimeEmailWithAttachment(params: {
  to: string;
  subject: string;
  body: string;
  attachmentName: string;
  attachmentMimeType: string;
  attachmentBytes: Uint8Array;
}): string {
  const safeTo = sanitizeHeaderValue(params.to);
  const encodedSubject = encodeMimeWordUtf8(params.subject);
  const safeAttachmentName = sanitizeHeaderValue(params.attachmentName).replace(/"/g, "'");
  const boundary = `ecgp_mime_${Date.now()}_${Math.random().toString(16).slice(2)}`;

  const bodyBase64 = wrapBase64Lines(utf8ToBase64(params.body));
  const attachmentBase64 = wrapBase64Lines(uint8ArrayToBase64(params.attachmentBytes));

  const mimeMessage = [
    `To: ${safeTo}`,
    `Subject: ${encodedSubject}`,
    'MIME-Version: 1.0',
    `Content-Type: multipart/mixed; boundary="${boundary}"`,
    '',
    `--${boundary}`,
    'Content-Type: text/plain; charset="UTF-8"',
    'Content-Transfer-Encoding: base64',
    '',
    bodyBase64,
    '',
    `--${boundary}`,
    `Content-Type: ${params.attachmentMimeType}; name="${safeAttachmentName}"`,
    `Content-Disposition: attachment; filename="${safeAttachmentName}"`,
    'Content-Transfer-Encoding: base64',
    '',
    attachmentBase64,
    '',
    `--${boundary}--`,
    '',
  ].join('\r\n');

  const mimeBytes = new TextEncoder().encode(mimeMessage);
  return uint8ArrayToBase64(mimeBytes)
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/g, '');
}

async function parseGmailError(response: Response): Promise<string> {
  if (response.status === 401) {
    return 'Your Google session expired. Please sign in with Google again.';
  }
  if (response.status === 403) {
    return 'Gmail permission was not granted for this session. Please disconnect and sign in with Google again to approve Gmail access.';
  }
  try {
    const data = (await response.json()) as { error?: { message?: string } };
    if (data?.error?.message) {
      return `Gmail error: ${data.error.message}`;
    }
  } catch {
    // Fallback to HTTP status
  }
  return `Gmail request failed (HTTP ${response.status}).`;
}

/**
 * Creates a Gmail Draft containing the confirmation message and generated attachment.
 */
export async function createGmailDraftWithAttachment(params: {
  to: string;
  subject: string;
  body: string;
  attachmentName: string;
  attachmentMimeType: string;
  attachmentBytes: Uint8Array;
}): Promise<{ draftId: string; messageId: string }> {
  const token = getCachedDriveAccessToken();
  if (!token) {
    throw new Error('Sign in with Google first to create Gmail drafts.');
  }

  const raw = buildRawMimeEmailWithAttachment(params);
  const response = await fetch('https://gmail.googleapis.com/gmail/v1/users/me/drafts', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      message: { raw },
    }),
  });

  if (!response.ok) {
    throw new Error(await parseGmailError(response));
  }

  const data = (await response.json()) as { id: string; message?: { id?: string } };
  return {
    draftId: data.id,
    messageId: data.message?.id ?? data.id,
  };
}

/**
 * Directly sends an email with the generated confirmation document attached via Gmail.
 */
export async function sendGmailWithAttachment(params: {
  to: string;
  subject: string;
  body: string;
  attachmentName: string;
  attachmentMimeType: string;
  attachmentBytes: Uint8Array;
}): Promise<{ messageId: string }> {
  const token = getCachedDriveAccessToken();
  if (!token) {
    throw new Error('Sign in with Google first to send emails via Gmail.');
  }

  const raw = buildRawMimeEmailWithAttachment(params);
  const response = await fetch(
    'https://gmail.googleapis.com/gmail/v1/users/me/messages/send',
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ raw }),
    }
  );

  if (!response.ok) {
    throw new Error(await parseGmailError(response));
  }

  const data = (await response.json()) as { id: string };
  return { messageId: data.id };
}
