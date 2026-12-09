import { initializeApp, getApps, type FirebaseApp } from 'firebase/app';
import {
  getAuth,
  signInWithPopup,
  GoogleAuthProvider,
  onAuthStateChanged,
  type Auth,
  type User,
} from 'firebase/auth';
import firebaseConfig from '../../firebase-applet-config.json';
import type { DriveFileItem } from '../types/confirmation';

const SCOPES = [
  'https://www.googleapis.com/auth/drive.readonly',
  'https://www.googleapis.com/auth/drive.file',
  'https://www.googleapis.com/auth/gmail.compose',
];

const GOOGLE_DOC_MIME = 'application/vnd.google-apps.document';
const GOOGLE_SHEET_MIME = 'application/vnd.google-apps.spreadsheet';
const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const XLSX_MIME =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const XLS_MIME = 'application/vnd.ms-excel';
const PDF_MIME = 'application/pdf';

let appInstance: FirebaseApp | null = null;
let authInstance: Auth | null = null;
let isSigningIn = false;
// Access token is cached strictly in memory (never in localStorage or sessionStorage)
let cachedAccessToken: string | null = null;

function ensureAuth(): Auth | null {
  try {
    if (!appInstance) {
      appInstance =
        getApps().length > 0 ? getApps()[0] : initializeApp(firebaseConfig);
    }
    if (!authInstance) {
      authInstance = getAuth(appInstance);
    }
    return authInstance;
  } catch {
    return null;
  }
}

function createGoogleProvider(): GoogleAuthProvider {
  const provider = new GoogleAuthProvider();
  for (const scope of SCOPES) {
    provider.addScope(scope);
  }
  return provider;
}

export function initGoogleDriveAuth(
  onAuthSuccess?: (user: User, token: string) => void,
  onAuthCleared?: () => void
): () => void {
  const auth = ensureAuth();
  if (!auth) {
    onAuthCleared?.();
    return () => {};
  }

  return onAuthStateChanged(auth, (user: User | null) => {
    if (user) {
      if (cachedAccessToken) {
        onAuthSuccess?.(user, cachedAccessToken);
      } else if (!isSigningIn) {
        cachedAccessToken = null;
        onAuthCleared?.();
      }
    } else {
      cachedAccessToken = null;
      onAuthCleared?.();
    }
  });
}

export async function signInWithGoogleDrive(): Promise<{
  user: User;
  accessToken: string;
}> {
  const auth = ensureAuth();
  if (!auth) {
    throw new Error(
      'Google Drive sign-in is unavailable while offline. You can continue using local files.'
    );
  }

  try {
    isSigningIn = true;
    const provider = createGoogleProvider();
    const result = await signInWithPopup(auth, provider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error('Could not retrieve Google Drive access token.');
    }
    cachedAccessToken = credential.accessToken;
    return { user: result.user, accessToken: cachedAccessToken };
  } catch (err) {
    const message =
      err instanceof Error ? err.message : 'Google sign-in was cancelled or failed.';
    if (message.includes('popup-closed-by-user')) {
      throw new Error('Sign-in popup was closed before completing.');
    }
    if (message.includes('network-request-failed')) {
      throw new Error(
        'Cannot reach Google while offline. Local file processing still works.'
      );
    }
    throw new Error(message);
  } finally {
    isSigningIn = false;
  }
}

export function getCachedDriveAccessToken(): string | null {
  return cachedAccessToken;
}

export async function disconnectGoogleDrive(): Promise<void> {
  const auth = ensureAuth();
  cachedAccessToken = null;
  if (auth) {
    try {
      await auth.signOut();
    } catch {
      // Ignore sign-out errors when offline
    }
  }
}

function escapeDriveQueryValue(val: string): string {
  return val.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

/**
 * Lists files in the user's Google Drive matching either template types
 * (.docx, .pdf, Google Docs) or spreadsheet types (.xlsx, .xls, Google Sheets).
 */
export async function listDriveFiles(
  kind: 'template' | 'excel',
  searchQuery = ''
): Promise<DriveFileItem[]> {
  const token = cachedAccessToken;
  if (!token) {
    throw new Error('Sign in with Google to browse files in Google Drive.');
  }

  const mimeFilter =
    kind === 'template'
      ? `(mimeType='${PDF_MIME}' or mimeType='${DOCX_MIME}' or mimeType='${GOOGLE_DOC_MIME}')`
      : `(mimeType='${XLSX_MIME}' or mimeType='${XLS_MIME}' or mimeType='${GOOGLE_SHEET_MIME}')`;

  const clauses = ['trashed = false', mimeFilter];
  const trimmedSearch = searchQuery.trim();
  if (trimmedSearch.length > 0) {
    clauses.push(`name contains '${escapeDriveQueryValue(trimmedSearch)}'`);
  }

  const params = new URLSearchParams({
    q: clauses.join(' and '),
    fields: 'files(id,name,mimeType,modifiedTime,size)',
    orderBy: 'modifiedTime desc',
    pageSize: '30',
  });

  const response = await fetch(
    `https://www.googleapis.com/drive/v3/files?${params.toString()}`,
    {
      headers: { Authorization: `Bearer ${token}` },
    }
  );

  if (response.status === 401) {
    cachedAccessToken = null;
    throw new Error('Your Google Drive session expired. Please sign in again.');
  }

  if (!response.ok) {
    throw new Error(`Could not list Google Drive files (HTTP ${response.status}).`);
  }

  const payload = (await response.json()) as { files?: DriveFileItem[] };
  return payload.files ?? [];
}

/**
 * Downloads file bytes from Google Drive. Native Google Docs are exported as
 * .docx and Google Sheets are exported as .xlsx automatically.
 */
export async function downloadDriveFileBytes(
  file: DriveFileItem
): Promise<{ bytes: Uint8Array; resolvedName: string }> {
  const token = cachedAccessToken;
  if (!token) {
    throw new Error('Sign in with Google to download files from Google Drive.');
  }

  let url: string;
  let resolvedName = file.name;

  if (file.mimeType === GOOGLE_DOC_MIME) {
    url = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(
      file.id
    )}/export?mimeType=${encodeURIComponent(DOCX_MIME)}`;
    if (!resolvedName.toLowerCase().endsWith('.docx')) {
      resolvedName = `${resolvedName}.docx`;
    }
  } else if (file.mimeType === GOOGLE_SHEET_MIME) {
    url = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(
      file.id
    )}/export?mimeType=${encodeURIComponent(XLSX_MIME)}`;
    if (!resolvedName.toLowerCase().endsWith('.xlsx')) {
      resolvedName = `${resolvedName}.xlsx`;
    }
  } else {
    url = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(
      file.id
    )}?alt=media`;
  }

  const response = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (response.status === 401) {
    cachedAccessToken = null;
    throw new Error('Your Google Drive session expired. Please sign in again.');
  }

  if (!response.ok) {
    throw new Error(`Could not download "${file.name}" from Google Drive (HTTP ${response.status}).`);
  }

  const buffer = await response.arrayBuffer();
  return { bytes: new Uint8Array(buffer), resolvedName };
}

/**
 * Creates a folder in Google Drive and returns its ID and web link.
 */
export async function createDriveFolder(
  folderName: string
): Promise<{ id: string; name: string }> {
  const token = cachedAccessToken;
  if (!token) {
    throw new Error('Sign in with Google to save files to Google Drive.');
  }

  const response = await fetch('https://www.googleapis.com/drive/v3/files', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      name: folderName,
      mimeType: 'application/vnd.google-apps.folder',
    }),
  });

  if (response.status === 401) {
    cachedAccessToken = null;
    throw new Error('Your Google Drive session expired. Please sign in again.');
  }

  if (!response.ok) {
    throw new Error(`Could not create Google Drive folder (HTTP ${response.status}).`);
  }

  return (await response.json()) as { id: string; name: string };
}

/**
 * Uploads a single binary file to Google Drive via multipart upload.
 */
export async function uploadFileToDrive(
  fileName: string,
  bytes: Uint8Array,
  mimeType: string,
  parentFolderId?: string
): Promise<{ id: string; name: string }> {
  const token = cachedAccessToken;
  if (!token) {
    throw new Error('Sign in with Google to upload files to Google Drive.');
  }

  const metadata: { name: string; mimeType: string; parents?: string[] } = {
    name: fileName,
    mimeType,
  };
  if (parentFolderId) {
    metadata.parents = [parentFolderId];
  }

  const boundary = `-------ecgp_${Date.now()}_${Math.random().toString(16).slice(2)}`;
  const metadataPart =
    `--${boundary}\r\n` +
    `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
    `${JSON.stringify(metadata)}\r\n` +
    `--${boundary}\r\n` +
    `Content-Type: ${mimeType}\r\n\r\n`;
  const closingPart = `\r\n--${boundary}--`;

  const bodyBlob = new Blob([metadataPart, new Uint8Array(bytes), closingPart], {
    type: `multipart/related; boundary=${boundary}`,
  });

  const response = await fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name',
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
      },
      body: bodyBlob,
    }
  );

  if (response.status === 401) {
    cachedAccessToken = null;
    throw new Error('Your Google Drive session expired. Please sign in again.');
  }

  if (!response.ok) {
    throw new Error(`Could not upload "${fileName}" to Google Drive (HTTP ${response.status}).`);
  }

  return (await response.json()) as { id: string; name: string };
}
