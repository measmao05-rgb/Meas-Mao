import { initializeApp } from 'firebase/app';
import { getAuth, GoogleAuthProvider, signInWithPopup, type User } from 'firebase/auth';
import { doc, getDocFromServer, initializeFirestore } from 'firebase/firestore';
import firebaseConfig from '../../firebase-applet-config.json';

export const SCOPES = [
  'https://www.googleapis.com/auth/spreadsheets',
] as const;

const app = initializeApp(firebaseConfig);
export const db = initializeFirestore(
  app,
  { experimentalForceLongPolling: true },
  firebaseConfig.firestoreDatabaseId
);
export const auth = getAuth(app);
export const googleProvider = new GoogleAuthProvider();
SCOPES.forEach((scope) => googleProvider.addScope(scope));

// Strict in-memory cache for Google Workspace OAuth access token (never localStorage/sessionStorage)
let cachedGoogleAccessToken: string | null = null;

export function getGoogleAccessToken(): string | null {
  return cachedGoogleAccessToken;
}

export function clearGoogleAccessToken(): void {
  cachedGoogleAccessToken = null;
}

export async function signInWithGoogleSheets(forceConsent = false): Promise<{
  user: User;
  accessToken: string | null;
}> {
  const provider = new GoogleAuthProvider();
  SCOPES.forEach((scope) => provider.addScope(scope));

  const params: Record<string, string> = {
    prompt: forceConsent ? 'consent' : 'select_account',
  };
  if (forceConsent && auth.currentUser?.email) {
    params.login_hint = auth.currentUser.email;
  }
  provider.setCustomParameters(params);

  const result = await signInWithPopup(auth, provider);
  const credential = GoogleAuthProvider.credentialFromResult(result);
  cachedGoogleAccessToken = credential?.accessToken ?? null;
  return {
    user: result.user,
    accessToken: cachedGoogleAccessToken,
  };
}

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export const FIRESTORE_UPGRADE_URL = `https://console.firebase.google.com/project/${firebaseConfig.projectId}/firestore/databases/${firebaseConfig.firestoreDatabaseId}/data?openUpgradeDialog=true`;

export const FIRESTORE_QUOTA_ERROR_MESSAGE =
  'ប្រព័ន្ធបានប្រើប្រាស់ចំនួនការសរសេរទិន្នន័យប្រចាំថ្ងៃរបស់ Firestore (Free Tier) អស់កំណត់ហើយ។ កូតានឹងកំណត់ឡើងវិញនៅថ្ងៃស្អែក (ម៉ោងអធ្រាត្រ Pacific)។';

let firestoreQuotaExceededFlag = false;
const quotaListeners = new Set<() => void>();

export function isFirestoreQuotaExceeded(): boolean {
  return firestoreQuotaExceededFlag;
}

export function subscribeFirestoreQuotaError(listener: () => void): () => void {
  quotaListeners.add(listener);
  return () => {
    quotaListeners.delete(listener);
  };
}

export function isFirestoreQuotaExceededError(error: unknown): boolean {
  const msg = error instanceof Error ? error.message : String(error ?? '');
  const code =
    typeof error === 'object' && error !== null && 'code' in error
      ? String((error as { code?: unknown }).code ?? '')
      : '';
  return (
    code === 'resource-exhausted' ||
    /resource-exhausted|Quota limit exceeded|Quota exceeded|Free daily (?:read|write) units/i.test(
      msg
    )
  );
}

export function markFirestoreQuotaExceeded(): void {
  if (!firestoreQuotaExceededFlag) {
    firestoreQuotaExceededFlag = true;
    for (const listener of quotaListeners) {
      try {
        listener();
      } catch {
        // Ignore listener errors
      }
    }
  }
}

export function assertFirestoreWriteAllowed(): void {
  if (firestoreQuotaExceededFlag) {
    throw new Error(FIRESTORE_QUOTA_ERROR_MESSAGE);
  }
}

export function reportFirestoreWarning(label: string, error: unknown): void {
  if (isFirestoreQuotaExceededError(error)) {
    markFirestoreQuotaExceeded();
  }
  console.warn(label, error);
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  if (isFirestoreQuotaExceededError(error)) {
    markFirestoreQuotaExceeded();
    throw new Error(FIRESTORE_QUOTA_ERROR_MESSAGE);
  }
  throw new Error(JSON.stringify(errInfo));
}

async function testConnection() {
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
  } catch (error) {
    if (error instanceof Error && error.message.includes('the client is offline')) {
      console.error('Please check your Firebase configuration.');
    }
  }
}

void testConnection();
