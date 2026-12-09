import { initializeApp } from 'firebase/app';
import {
  browserLocalPersistence,
  getAuth,
  GoogleAuthProvider,
  onAuthStateChanged,
  setPersistence,
  signInWithPopup,
  signOut,
  type User,
} from 'firebase/auth';
import firebaseConfig from '@/firebase-applet-config.json';

export const GOOGLE_DRIVE_SCOPES = [
  'https://www.googleapis.com/auth/drive.file',
  'https://www.googleapis.com/auth/drive.readonly',
  'https://www.googleapis.com/auth/spreadsheets',
] as const;

const DRIVE_TOKEN_LIFETIME_MS = 55 * 60 * 1000;

const app = initializeApp(firebaseConfig);
export const auth = getAuth(app);

void setPersistence(auth, browserLocalPersistence).catch(() => {
  // Ignore persistence errors in restricted browser contexts
});

function createGoogleDriveProvider(options?: {
  promptMode?: 'none' | 'auto' | 'select_account';
  loginHint?: string | null;
}): GoogleAuthProvider {
  const provider = new GoogleAuthProvider();
  for (const scope of GOOGLE_DRIVE_SCOPES) {
    provider.addScope(scope);
  }

  const hint = options?.loginHint?.trim();
  const params: Record<string, string> = {};

  if (options?.promptMode === 'none') {
    params.prompt = 'none';
    if (hint) {
      params.login_hint = hint;
    }
  } else if (options?.promptMode === 'select_account' || !hint) {
    params.prompt = 'select_account';
  } else {
    params.login_hint = hint;
  }

  provider.setCustomParameters(params);
  return provider;
}

export const googleProvider = createGoogleDriveProvider({
  promptMode: 'select_account',
});

// In-memory only OAuth access token cache (never persisted to storage)
let cachedDriveAccessToken: string | null = null;
let cachedDriveTokenExpiresAt = 0;
let inFlightDriveAuthPromise: Promise<{
  user: User;
  accessToken: string | null;
}> | null = null;

onAuthStateChanged(auth, (user) => {
  if (!user) {
    cachedDriveAccessToken = null;
    cachedDriveTokenExpiresAt = 0;
  }
});

export function getDriveAccessToken(): string | null {
  if (!cachedDriveAccessToken) return null;
  if (cachedDriveTokenExpiresAt > 0 && Date.now() >= cachedDriveTokenExpiresAt) {
    cachedDriveAccessToken = null;
    cachedDriveTokenExpiresAt = 0;
    return null;
  }
  return cachedDriveAccessToken;
}

export function clearDriveAccessToken(): void {
  cachedDriveAccessToken = null;
  cachedDriveTokenExpiresAt = 0;
}

function storeDriveAccessToken(accessToken: string | null): void {
  if (accessToken) {
    cachedDriveAccessToken = accessToken;
    cachedDriveTokenExpiresAt = Date.now() + DRIVE_TOKEN_LIFETIME_MS;
  }
}

export async function trySilentDriveReconnect(): Promise<string | null> {
  const existing = getDriveAccessToken();
  if (existing) return existing;

  const currentUser = auth.currentUser;
  if (!currentUser?.email) return null;

  if (inFlightDriveAuthPromise) {
    try {
      const pending = await inFlightDriveAuthPromise;
      return pending.accessToken;
    } catch {
      return null;
    }
  }

  const provider = createGoogleDriveProvider({
    promptMode: 'none',
    loginHint: currentUser.email,
  });

  const silentPromise = signInWithPopup(auth, provider).then((result) => {
    const credential = GoogleAuthProvider.credentialFromResult(result);
    const accessToken = credential?.accessToken ?? null;
    storeDriveAccessToken(accessToken);
    return {
      user: result.user,
      accessToken,
    };
  });

  inFlightDriveAuthPromise = silentPromise;
  try {
    const res = await silentPromise;
    return res.accessToken;
  } catch {
    return null;
  } finally {
    if (inFlightDriveAuthPromise === silentPromise) {
      inFlightDriveAuthPromise = null;
    }
  }
}

export async function signInWithGoogleDrive(options?: {
  forceAccountSelect?: boolean;
}): Promise<{
  user: User;
  accessToken: string | null;
}> {
  if (inFlightDriveAuthPromise && !options?.forceAccountSelect) {
    return inFlightDriveAuthPromise;
  }

  const currentEmail = auth.currentUser?.email ?? null;
  const provider = createGoogleDriveProvider({
    promptMode:
      options?.forceAccountSelect || !currentEmail ? 'select_account' : 'auto',
    loginHint: options?.forceAccountSelect ? null : currentEmail,
  });

  const authPromise = signInWithPopup(auth, provider).then((result) => {
    const credential = GoogleAuthProvider.credentialFromResult(result);
    const accessToken = credential?.accessToken ?? null;
    storeDriveAccessToken(accessToken);
    return {
      user: result.user,
      accessToken,
    };
  });

  inFlightDriveAuthPromise = authPromise;
  try {
    return await authPromise;
  } finally {
    if (inFlightDriveAuthPromise === authPromise) {
      inFlightDriveAuthPromise = null;
    }
  }
}

export async function signOutGoogle(): Promise<void> {
  clearDriveAccessToken();
  await signOut(auth);
}
