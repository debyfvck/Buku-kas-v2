import { isLegacyAppsScriptError, postToAppsScript } from './appsScriptClient';

let inMemorySessionToken: string | null = null;
let inMemoryAuthenticated = false;
let inMemoryExpiresAt: number | null = null;
let sessionExpiredHandler: (() => void) | null = null;

export interface SessionStatusResponse {
  authenticated: boolean;
  expiresAt?: number;
}

export function setSessionExpiredHandler(handler: (() => void) | null): void {
  sessionExpiredHandler = handler;
}

export function getInMemorySessionToken(): string | null {
  return inMemorySessionToken;
}

export function clearInMemorySessionToken(): void {
  inMemorySessionToken = null;
  inMemoryAuthenticated = false;
  inMemoryExpiresAt = null;
}

export function notifySessionExpired(): void {
  clearInMemorySessionToken();
  sessionExpiredHandler?.();
}

export async function checkSessionStatus(): Promise<SessionStatusResponse> {
  if (
    inMemoryAuthenticated &&
    inMemoryExpiresAt !== null &&
    Date.now() < inMemoryExpiresAt
  ) {
    return {
      authenticated: true,
      expiresAt: inMemoryExpiresAt,
    };
  }
  clearInMemorySessionToken();
  return { authenticated: false };
}

export async function loginWithPassword(
  password: string,
  appsScriptUrl: string,
  sessionDurationMinutes = 60,
): Promise<{ expiresAt: number }> {
  if (!password.trim() || password.length > 256) {
    throw new Error('Sandi wajib diisi (maksimal 256 karakter).');
  }

  const safeMinutes = Math.min(
    10080,
    Math.max(5, Math.round(Number(sessionDurationMinutes) || 60)),
  );

  const data = await postToAppsScript<{
    ok?: boolean;
    token?: string;
    expiresAt?: number;
    sessionDurationMinutes?: number;
    error?: string;
  }>(appsScriptUrl, {
    action: 'verifyPassword',
    password,
    sessionDurationMinutes: safeMinutes,
  });

  if (data.ok !== true) {
    const errMsg = String(data.error || '');
    if (isLegacyAppsScriptError(errMsg)) {
      throw new Error(
        'Verifikasi sandi pada Google Apps Script belum aktif. Pastikan kode Apps Script terbaru sudah dipasang dan di-deploy.',
      );
    }
    throw new Error(errMsg || 'Sandi yang Anda masukkan salah.');
  }

  const requestedExpiresAt = Date.now() + safeMinutes * 60_000;
  const serverExpiresAt =
    typeof data.expiresAt === 'number' && Number.isFinite(data.expiresAt)
      ? data.expiresAt
      : requestedExpiresAt;
  const expiresAt =
    typeof data.sessionDurationMinutes === 'number'
      ? serverExpiresAt
      : Math.min(serverExpiresAt, requestedExpiresAt);

  inMemorySessionToken = typeof data.token === 'string' ? data.token : null;
  inMemoryAuthenticated = true;
  inMemoryExpiresAt = expiresAt;

  return { expiresAt };
}

export async function logoutSession(): Promise<void> {
  clearInMemorySessionToken();
}

export async function changePasswordInAppsScript(
  currentPassword: string,
  newPassword: string,
  appsScriptUrl: string,
  sessionDurationMinutes = 60,
): Promise<{ expiresAt: number }> {
  if (!currentPassword.trim()) {
    throw new Error('Masukkan sandi saat ini terlebih dahulu.');
  }
  const trimmedNew = newPassword.trim();
  if (trimmedNew.length < 4 || trimmedNew.length > 128) {
    throw new Error('Sandi baru harus terdiri dari 4 hingga 128 karakter.');
  }

  const safeMinutes = Math.min(
    10080,
    Math.max(5, Math.round(Number(sessionDurationMinutes) || 60)),
  );

  const data = await postToAppsScript<{
    ok?: boolean;
    unauthorized?: boolean;
    token?: string;
    expiresAt?: number;
    sessionDurationMinutes?: number;
    error?: string;
  }>(appsScriptUrl, {
    action: 'changePassword',
    token: getInMemorySessionToken(),
    currentPassword,
    newPassword: trimmedNew,
    sessionDurationMinutes: safeMinutes,
  });

  if (data.unauthorized) {
    notifySessionExpired();
    throw new Error(
      data.error || 'Sesi Anda telah berakhir. Silakan masukkan sandi kembali.',
    );
  }

  if (data.ok !== true) {
    const rawErr = String(data.error || '');
    if (isLegacyAppsScriptError(rawErr)) {
      throw new Error(
        'Fitur ubah sandi memerlukan kode Apps Script terbaru. Salin kode dari menu "Setup Apps Script" lalu Deploy New Version.',
      );
    }
    throw new Error(rawErr || 'Gagal mengubah sandi masuk.');
  }

  const requestedExpiresAt = Date.now() + safeMinutes * 60_000;
  const serverExpiresAt =
    typeof data.expiresAt === 'number' && Number.isFinite(data.expiresAt)
      ? data.expiresAt
      : requestedExpiresAt;
  const expiresAt =
    typeof data.sessionDurationMinutes === 'number'
      ? serverExpiresAt
      : Math.min(serverExpiresAt, requestedExpiresAt);

  if (typeof data.token === 'string' && data.token) {
    inMemorySessionToken = data.token;
  }
  inMemoryAuthenticated = true;
  inMemoryExpiresAt = expiresAt;

  return { expiresAt };
}

export async function updateSessionDurationInAppsScript(
  minutes: number,
  appsScriptUrl: string,
): Promise<{
  expiresAt: number;
  syncedToServer: boolean;
  requiresAppsScriptUpdate?: boolean;
}> {
  const safeMinutes = Math.min(
    10080,
    Math.max(5, Math.round(Number(minutes) || 60)),
  );
  const requestedExpiresAt = Date.now() + safeMinutes * 60_000;

  const data = await postToAppsScript<{
    ok?: boolean;
    unauthorized?: boolean;
    token?: string;
    expiresAt?: number;
    error?: string;
  }>(appsScriptUrl, {
    action: 'updateSessionDuration',
    token: getInMemorySessionToken(),
    minutes: safeMinutes,
  });

  if (data.unauthorized) {
    notifySessionExpired();
    throw new Error(
      data.error || 'Sesi Anda telah berakhir. Silakan masukkan sandi kembali.',
    );
  }

  if (data.ok === true) {
    const serverExpiresAt =
      typeof data.expiresAt === 'number' && Number.isFinite(data.expiresAt)
        ? data.expiresAt
        : requestedExpiresAt;
    if (typeof data.token === 'string' && data.token) {
      inMemorySessionToken = data.token;
    }
    inMemoryAuthenticated = true;
    inMemoryExpiresAt = serverExpiresAt;
    return { expiresAt: serverExpiresAt, syncedToServer: true };
  }

  const rawErr = String(data.error || '');
  if (isLegacyAppsScriptError(rawErr)) {
    const capped = Math.min(
      inMemoryExpiresAt ?? Date.now() + 3600_000,
      requestedExpiresAt,
    );
    inMemoryExpiresAt = capped;
    return {
      expiresAt: capped,
      syncedToServer: false,
      requiresAppsScriptUpdate: safeMinutes > 60,
    };
  }

  throw new Error(rawErr || 'Gagal memperbarui waktu sesi logout.');
}
