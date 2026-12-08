import { CategoryRule, ParsedAITransaction } from '../types/finance';
import { getInMemorySessionToken, notifySessionExpired } from './authSession';
import { isLegacyAppsScriptError, postToAppsScript } from './appsScriptClient';

interface ParseRequest {
  text: string;
  categoryRules: CategoryRule[];
  referenceDate: string;
  appsScriptUrl?: string;
  signal?: AbortSignal;
}

export async function parseTransactionsWithAI(
  payload: ParseRequest,
): Promise<ParsedAITransaction[]> {
  const data = await postToAppsScript<{
    ok?: boolean;
    unauthorized?: boolean;
    transactions?: ParsedAITransaction[];
    error?: string;
  }>(
    payload.appsScriptUrl,
    {
      action: 'parseTransactions',
      token: getInMemorySessionToken(),
      text: payload.text,
      categoryRules: payload.categoryRules,
      referenceDate: payload.referenceDate,
    },
    { signal: payload.signal },
  );

  if (data.unauthorized) {
    notifySessionExpired();
    throw new Error(
      data.error || 'Sesi Anda telah berakhir. Silakan masukkan sandi kembali.',
    );
  }

  if (data.ok === false || data.error) {
    const rawErr = String(data.error || '');
    if (isLegacyAppsScriptError(rawErr)) {
      throw new Error(
        'Fitur Input Teks AI memerlukan pembaruan kode Google Apps Script. Buka menu "Setup Apps Script", salin kode terbaru ke Spreadsheet lalu Deploy New Version, dan isi GEMINI_API_KEY di Project Settings > Script Properties.',
      );
    }
    throw new Error(rawErr || 'Gagal memproses teks AI melalui Apps Script.');
  }

  return Array.isArray(data.transactions) ? data.transactions : [];
}
