import React, { useEffect, useState } from 'react';
import { Check, Copy, Link2, X } from 'lucide-react';
import {
  APPS_SCRIPT_CODE,
  cleanAppsScriptUrl,
  isValidAppsScriptUrl,
} from '../lib/appsScriptTemplate';

interface WriteSetupModalProps {
  isOpen: boolean;
  currentUrl: string;
  errorMessage: string | null;
  onClose: () => void;
  onSaveAppsScriptUrl: (url: string) => void;
}

export const WriteSetupModal: React.FC<WriteSetupModalProps> = ({
  isOpen,
  currentUrl,
  errorMessage,
  onClose,
  onSaveAppsScriptUrl,
}) => {
  const [urlInput, setUrlInput] = useState(currentUrl);
  const [copied, setCopied] = useState(false);
  const [localError, setLocalError] = useState<string | null>(null);

  useEffect(() => {
    if (isOpen) {
      setUrlInput(currentUrl);
      setLocalError(null);
    }
  }, [isOpen, currentUrl]);

  if (!isOpen) return null;

  const handleCopyCode = async () => {
    try {
      await navigator.clipboard.writeText(APPS_SCRIPT_CODE);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      setLocalError('Gagal menyalin otomatis. Silakan blok dan salin kode di atas.');
    }
  };

  const handleSubmitUrl = (e: React.FormEvent) => {
    e.preventDefault();
    const cleaned = cleanAppsScriptUrl(urlInput);
    if (!isValidAppsScriptUrl(cleaned)) {
      setLocalError(
        'URL harus berupa link Web App Apps Script (diawali https://script.google.com/macros/s/... dan diakhiri /exec).',
      );
      return;
    }
    setLocalError(null);
    onSaveAppsScriptUrl(cleaned);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-slate-900/45 backdrop-blur-[1px] sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="write-setup-title"
    >
      <div className="bg-white border border-slate-200 rounded-t-3xl sm:rounded-2xl max-w-2xl w-full overflow-hidden shadow-xl max-h-[92dvh] flex flex-col">
        <div className="w-10 h-1.5 bg-slate-300 rounded-full mx-auto mt-2.5 mb-0.5 sm:hidden shrink-0" />

        <div className="px-4 sm:px-6 py-3.5 sm:py-4 border-b border-slate-200 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <Link2 className="w-5 h-5 text-[#1E3A8A] shrink-0" />
            <h2
              id="write-setup-title"
              className="text-base font-semibold text-slate-900 truncate"
            >
              Setup Simpan Tanpa Login (Apps Script)
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup pengaturan tulis"
            className="min-h-[44px] min-w-[44px] flex items-center justify-center text-slate-400 hover:text-slate-700 rounded-xl transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-4 sm:p-6 pb-safe overflow-y-auto space-y-5 text-sm">
          <p className="text-slate-600 leading-relaxed">
            Agar aplikasi web statis ini bisa langsung{' '}
            <strong>membaca, input, edit, hapus</strong> ke Google Sheets dan
            menjalankan <strong>Input Teks AI</strong> secara gratis tanpa
            server Node.js, pasang Google Apps Script berikut di spreadsheet Anda
            lalu tambahkan{' '}
            <code className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-800 text-xs font-mono">
              GEMINI_API_KEY
            </code>{' '}
            pada <strong>Project Settings &rarr; Script Properties</strong> di
            Apps Script:
          </p>

          <div className="space-y-2.5">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <span className="text-xs font-semibold text-slate-800 leading-relaxed">
                1. Spreadsheet &rarr; Ekstensi &rarr; Apps Script &rarr; jalankan
                fungsi <code className="font-mono">izinkanAksesAI</code> (Run 1x)
                &rarr; Deploy Web App (Anyone; jika memperbarui kode, pilih{' '}
                <em>Manage deployments &rarr; Edit &rarr; New version</em>):
              </span>
              <button
                type="button"
                onClick={() => void handleCopyCode()}
                className="inline-flex items-center justify-center gap-1.5 px-3 py-2 min-h-[40px] text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-xl transition-colors whitespace-nowrap shrink-0"
              >
                {copied ? (
                  <Check className="w-4 h-4 text-emerald-600" />
                ) : (
                  <Copy className="w-4 h-4" />
                )}
                <span>{copied ? 'Kode Tersalin' : 'Salin Kode Script'}</span>
              </button>
            </div>
            <pre className="bg-slate-900 text-slate-100 rounded-xl p-3.5 text-[11px] font-mono overflow-x-auto leading-relaxed max-h-[220px]">
              {APPS_SCRIPT_CODE}
            </pre>
          </div>

          <form onSubmit={handleSubmitUrl} className="space-y-3">
            <label
              htmlFor="apps-script-url"
              className="block text-xs font-semibold text-slate-800"
            >
              2. Tempel URL Web App (/exec) di sini:
            </label>
            <div className="flex flex-col sm:flex-row gap-2.5">
              <input
                id="apps-script-url"
                type="url"
                value={urlInput}
                onChange={(e) => {
                  setUrlInput(e.target.value);
                  setLocalError(null);
                }}
                placeholder="https://script.google.com/macros/s/.../exec"
                className="flex-1 rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 min-h-[44px] text-base sm:text-sm font-mono text-slate-900 focus:border-[#1E3A8A] focus:outline-none"
              />
              <button
                type="submit"
                className="px-5 py-2.5 min-h-[44px] text-sm font-semibold text-white bg-[#1E3A8A] rounded-xl hover:bg-blue-900 transition-colors whitespace-nowrap shrink-0"
              >
                Simpan URL
              </button>
            </div>
          </form>

          {(localError || errorMessage) && (
            <div
              role="alert"
              className="rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800"
            >
              {localError || errorMessage}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
