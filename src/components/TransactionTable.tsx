import React, { useEffect, useState } from 'react';
import {
  AlertCircle,
  ArrowDownLeft,
  ArrowUpDown,
  ArrowUpRight,
  ChevronLeft,
  ChevronRight,
  Loader2,
  Pencil,
  Plus,
  RotateCcw,
  Trash2,
  X,
} from 'lucide-react';
import { AnimatePresence, MotionConfig, motion } from 'motion/react';
import { TransactionRecord } from '../types/finance';
import { formatDisplayDate, formatIDR } from '../lib/formatters';
import { CategoryIconBadge } from './CategoryIcon';

interface TransactionTableProps {
  transactions: TransactionRecord[];
  totalAvailableCount: number;
  isSyncingHistory: boolean;
  isLoading: boolean;
  sortField: 'date' | 'amount' | 'category';
  sortDir: 'asc' | 'desc';
  filterResetKey: string;
  onToggleSort: (field: 'date' | 'amount' | 'category') => void;
  onEdit: (record: TransactionRecord) => void;
  onDelete: (record: TransactionRecord) => void;
  onRetrySync: (record: TransactionRecord) => void;
  onDismissFailedSync: (record: TransactionRecord) => void;
  onAddNew: () => void;
  onResetFilters?: () => void;
  hasActiveFilters: boolean;
}

type PageSizeOption = 50 | 100 | 250 | 'all';

const ROW_FADE_TRANSITION = { duration: 0.18, ease: 'easeOut' as const };

function getFailedActionLabel(tx: TransactionRecord): string {
  if (tx.retryKind === 'append') return 'Gagal simpan';
  if (tx.retryKind === 'delete') return 'Gagal hapus';
  return 'Gagal perbarui';
}

function getDismissButtonLabel(tx: TransactionRecord): string {
  if (tx.retryKind === 'append') return 'Batalkan';
  if (tx.retryKind === 'update') return 'Kembalikan';
  return 'Abaikan';
}

export const TransactionTable: React.FC<TransactionTableProps> = ({
  transactions,
  totalAvailableCount,
  isSyncingHistory,
  isLoading,
  sortField,
  sortDir,
  filterResetKey,
  onToggleSort,
  onEdit,
  onDelete,
  onRetrySync,
  onDismissFailedSync,
  onAddNew,
  onResetFilters,
  hasActiveFilters,
}) => {
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState<PageSizeOption>(50);

  useEffect(() => {
    setPage(1);
  }, [filterResetKey, sortField, sortDir, pageSize]);

  const effectiveSize =
    pageSize === 'all' ? Math.max(1, transactions.length) : pageSize;
  const totalPages = Math.max(1, Math.ceil(transactions.length / effectiveSize));
  const safePage = Math.min(page, totalPages);
  const startIdx = (safePage - 1) * effectiveSize;
  const visibleRows = transactions.slice(startIdx, startIdx + effectiveSize);

  if (isLoading) {
    return (
      <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden">
        <div className="px-4 sm:px-5 py-4 border-b border-slate-200 flex items-center justify-between">
          <div className="h-5 w-44 bg-slate-100 rounded animate-pulse" />
          <div className="h-4 w-24 bg-slate-100 rounded animate-pulse" />
        </div>
        <div className="divide-y divide-slate-100">
          {Array.from({ length: 5 }).map((_, idx) => (
            <div key={idx} className="px-4 sm:px-5 py-4 space-y-2">
              <div className="h-4 w-32 bg-slate-100 rounded animate-pulse" />
              <div className="h-4 w-full bg-slate-100 rounded animate-pulse" />
            </div>
          ))}
        </div>
      </div>
    );
  }

  if (transactions.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-2xl px-5 py-12 text-center">
        <h3 className="text-base font-semibold text-slate-900 mb-1.5">
          {hasActiveFilters
            ? 'Tidak ada transaksi yang cocok dengan filter'
            : 'Belum ada transaksi tercatat'}
        </h3>
        <p className="text-sm text-slate-500 max-w-md mx-auto mb-6 leading-relaxed">
          {hasActiveFilters
            ? 'Coba ubah rentang periode, kategori, atau kata kunci pencarian.'
            : 'Mulai catat pemasukan atau pengeluaran pertama Anda langsung ke Google Sheets.'}
        </p>
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center justify-center gap-3">
          {hasActiveFilters && onResetFilters && (
            <button
              type="button"
              onClick={onResetFilters}
              className="px-4 py-2.5 min-h-[44px] text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              Reset Filter
            </button>
          )}
          <button
            type="button"
            onClick={onAddNew}
            className="inline-flex items-center justify-center gap-2 px-5 py-2.5 min-h-[44px] text-sm font-medium text-white bg-[#1E3A8A] rounded-xl hover:bg-blue-900 transition-colors whitespace-nowrap"
          >
            <Plus className="w-4 h-4" />
            <span>Catat Transaksi</span>
          </button>
        </div>
      </div>
    );
  }

  const renderPaginationControls = () => (
    <div className="flex flex-wrap items-center justify-between gap-2.5 text-xs">
      <div className="flex items-center gap-2">
        <label htmlFor="rows-per-page" className="text-slate-500">
          Tampil:
        </label>
        <select
          id="rows-per-page"
          value={String(pageSize)}
          onChange={(e) => {
            const val = e.target.value;
            setPageSize(
              val === 'all' ? 'all' : (Number(val) as 50 | 100 | 250),
            );
          }}
          className="rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-sm sm:text-xs font-medium text-slate-800 focus:border-[#1E3A8A] focus:outline-none min-h-[40px]"
        >
          <option value="50">50 baris</option>
          <option value="100">100 baris</option>
          <option value="250">250 baris</option>
          <option value="all">Semua ({transactions.length})</option>
        </select>
      </div>

      {totalPages > 1 && (
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => setPage((p) => Math.max(1, p - 1))}
            disabled={safePage <= 1}
            aria-label="Halaman sebelumnya"
            className="inline-flex items-center justify-center gap-1 px-3 py-2 min-h-[40px] min-w-[40px] font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 disabled:opacity-40 transition-colors"
          >
            <ChevronLeft className="w-4 h-4" />
            <span className="hidden sm:inline">Sebelumnya</span>
          </button>
          <span className="font-mono tabular-nums text-slate-600 px-1.5">
            {safePage} / {totalPages}
          </span>
          <button
            type="button"
            onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
            disabled={safePage >= totalPages}
            aria-label="Halaman berikutnya"
            className="inline-flex items-center justify-center gap-1 px-3 py-2 min-h-[40px] min-w-[40px] font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 disabled:opacity-40 transition-colors"
          >
            <span className="hidden sm:inline">Berikutnya</span>
            <ChevronRight className="w-4 h-4" />
          </button>
        </div>
      )}
    </div>
  );

  return (
    <MotionConfig reducedMotion="user">
      <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden">
      {/* Header + Controls */}
      <div className="px-4 sm:px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-base font-semibold text-slate-900">
            Buku Catatan Transaksi
          </h2>
          <p className="text-xs text-slate-500 mt-0.5 font-mono tabular-nums">
            {startIdx + 1}–{Math.min(startIdx + effectiveSize, transactions.length)}{' '}
            dari {transactions.length} baris
            {isSyncingHistory
              ? ` · menyelaraskan ${totalAvailableCount} total`
              : ''}
          </p>
        </div>

        {renderPaginationControls()}
      </div>

      {/* Mobile Sort Strip (Zero Horizontal Scroll) */}
      <div className="md:hidden px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
        <span className="text-xs font-medium text-slate-500 shrink-0">
          Urutkan:
        </span>
        <div className="grid grid-cols-3 gap-1.5 flex-1 max-w-[260px]">
          <button
            type="button"
            onClick={() => onToggleSort('date')}
            className={`px-2 py-2 min-h-[40px] rounded-lg border text-xs font-medium text-center transition-colors ${
              sortField === 'date'
                ? 'bg-white border-[#1E3A8A] text-[#1E3A8A]'
                : 'bg-white border-slate-200 text-slate-700'
            }`}
          >
            Tanggal {sortField === 'date' ? (sortDir === 'desc' ? '↓' : '↑') : ''}
          </button>
          <button
            type="button"
            onClick={() => onToggleSort('amount')}
            className={`px-2 py-2 min-h-[40px] rounded-lg border text-xs font-medium text-center transition-colors ${
              sortField === 'amount'
                ? 'bg-white border-[#1E3A8A] text-[#1E3A8A]'
                : 'bg-white border-slate-200 text-slate-700'
            }`}
          >
            Nominal {sortField === 'amount' ? (sortDir === 'desc' ? '↓' : '↑') : ''}
          </button>
          <button
            type="button"
            onClick={() => onToggleSort('category')}
            className={`px-2 py-2 min-h-[40px] rounded-lg border text-xs font-medium text-center transition-colors ${
              sortField === 'category'
                ? 'bg-white border-[#1E3A8A] text-[#1E3A8A]'
                : 'bg-white border-slate-200 text-slate-700'
            }`}
          >
            Kategori
          </button>
        </div>
      </div>

      {/* Mobile Stacked Vertical Ledger Cards (md:hidden, zero horizontal scroll!) */}
      <div className="md:hidden divide-y divide-slate-200">
        <AnimatePresence initial={false}>
          {visibleRows.map((tx) => {
            const isIncome = tx.type === 'pemasukan';
            const rowKey = tx.clientKey || tx.id;
            const isSyncing = tx.syncState === 'syncing';
            const isFailed = tx.syncState === 'failed';
            const isRowLocked = isSyncing || isFailed || tx.rowIndex <= 0;

            return (
              <motion.article
                key={rowKey}
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                transition={ROW_FADE_TRANSITION}
                className={`p-4 space-y-2.5 transition-colors ${
                  isFailed
                    ? 'bg-red-50/45'
                    : isSyncing
                      ? 'bg-slate-50/70'
                      : ''
                }`}
              >
                {/* Row 1: Type · Date & Big Amount */}
                <div className="flex items-start justify-between gap-3">
                  <div className="min-w-0 flex-1 space-y-1">
                    <div className="flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-xs text-slate-500">
                      <span
                        className={`inline-flex items-center gap-1 font-semibold ${
                          isIncome ? 'text-emerald-700' : 'text-red-700'
                        }`}
                      >
                        {isIncome ? (
                          <ArrowDownLeft className="w-3.5 h-3.5 shrink-0" />
                        ) : (
                          <ArrowUpRight className="w-3.5 h-3.5 shrink-0" />
                        )}
                        <span>{isIncome ? 'Pemasukan' : 'Pengeluaran'}</span>
                      </span>
                      <span aria-hidden="true" className="text-slate-300">
                        ·
                      </span>
                      <span className="font-mono tabular-nums text-slate-600">
                        {formatDisplayDate(tx.date, tx.rawDate)}
                      </span>
                    </div>

                    {!isIncome && (
                      <div className="flex items-center gap-2 pt-0.5">
                        <CategoryIconBadge category={tx.category} size="sm" />
                        <span className="text-xs font-semibold text-slate-800 break-words">
                          {tx.category}
                        </span>
                      </div>
                    )}
                  </div>

                  <div
                    className={`font-mono tabular-nums text-base font-bold text-right shrink-0 ${
                      isIncome ? 'text-emerald-700' : 'text-red-700'
                    }`}
                  >
                    {isIncome ? '+' : '-'}
                    {formatIDR(tx.amount)}
                  </div>
                </div>

                {/* Row 2: Full Wrapped Description (never cut off!) */}
                <p className="text-sm text-slate-800 break-words leading-relaxed">
                  {tx.description || '—'}
                </p>

                {isFailed && tx.syncError && (
                  <p className="text-xs text-red-700 break-words leading-snug">
                    {tx.syncError}
                  </p>
                )}

                {/* Row 3: Row metadata & 44px Touch Actions */}
                <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                  {isSyncing ? (
                    <span className="inline-flex items-center gap-1.5 text-xs font-medium text-[#1E3A8A]">
                      <Loader2 className="w-3.5 h-3.5 animate-spin shrink-0" />
                      <span>
                        {tx.rowIndex <= 0
                          ? 'Menyimpan ke Sheets...'
                          : 'Menyimpan perubahan...'}
                      </span>
                    </span>
                  ) : isFailed ? (
                    <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-red-700">
                      <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                      <span>{getFailedActionLabel(tx)}</span>
                    </span>
                  ) : (
                    <span className="text-xs font-mono text-slate-400">
                      {tx.rowIndex > 0
                        ? `Baris ${tx.rowIndex}`
                        : 'Belum tersimpan di Sheets'}
                    </span>
                  )}

                  {isFailed ? (
                    <div className="flex items-center gap-2 shrink-0 ml-auto">
                      <button
                        type="button"
                        onClick={() => onDismissFailedSync(tx)}
                        className="inline-flex items-center justify-center gap-1.5 px-3 py-2 min-h-[44px] text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl transition-colors whitespace-nowrap"
                      >
                        <X className="w-3.5 h-3.5" />
                        <span>{getDismissButtonLabel(tx)}</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => onRetrySync(tx)}
                        className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 min-h-[44px] text-xs font-semibold text-white bg-red-600 hover:bg-red-700 rounded-xl transition-colors whitespace-nowrap"
                      >
                        <RotateCcw className="w-3.5 h-3.5" />
                        <span>Coba Lagi</span>
                      </button>
                    </div>
                  ) : (
                    <div className="flex items-center gap-2 shrink-0 ml-auto">
                      <button
                        type="button"
                        onClick={() => onEdit(tx)}
                        disabled={isRowLocked}
                        className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 min-h-[44px] text-xs font-semibold text-slate-700 bg-slate-50 border border-slate-200 hover:bg-blue-50 hover:text-[#1E3A8A] rounded-xl transition-colors disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap"
                      >
                        <Pencil className="w-3.5 h-3.5" />
                        <span>Edit</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => onDelete(tx)}
                        disabled={isRowLocked}
                        className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 min-h-[44px] text-xs font-semibold text-red-700 bg-red-50 border border-red-200 hover:bg-red-100 rounded-xl transition-colors disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                        <span>Hapus</span>
                      </button>
                    </div>
                  )}
                </div>
              </motion.article>
            );
          })}
        </AnimatePresence>
      </div>

      {/* Desktop High-Density Table (hidden on mobile) */}
      <div className="hidden md:block overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="border-b border-slate-200 bg-slate-50/70 text-xs font-medium text-slate-500">
              <th className="py-2.5 px-4 whitespace-nowrap">
                <button
                  type="button"
                  onClick={() => onToggleSort('date')}
                  className="inline-flex items-center gap-1 hover:text-slate-900 transition-colors whitespace-nowrap"
                >
                  <span>Tanggal</span>
                  <ArrowUpDown
                    className={`w-3.5 h-3.5 ${
                      sortField === 'date' ? 'text-[#1E3A8A]' : 'text-slate-400'
                    }`}
                  />
                </button>
              </th>
              <th className="py-2.5 px-4 whitespace-nowrap">Jenis</th>
              <th className="py-2.5 px-4 whitespace-nowrap">
                <button
                  type="button"
                  onClick={() => onToggleSort('category')}
                  className="inline-flex items-center gap-1 hover:text-slate-900 transition-colors whitespace-nowrap"
                >
                  <span>Kategori</span>
                  <ArrowUpDown
                    className={`w-3.5 h-3.5 ${
                      sortField === 'category'
                        ? 'text-[#1E3A8A]'
                        : 'text-slate-400'
                    }`}
                  />
                </button>
              </th>
              <th className="py-2.5 px-4 min-w-[220px]">Keterangan</th>
              <th className="py-2.5 px-4 text-right whitespace-nowrap">
                <button
                  type="button"
                  onClick={() => onToggleSort('amount')}
                  className="inline-flex items-center gap-1 ml-auto hover:text-slate-900 transition-colors whitespace-nowrap"
                >
                  <span>Nominal</span>
                  <ArrowUpDown
                    className={`w-3.5 h-3.5 ${
                      sortField === 'amount'
                        ? 'text-[#1E3A8A]'
                        : 'text-slate-400'
                    }`}
                  />
                </button>
              </th>
              <th className="py-2.5 px-4 text-right whitespace-nowrap">Aksi</th>
            </tr>
          </thead>

          <tbody className="divide-y divide-slate-100 text-sm">
            <AnimatePresence initial={false}>
              {visibleRows.map((tx) => {
                const isIncome = tx.type === 'pemasukan';
                const rowKey = tx.clientKey || tx.id;
                const isSyncing = tx.syncState === 'syncing';
                const isFailed = tx.syncState === 'failed';
                const isRowLocked = isSyncing || isFailed || tx.rowIndex <= 0;

                return (
                  <motion.tr
                    key={rowKey}
                    initial={{ opacity: 0 }}
                    animate={{ opacity: 1 }}
                    exit={{ opacity: 0 }}
                    transition={ROW_FADE_TRANSITION}
                    className={`transition-colors ${
                      isFailed
                        ? 'bg-red-50/45 hover:bg-red-50/70'
                        : isSyncing
                          ? 'bg-slate-50/70 hover:bg-slate-50'
                          : 'hover:bg-slate-50/80'
                    }`}
                  >
                    <td className="py-2.5 px-4 whitespace-nowrap font-mono tabular-nums text-xs text-slate-700">
                      {formatDisplayDate(tx.date, tx.rawDate)}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      <span
                        className={`inline-flex items-center gap-1 text-xs font-medium ${
                          isIncome ? 'text-emerald-700' : 'text-red-700'
                        }`}
                      >
                        {isIncome ? (
                          <ArrowDownLeft className="w-3.5 h-3.5" />
                        ) : (
                          <ArrowUpRight className="w-3.5 h-3.5" />
                        )}
                        <span>{isIncome ? 'Pemasukan' : 'Pengeluaran'}</span>
                      </span>
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap text-slate-800 font-medium">
                      {isIncome ? (
                        <span className="text-slate-400 font-normal">
                          Tanpa kategori
                        </span>
                      ) : (
                        <div className="inline-flex items-center gap-2">
                          <CategoryIconBadge category={tx.category} size="sm" />
                          <span>{tx.category}</span>
                        </div>
                      )}
                    </td>
                    <td className="py-2.5 px-4 text-slate-700 max-w-[360px]">
                      <div className="truncate" title={tx.description || '-'}>
                        {tx.description || '—'}
                      </div>
                      {isSyncing ? (
                        <div className="inline-flex items-center gap-1.5 text-[11px] font-medium text-[#1E3A8A] mt-0.5">
                          <Loader2 className="w-3 h-3 animate-spin shrink-0" />
                          <span>
                            {tx.rowIndex <= 0
                              ? 'Menyimpan ke Sheets...'
                              : 'Menyimpan perubahan...'}
                          </span>
                        </div>
                      ) : isFailed ? (
                        <div
                          className="inline-flex items-center gap-1.5 text-[11px] font-medium text-red-700 mt-0.5 max-w-full truncate"
                          title={tx.syncError}
                        >
                          <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                          <span className="truncate">
                            {getFailedActionLabel(tx)}
                            {tx.syncError ? ` · ${tx.syncError}` : ''}
                          </span>
                        </div>
                      ) : (
                        <div className="text-[11px] text-slate-400 font-mono">
                          {tx.sheetTitle} ·{' '}
                          {tx.rowIndex > 0
                            ? `Baris ${tx.rowIndex}`
                            : 'Belum tersimpan'}
                        </div>
                      )}
                    </td>
                    <td
                      className={`py-2.5 px-4 text-right whitespace-nowrap font-mono tabular-nums font-semibold ${
                        isIncome ? 'text-emerald-700' : 'text-red-700'
                      }`}
                    >
                      {isIncome ? '+' : '-'}
                      {formatIDR(tx.amount)}
                    </td>
                    <td className="py-2.5 px-4 text-right whitespace-nowrap">
                      {isFailed ? (
                        <div className="inline-flex items-center justify-end gap-1.5">
                          <button
                            type="button"
                            onClick={() => onRetrySync(tx)}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-white bg-red-600 hover:bg-red-700 rounded-lg transition-colors whitespace-nowrap"
                          >
                            <RotateCcw className="w-3.5 h-3.5" />
                            <span>Coba Lagi</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => onDismissFailedSync(tx)}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors whitespace-nowrap"
                          >
                            <X className="w-3.5 h-3.5" />
                            <span>{getDismissButtonLabel(tx)}</span>
                          </button>
                        </div>
                      ) : (
                        <div className="inline-flex items-center justify-end gap-1">
                          <button
                            type="button"
                            onClick={() => onEdit(tx)}
                            disabled={isRowLocked}
                            aria-label={`Edit transaksi ${tx.description || tx.category}`}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:text-[#1E3A8A] hover:bg-blue-50 rounded-lg transition-colors disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                            <span>Edit</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => onDelete(tx)}
                            disabled={isRowLocked}
                            aria-label={`Hapus transaksi ${tx.description || tx.category}`}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:text-red-700 hover:bg-red-50 rounded-lg transition-colors disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            <span>Hapus</span>
                          </button>
                        </div>
                      )}
                    </td>
                  </motion.tr>
                );
              })}
            </AnimatePresence>
          </tbody>
        </table>
      </div>

      {/* Bottom Pagination Footer */}
      {totalPages > 1 && (
        <div className="px-4 sm:px-5 py-3.5 border-t border-slate-200 bg-slate-50/50 flex flex-wrap items-center justify-between gap-3">
          <span className="text-xs text-slate-500 font-mono tabular-nums">
            Halaman {safePage} dari {totalPages}
          </span>
          {renderPaginationControls()}
        </div>
      )}
      </div>
    </MotionConfig>
  );
};
