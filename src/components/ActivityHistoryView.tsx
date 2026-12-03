import React, { useCallback, useMemo, useState } from 'react';
import { History, Search, User } from 'lucide-react';
import { useWpsDirectSync } from '../hooks/useWpsDirectSync';
import { ActivityLog, TransactionType, formatQty } from '../types/inventory';
import {
  buildGenericTableExcelBuffer,
  exportGenericTableToExcel,
} from '../utils/excelSync';
import { exportReportAsImage } from '../utils/imageExport';
import { exportGenericTableToWord } from '../utils/wordExport';
import { ExportToolbar } from './ExportToolbar';

interface ActivityHistoryViewProps {
  history: ActivityLog[];
  registeredUsers: Array<{ userId: string; role: string }>;
  currentUserId: string;
  token?: string;
  onNotify: (msg: string, tone?: 'success' | 'error') => void;
}

const TYPE_LABELS: Record<TransactionType, string> = {
  MASUK: 'Stok Masuk (+)',
  KELUAR: 'Stok Keluar (-)',
  PREP: '[PREP] Dapur',
  EDIT_MASTER: 'Edit Master',
  TAMBAH_ITEM: 'Tambah Item',
  HAPUS_ITEM: 'Hapus Item',
  SYNC_EXCEL: 'Sync WPS/Excel',
  SCAN_OCR: 'Scan Foto OCR',
  ORDER_BARANG: 'Order Barang',
  LOGIN: 'Login Akun',
  REGISTER: 'Daftar Akun Baru',
};

const TYPE_TEXT_CLASS: Record<TransactionType, string> = {
  MASUK: 'text-emerald-700 dark:text-emerald-400 font-semibold',
  KELUAR: 'text-rose-700 dark:text-rose-400 font-semibold',
  PREP: 'text-amber-700 dark:text-amber-400 font-semibold',
  EDIT_MASTER: 'text-sky-700 dark:text-sky-400 font-semibold',
  TAMBAH_ITEM: 'text-indigo-700 dark:text-indigo-400 font-semibold',
  HAPUS_ITEM: 'text-rose-700 dark:text-rose-400 font-semibold',
  SYNC_EXCEL: 'text-teal-700 dark:text-teal-400 font-semibold',
  SCAN_OCR: 'text-slate-700 dark:text-slate-300 font-semibold',
  ORDER_BARANG: 'text-orange-700 dark:text-orange-400 font-semibold',
  LOGIN: 'text-cyan-700 dark:text-cyan-400 font-semibold',
  REGISTER: 'text-violet-700 dark:text-violet-400 font-semibold',
};

export const ActivityHistoryView: React.FC<ActivityHistoryViewProps> = ({
  history,
  registeredUsers,
  currentUserId,
  token,
  onNotify,
}) => {
  const [userFilter, setUserFilter] = useState<string>('ALL');
  const [typeFilter, setTypeFilter] = useState<string>('ALL');
  const [search, setSearch] = useState('');

  const allUserIds = useMemo(() => {
    const set = new Set<string>(registeredUsers.map((u) => u.userId));
    history.forEach((h) => set.add(h.userId));
    return Array.from(set);
  }, [registeredUsers, history]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return history.filter((log) => {
      if (userFilter !== 'ALL' && log.userId !== userFilter) return false;
      if (typeFilter !== 'ALL' && log.type !== typeFilter) return false;
      if (!q) return true;
      return (
        log.namaBarang.toLowerCase().includes(q) ||
        log.userId.toLowerCase().includes(q) ||
        log.keterangan.toLowerCase().includes(q) ||
        TYPE_LABELS[log.type].toLowerCase().includes(q)
      );
    });
  }, [history, userFilter, typeFilter, search]);

  async function handleExportWord() {
    if (filtered.length === 0) return;
    try {
      await exportGenericTableToWord({
        title: 'RIWAYAT AKTIVITAS & AUDIT LOG GUDANG CENTRAL',
        subtitle: `Filter User: ${userFilter === 'ALL' ? 'Semua' : userFilter} · Diekspor oleh: ${currentUserId} · ${new Date().toLocaleString('id-ID')}`,
        headers: [
          'TANGGAL & JAM',
          'ID USER',
          'JENIS TRANSAKSI',
          'NAMA BARANG',
          'JUMLAH / PERUBAHAN',
          'KETERANGAN',
        ],
        colAligns: ['left', 'left', 'left', 'left', 'right', 'left'],
        rows: filtered.map((log) => [
          new Date(log.timestamp).toLocaleString('id-ID'),
          log.userId,
          TYPE_LABELS[log.type],
          log.namaBarang,
          log.totalPackDelta !== undefined
            ? `${log.type === 'MASUK' ? '+' : '-'}${formatQty(log.totalPackDelta)} sat (${formatQty(
                log.totalGramasiDelta || 0
              )} ${log.satHitung || ''})`
            : '-',
          log.keterangan,
        ]),
        filePrefix: 'RIWAYAT_AKTIVITAS_GUDANG',
      });
      onNotify('Riwayat aktivitas berhasil disimpan (MS Word .docx).', 'success');
    } catch {
      onNotify('Gagal menyimpan riwayat aktivitas (MS Word .docx).', 'error');
    }
  }

  async function handleExportExcel(fmt: 'xlsx' | 'xls') {
    if (filtered.length === 0) return;
    try {
      await exportGenericTableToExcel({
        title: 'RIWAYAT AKTIVITAS & AUDIT LOG GUDANG CENTRAL',
        subtitle: `Filter User: ${userFilter === 'ALL' ? 'Semua' : userFilter} · Diekspor oleh: ${currentUserId} · ${new Date().toLocaleString('id-ID')}`,
        sheetName: 'RIWAYAT USER',
        headers: [
          'TANGGAL & JAM',
          'ID USER',
          'JENIS TRANSAKSI',
          'NAMA BARANG',
          'JUMLAH / PERUBAHAN',
          'KETERANGAN',
        ],
        rows: filtered.map((log) => [
          new Date(log.timestamp).toLocaleString('id-ID'),
          log.userId,
          TYPE_LABELS[log.type],
          log.namaBarang,
          log.totalPackDelta !== undefined
            ? `${log.type === 'MASUK' ? '+' : '-'}${formatQty(log.totalPackDelta)} sat (${formatQty(
                log.totalGramasiDelta || 0
              )} ${log.satHitung || ''})`
            : '-',
          log.keterangan,
        ]),
        filePrefix: 'RIWAYAT_AKTIVITAS_GUDANG',
        format: fmt,
        colWidths: [22, 14, 18, 28, 22, 38],
      });
      onNotify(`Riwayat aktivitas berhasil disimpan (${fmt.toUpperCase()}).`, 'success');
    } catch {
      onNotify(`Gagal menyimpan riwayat aktivitas (${fmt.toUpperCase()}).`, 'error');
    }
  }

  const buildHistoryWpsBinary = useCallback(
    (fmt: 'xls' | 'xlsx') =>
      buildGenericTableExcelBuffer({
        title: 'RIWAYAT AKTIVITAS & AUDIT LOG GUDANG CENTRAL',
        subtitle: `Filter User: ${
          userFilter === 'ALL' ? 'Semua' : userFilter
        } · Diekspor oleh: ${currentUserId} · ${new Date().toLocaleString('id-ID')}`,
        sheetName: 'RIWAYAT USER',
        headers: [
          'TANGGAL & JAM',
          'ID USER',
          'JENIS TRANSAKSI',
          'NAMA BARANG',
          'JUMLAH / PERUBAHAN',
          'KETERANGAN',
        ],
        rows: filtered.map((log) => [
          new Date(log.timestamp).toLocaleString('id-ID'),
          log.userId,
          TYPE_LABELS[log.type],
          log.namaBarang,
          log.totalPackDelta !== undefined
            ? `${log.type === 'MASUK' ? '+' : '-'}${formatQty(log.totalPackDelta)} sat (${formatQty(
                log.totalGramasiDelta || 0
              )} ${log.satHitung || ''})`
            : '-',
          log.keterangan,
        ]),
        format: fmt,
        colWidths: [22, 14, 18, 28, 22, 38],
      }),
    [filtered, userFilter, currentUserId]
  );

  const wpsSync = useWpsDirectSync({
    docKey: 'riwayat',
    buildBinary: buildHistoryWpsBinary,
    token,
    onNotify,
  });

  async function handleExportImage(fmt: 'png' | 'jpg') {
    if (filtered.length === 0) return;
    try {
      await exportReportAsImage({
        title: 'RIWAYAT AKTIVITAS & AUDIT LOG PER USER',
        subtitle: `Filter User: ${userFilter === 'ALL' ? 'Semua' : userFilter} · ${filtered.length} catatan`,
        headers: ['WAKTU', 'USER', 'TRANSAKSI', 'BARANG', 'PERUBAHAN', 'KETERANGAN'],
        colAligns: ['left', 'left', 'left', 'left', 'right', 'left'],
        rows: filtered.slice(0, 60).map((log) => ({
          cells: [
            new Date(log.timestamp).toLocaleString('id-ID', {
              day: '2-digit',
              month: 'short',
              hour: '2-digit',
              minute: '2-digit',
            }),
            log.userId,
            TYPE_LABELS[log.type],
            log.namaBarang,
            log.totalPackDelta !== undefined
              ? `${log.type === 'MASUK' ? '+' : '-'}${formatQty(log.totalPackDelta)} sat`
              : '-',
            log.keterangan,
          ],
        })),
        fileNameBase: 'RIWAYAT_AKTIVITAS_GUDANG',
        format: fmt,
      });
      onNotify(`Gambar Riwayat Aktivitas (${fmt.toUpperCase()}) berhasil diunduh.`, 'success');
    } catch {
      onNotify(`Gagal membuat gambar Riwayat Aktivitas (${fmt.toUpperCase()}).`, 'error');
    }
  }

  return (
    <div className="space-y-4">
      {/* Header & Filters */}
      <div className="p-4 sm:p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-lg bg-[#1B365D] text-white flex items-center justify-center shrink-0">
              <History className="w-5 h-5" />
            </div>
            <div>
              <h1 className="font-display text-lg font-bold text-slate-900 dark:text-white">
                Riwayat Aktivitas &amp; Audit Log Per User
              </h1>
              <p className="text-xs sm:text-sm text-slate-500 dark:text-slate-400">
                Setiap perubahan stok, preparean dapur, order barang, scan OCR, dan edit master
                tercatat lengkap dengan User ID dan stempel waktu.
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setUserFilter(currentUserId)}
              className={`px-3 py-2 rounded-lg border text-xs font-semibold transition-colors whitespace-nowrap ${
                userFilter === currentUserId
                  ? 'border-[#1B365D] bg-[#1B365D] text-white dark:border-sky-500 dark:bg-sky-600'
                  : 'border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800'
              }`}
            >
              Riwayat Saya ({currentUserId})
            </button>
            {userFilter !== 'ALL' && (
              <button
                type="button"
                onClick={() => setUserFilter('ALL')}
                className="px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                Tampilkan Semua
              </button>
            )}
          </div>
        </div>

        <div className="pt-2 border-t border-slate-100 dark:border-slate-800">
          <ExportToolbar
            label="Save PC & Download Riwayat:"
            disabled={filtered.length === 0}
            wpsLinkedName={wpsSync.wpsLinkedName}
            wpsAutoSync={wpsSync.wpsAutoSync}
            wpsBusy={wpsSync.wpsBusy}
            inIframe={wpsSync.inIframe}
            canShareApk={wpsSync.canShareApk}
            onSaveSameWps={() => wpsSync.handleSaveSameWps(false)}
            onChangeWpsFile={() => wpsSync.handleSaveSameWps(true)}
            onToggleWpsAutoSync={wpsSync.handleToggleWpsAutoSync}
            onShareWpsApk={wpsSync.handleShareWpsApk}
            onExportDocx={handleExportWord}
            onExportXlsx={() => handleExportExcel('xlsx')}
            onExportXls={() => handleExportExcel('xls')}
            onExportPng={() => handleExportImage('png')}
            onExportJpg={() => handleExportImage('jpg')}
          />
        </div>

        <div className="flex flex-col md:flex-row gap-3 pt-2 border-t border-slate-100 dark:border-slate-800">
          <div className="relative flex-1">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari barang, keterangan, atau User ID..."
              className="w-full min-h-[40px] pl-9 pr-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-sm outline-none focus:ring-2 focus:ring-[#1B365D]"
            />
          </div>

          <div className="flex items-center gap-2">
            <User className="w-4 h-4 text-slate-400 shrink-0" />
            <select
              value={userFilter}
              onChange={(e) => setUserFilter(e.target.value)}
              aria-label="Filter berdasarkan User ID"
              className="min-h-[40px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-sm font-medium outline-none focus:ring-2 focus:ring-[#1B365D]"
            >
              <option value="ALL">Semua User ID ({history.length})</option>
              {allUserIds.map((uid) => (
                <option key={uid} value={uid}>
                  User: {uid} ({history.filter((h) => h.userId === uid).length})
                </option>
              ))}
            </select>
          </div>

          <select
            value={typeFilter}
            onChange={(e) => setTypeFilter(e.target.value)}
            aria-label="Filter jenis transaksi"
            className="min-h-[40px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-sm font-medium outline-none focus:ring-2 focus:ring-[#1B365D]"
          >
            <option value="ALL">Semua Jenis Transaksi</option>
            {(Object.keys(TYPE_LABELS) as TransactionType[]).map((t) => (
              <option key={t} value={t}>
                {TYPE_LABELS[t]}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* Audit Table */}
      <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
        <div className="overflow-x-auto max-h-[64vh] sheet-scroll">
          <table className="w-full border-collapse text-xs sm:text-[13px]">
            <thead className="sticky top-0 z-10">
              <tr className="bg-[#1B365D] text-white">
                <th className="border border-[#2A4A78] px-3 py-3 text-left whitespace-nowrap">
                  Tanggal &amp; Jam
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-left whitespace-nowrap">
                  ID User
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-left whitespace-nowrap">
                  Jenis Transaksi
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-left whitespace-nowrap">
                  Nama Barang
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-right whitespace-nowrap">
                  Jumlah / Perubahan
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-left">
                  Detail &amp; Keterangan
                </th>
              </tr>
            </thead>
            <tbody>
              {filtered.length === 0 ? (
                <tr>
                  <td
                    colSpan={6}
                    className="px-6 py-12 text-center text-sm text-slate-500 dark:text-slate-400"
                  >
                    Belum ada catatan riwayat aktivitas untuk filter yang dipilih.
                  </td>
                </tr>
              ) : (
                filtered.map((log, idx) => {
                  const dt = new Date(log.timestamp);
                  const dateFormatted = dt.toLocaleDateString('id-ID', {
                    day: '2-digit',
                    month: 'short',
                    year: 'numeric',
                  });
                  const timeFormatted = dt.toLocaleTimeString('id-ID', {
                    hour: '2-digit',
                    minute: '2-digit',
                    second: '2-digit',
                  });
                  const stripe =
                    idx % 2 === 1
                      ? 'bg-[#F0F6FF]/60 dark:bg-slate-800/40'
                      : 'bg-white dark:bg-slate-900';

                  return (
                    <tr
                      key={log.id}
                      className={`${stripe} border-b border-slate-200 dark:border-slate-800`}
                    >
                      <td className="px-3 py-2.5 font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap">
                        {dateFormatted} · {timeFormatted}
                      </td>
                      <td className="px-3 py-2.5 font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                        {log.userId}
                      </td>
                      <td className={`px-3 py-2.5 whitespace-nowrap ${TYPE_TEXT_CLASS[log.type]}`}>
                        {TYPE_LABELS[log.type]}
                        {log.viaOcr ? ' · OCR' : ''}
                      </td>
                      <td className="px-3 py-2.5 font-semibold text-slate-900 dark:text-slate-100">
                        {log.namaBarang}
                      </td>
                      <td className="px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                        {log.totalPackDelta !== undefined ? (
                          <div>
                            <span
                              className={
                                log.type === 'MASUK'
                                  ? 'text-emerald-700 dark:text-emerald-400 font-bold'
                                  : 'text-rose-700 dark:text-rose-400 font-bold'
                              }
                            >
                              {log.type === 'MASUK' ? '+' : '-'}
                              {formatQty(log.totalPackDelta)} sat
                            </span>
                            {log.totalGramasiDelta !== undefined && (
                              <span className="text-slate-500 dark:text-slate-400 ml-1.5">
                                ({formatQty(log.totalGramasiDelta)} {log.satHitung || ''})
                              </span>
                            )}
                          </div>
                        ) : (
                          <span className="text-slate-400">—</span>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-slate-700 dark:text-slate-300">
                        {log.keterangan}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
