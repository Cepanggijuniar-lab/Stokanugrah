import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDownCircle,
  ArrowUpCircle,
  Calendar,
  Camera,
  CheckCircle2,
  History,
  PackagePlus,
  Plus,
  Search,
  Trash2,
} from 'lucide-react';
import { useWpsDirectSync } from '../hooks/useWpsDirectSync';
import {
  ActivityLog,
  MasterItem,
  UserStockDraftItem,
  computeSisaStok,
  computeTotalGramasi,
  formatQty,
  roundQty,
} from '../types/inventory';
import {
  buildGenericTableExcelBuffer,
  exportGenericTableToExcel,
} from '../utils/excelSync';
import { exportReportAsImage } from '../utils/imageExport';
import { openWhatsAppSafely } from '../utils/mobileDownload';
import { normalizeQuantityForMasterItem } from '../utils/stockNormalization';
import { exportGenericTableToWord } from '../utils/wordExport';
import { ExportToolbar } from './ExportToolbar';
import { SearchableItemSelect } from './SearchableItemSelect';

export interface StockDraftEntry {
  localId: string;
  item: MasterItem;
  fullPacks: number;
  partialPackCount: number;
  partialContent: number;
  totalPackDelta: number;
  totalGramasiDelta: number;
  keterangan: string;
  isPackMismatch?: boolean;
}

interface StockTransactionFormProps {
  direction: 'MASUK' | 'KELUAR';
  items: MasterItem[];
  recentLogs: ActivityLog[];
  userId: string;
  token?: string;
  initialDraftQueue?: UserStockDraftItem[];
  onSaveQueueDraft?: (queue: UserStockDraftItem[]) => Promise<void>;
  onSubmitEntries: (
    entries: Array<{
      itemId: string;
      fullPacks: number;
      partialPackCount: number;
      partialContent: number;
      keterangan: string;
      isPackMismatch?: boolean;
    }>,
    transactionDate?: string
  ) => Promise<void>;
  onOpenOcr: (mode: 'MASUK' | 'KELUAR') => void;
  onNotify: (msg: string, tone?: 'success' | 'error') => void;
}

function toLocalDateTimeInputValue(date: Date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(
    date.getHours()
  )}:${pad(date.getMinutes())}`;
}

function toLocalDateInputValue(date: Date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

function formatLogDateTime(isoOrDate: string): string {
  const d = new Date(isoOrDate);
  if (Number.isNaN(d.getTime())) return isoOrDate;
  return d.toLocaleString('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
}

export const StockTransactionForm: React.FC<StockTransactionFormProps> = ({
  direction,
  items,
  recentLogs,
  userId,
  token,
  initialDraftQueue,
  onSaveQueueDraft,
  onSubmitEntries,
  onOpenOcr,
  onNotify,
}) => {
  const [selectedItemId, setSelectedItemId] = useState('');
  const [transactionDateTime, setTransactionDateTime] = useState<string>(() =>
    toLocalDateTimeInputValue()
  );
  const [fullPacksInput, setFullPacksInput] = useState<string>('0');
  const [partialPackCountInput, setPartialPackCountInput] = useState<string>('0');
  const [partialContentInput, setPartialContentInput] = useState<string>('0');
  const [keterangan, setKeterangan] = useState('');
  const [isPackMismatch, setIsPackMismatch] = useState(false);
  const [quickPackCountInput, setQuickPackCountInput] = useState('');
  const [quickTotalContentInput, setQuickTotalContentInput] = useState('');
  const [queue, setQueue] = useState<StockDraftEntry[]>([]);
  const [submitting, setSubmitting] = useState(false);
  const hydratedKeyRef = useRef<string>('');

  // History filter state
  const [historySearch, setHistorySearch] = useState('');
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');

  const isMasuk = direction === 'MASUK';

  useEffect(() => {
    const key = `${userId}:${direction}`;
    if (hydratedKeyRef.current === key || items.length === 0) return;
    if (Array.isArray(initialDraftQueue) && initialDraftQueue.length > 0) {
      const mapped = initialDraftQueue
        .map((q): StockDraftEntry | null => {
          const matched = items.find((it) => it.id === q.itemId);
          if (!matched) return null;
          return {
            localId: q.localId || `${Date.now()}-${Math.random()}`,
            item: matched,
            fullPacks: Number(q.fullPacks) || 0,
            partialPackCount: Number(q.partialPackCount) || 0,
            partialContent: Number(q.partialContent) || 0,
            totalPackDelta: Number(q.totalPackDelta) || 0,
            totalGramasiDelta: Number(q.totalGramasiDelta) || 0,
            keterangan: q.keterangan || '',
            isPackMismatch: Boolean(q.isPackMismatch),
          };
        })
        .filter((x): x is StockDraftEntry => x !== null);
      setQueue(mapped);
    }
    hydratedKeyRef.current = key;
  }, [userId, direction, items, initialDraftQueue]);

  useEffect(() => {
    const key = `${userId}:${direction}`;
    if (hydratedKeyRef.current !== key || !onSaveQueueDraft) return;
    const timer = window.setTimeout(() => {
      onSaveQueueDraft(
        queue.map((q) => ({
          localId: q.localId,
          itemId: q.item.id,
          fullPacks: q.fullPacks,
          partialPackCount: q.partialPackCount,
          partialContent: q.partialContent,
          totalPackDelta: q.totalPackDelta,
          totalGramasiDelta: q.totalGramasiDelta,
          keterangan: q.keterangan,
          isPackMismatch: q.isPackMismatch,
        }))
      );
    }, 550);
    return () => window.clearTimeout(timer);
  }, [queue, userId, direction, onSaveQueueDraft]);
  const selectedItem = useMemo(
    () => items.find((i) => i.id === selectedItemId) || null,
    [items, selectedItemId]
  );
  const isSelectedInQueue = useMemo(
    () => Boolean(selectedItem && queue.some((q) => q.item.id === selectedItem.id)),
    [selectedItem, queue]
  );

  const fullPacks = Math.max(0, parseFloat(fullPacksInput) || 0);
  const partialPackCount = Math.max(0, parseFloat(partialPackCountInput) || 0);
  const partialContent = Math.max(0, parseFloat(partialContentInput) || 0);

  const calc = useMemo(() => {
    if (!selectedItem) {
      return {
        fullGramasi: 0,
        totalGramasi: 0,
        totalPack: 0,
        projectedSisa: 0,
        projectedGramasi: 0,
      };
    }
    const fullGramasi = roundQty(fullPacks * selectedItem.isiPerSat);
    const totalGramasi = roundQty(fullGramasi + partialContent);
    const packFromPartial =
      selectedItem.isiPerSat > 0 ? partialContent / selectedItem.isiPerSat : 0;
    const totalPack = roundQty(fullPacks + packFromPartial);
    const currentSisa = computeSisaStok(selectedItem);
    const projectedSisa = isMasuk
      ? roundQty(currentSisa + totalPack)
      : roundQty(currentSisa - totalPack);
    const projectedGramasi = roundQty(projectedSisa * selectedItem.isiPerSat);

    return {
      fullGramasi,
      totalGramasi,
      totalPack,
      projectedSisa,
      projectedGramasi,
    };
  }, [selectedItem, fullPacks, partialContent, isMasuk]);

  function resetFields() {
    setSelectedItemId('');
    setFullPacksInput('0');
    setPartialPackCountInput('0');
    setPartialContentInput('0');
    setKeterangan('');
    setIsPackMismatch(false);
    setQuickPackCountInput('');
    setQuickTotalContentInput('');
  }

  function applyQuickPackSplit() {
    if (!selectedItem) return;
    const pCount = parseFloat(quickPackCountInput) || 0;
    const tContent = parseFloat(quickTotalContentInput) || 0;
    if (pCount <= 0 && tContent <= 0) {
      onNotify('Masukkan total porsi/berat atau jumlah pack terlebih dahulu.', 'error');
      return;
    }
    const norm = normalizeQuantityForMasterItem({
      item: selectedItem,
      packCount: pCount,
      totalContent: tContent,
      inputUnit: selectedItem.satHitung,
    });
    setFullPacksInput(String(norm.fullPacks));
    setPartialPackCountInput(String(norm.partialPackCount));
    setPartialContentInput(String(norm.partialContent));
    setIsPackMismatch(norm.isPackMismatch);
    if (norm.autoNote) {
      setKeterangan(norm.autoNote);
    }
    onNotify(norm.autoNote || 'Hitungan otomatis diterapkan.', 'success');
  }

  function handleAddToQueue() {
    if (!selectedItem || calc.totalPack <= 0) return;
    if (queue.some((q) => q.item.id === selectedItem.id)) {
      onNotify(
        `Item "${selectedItem.namaBarang}" sudah ada di daftar Antrian Batch. Tidak bisa ditambahkan dua kali.`,
        'error'
      );
      return;
    }
    setQueue((prev) => [
      ...prev,
      {
        localId: `${Date.now()}-${Math.random()}`,
        item: selectedItem,
        fullPacks,
        partialPackCount,
        partialContent,
        totalPackDelta: calc.totalPack,
        totalGramasiDelta: calc.totalGramasi,
        keterangan: keterangan.trim(),
        isPackMismatch,
      },
    ]);
    resetFields();
  }

  async function handleSubmitNow(e: React.FormEvent) {
    e.preventDefault();
    const entriesToSend = [...queue];
    if (selectedItem && calc.totalPack > 0) {
      if (queue.some((q) => q.item.id === selectedItem.id)) {
        onNotify(
          `Item "${selectedItem.namaBarang}" sudah ada di daftar Antrian Batch. Hapus dari antrian atau ganti barang sebelum menyimpan.`,
          'error'
        );
        return;
      }
      entriesToSend.push({
        localId: 'current',
        item: selectedItem,
        fullPacks,
        partialPackCount,
        partialContent,
        totalPackDelta: calc.totalPack,
        totalGramasiDelta: calc.totalGramasi,
        keterangan: keterangan.trim(),
        isPackMismatch,
      });
    }
    if (entriesToSend.length === 0) return;

    const parsedDate = transactionDateTime ? new Date(transactionDateTime) : new Date();
    const isoDate = Number.isNaN(parsedDate.getTime())
      ? new Date().toISOString()
      : parsedDate.toISOString();

    setSubmitting(true);
    try {
      await onSubmitEntries(
        entriesToSend.map((entry) => ({
          itemId: entry.item.id,
          fullPacks: entry.fullPacks,
          partialPackCount: entry.partialPackCount,
          partialContent: entry.partialContent,
          keterangan: entry.keterangan,
          isPackMismatch: entry.isPackMismatch,
        })),
        isoDate
      );
      setQueue([]);
      resetFields();
      setTransactionDateTime(toLocalDateTimeInputValue());
    } finally {
      setSubmitting(false);
    }
  }

  // Filtered saved history for this direction (MASUK or KELUAR)
  const filteredHistoryLogs = useMemo(() => {
    const q = historySearch.trim().toLowerCase();
    const fromTime = dateFrom ? new Date(`${dateFrom}T00:00:00`).getTime() : null;
    const toTime = dateTo ? new Date(`${dateTo}T23:59:59.999`).getTime() : null;

    return recentLogs.filter((log) => {
      const logTime = new Date(log.timestamp).getTime();
      if (fromTime !== null && Number.isFinite(fromTime) && logTime < fromTime) return false;
      if (toTime !== null && Number.isFinite(toTime) && logTime > toTime) return false;
      if (!q) return true;
      return (
        log.namaBarang.toLowerCase().includes(q) ||
        log.userId.toLowerCase().includes(q) ||
        log.keterangan.toLowerCase().includes(q)
      );
    });
  }, [recentLogs, historySearch, dateFrom, dateTo]);

  const historySummary = useMemo(() => {
    const totalPack = filteredHistoryLogs.reduce((acc, l) => acc + (l.totalPackDelta ?? 0), 0);
    return {
      count: filteredHistoryLogs.length,
      totalPack: roundQty(totalPack),
    };
  }, [filteredHistoryLogs]);

  function mapLogsToExportRows(logs: ActivityLog[]) {
    return logs.map((log, i) => ({
      no: i + 1,
      waktu: formatLogDateTime(log.timestamp),
      user: log.userId,
      namaBarang: log.namaBarang,
      packUtuh: log.packUtuh ?? 0,
      packKurang: log.packKurangIsi
        ? `${log.packKurangCount || 1} (${formatQty(log.packKurangIsi)} ${log.satHitung || ''})`
        : '0',
      totalPack: `${isMasuk ? '+' : '-'}${formatQty(log.totalPackDelta ?? 0)}`,
      totalGram: `${formatQty(log.totalGramasiDelta ?? 0)} ${log.satHitung || ''}`,
      keterangan: log.keterangan,
    }));
  }

  // Top toolbar dataset: prioritizes active draft queue if user is composing one, else uses filtered saved history
  const exportDataset = useMemo(() => {
    if (queue.length > 0 || (selectedItem && calc.totalPack > 0)) {
      const list = [...queue];
      if (selectedItem && calc.totalPack > 0) {
        list.push({
          localId: 'current',
          item: selectedItem,
          fullPacks,
          partialPackCount,
          partialContent,
          totalPackDelta: calc.totalPack,
          totalGramasiDelta: calc.totalGramasi,
          keterangan: keterangan.trim(),
        });
      }
      const chosenDate = transactionDateTime
        ? formatLogDateTime(transactionDateTime)
        : formatLogDateTime(new Date().toISOString());
      return {
        isDraft: true,
        rows: list.map((e, i) => ({
          no: i + 1,
          waktu: chosenDate,
          user: userId,
          namaBarang: e.item.namaBarang,
          packUtuh: e.fullPacks,
          packKurang: `${e.partialPackCount} (${formatQty(e.partialContent)} ${e.item.satHitung})`,
          totalPack: `${isMasuk ? '+' : '-'}${formatQty(e.totalPackDelta)}`,
          totalGram: `${formatQty(e.totalGramasiDelta)} ${e.item.satHitung}`,
          keterangan: e.keterangan || '-',
        })),
      };
    }

    return {
      isDraft: false,
      rows: mapLogsToExportRows(filteredHistoryLogs),
    };
  }, [
    queue,
    selectedItem,
    calc.totalPack,
    calc.totalGramasi,
    fullPacks,
    partialPackCount,
    partialContent,
    keterangan,
    transactionDateTime,
    userId,
    isMasuk,
    filteredHistoryLogs,
  ]);

  async function runExcelExport(
    rows: ReturnType<typeof mapLogsToExportRows>,
    subtitle: string,
    fmt: 'xlsx' | 'xls',
    prefixSuffix = ''
  ) {
    if (rows.length === 0) return;
    try {
      const titleLabel = isMasuk ? 'LAPORAN BARANG MASUK (+)' : 'LAPORAN BARANG KELUAR (-)';
      await exportGenericTableToExcel({
        title: titleLabel,
        subtitle,
        sheetName: isMasuk ? 'BARANG MASUK' : 'BARANG KELUAR',
        headers: [
          'NO',
          'TANGGAL & JAM',
          'USER',
          'NAMA BARANG',
          'PACK UTUH',
          'PACK ECERAN',
          'TOTAL PACK',
          'TOTAL GRAM/PORSI',
          'KETERANGAN',
        ],
        rows: rows.map((r) => [
          r.no,
          r.waktu,
          r.user,
          r.namaBarang,
          r.packUtuh,
          r.packKurang,
          r.totalPack,
          r.totalGram,
          r.keterangan,
        ]),
        filePrefix: `${isMasuk ? 'BARANG_MASUK' : 'BARANG_KELUAR'}${prefixSuffix}`,
        format: fmt,
        colWidths: [6, 22, 14, 28, 12, 18, 14, 18, 34],
      });
      onNotify(
        `Data ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} disimpan (${fmt.toUpperCase()}).`,
        'success'
      );
    } catch {
      onNotify(`Gagal menyimpan data (${fmt.toUpperCase()}).`, 'error');
    }
  }

  const buildStockWpsBinary = useCallback(
    (fmt: 'xls' | 'xlsx') =>
      buildGenericTableExcelBuffer({
        title: isMasuk ? 'LAPORAN BARANG MASUK (+)' : 'LAPORAN BARANG KELUAR (-)',
        subtitle: `${
          exportDataset.isDraft ? 'Daftar Input Saat Ini' : 'Riwayat Transaksi Tersimpan'
        } · Oleh: ${userId} · ${new Date().toLocaleString('id-ID')}`,
        sheetName: isMasuk ? 'BARANG MASUK' : 'BARANG KELUAR',
        headers: [
          'NO',
          'TANGGAL & JAM',
          'USER',
          'NAMA BARANG',
          'PACK UTUH',
          'PACK ECERAN',
          'TOTAL PACK',
          'TOTAL GRAM/PORSI',
          'KETERANGAN',
        ],
        rows: exportDataset.rows.map((r) => [
          r.no,
          r.waktu,
          r.user,
          r.namaBarang,
          r.packUtuh,
          r.packKurang,
          r.totalPack,
          r.totalGram,
          r.keterangan,
        ]),
        format: fmt,
        colWidths: [6, 22, 14, 28, 12, 18, 14, 18, 34],
      }),
    [exportDataset, isMasuk, userId]
  );

  const wpsSync = useWpsDirectSync({
    docKey: isMasuk ? 'masuk' : 'keluar',
    buildBinary: buildStockWpsBinary,
    token,
    onNotify,
  });

  useEffect(() => {
    if (!wpsSync.wpsAutoSync || exportDataset.rows.length === 0) return;
    const timer = window.setTimeout(() => {
      wpsSync.triggerAutoSync();
    }, 900);
    return () => window.clearTimeout(timer);
  }, [exportDataset.rows, wpsSync.wpsAutoSync, wpsSync.triggerAutoSync]);

  async function runWordExport(
    rows: ReturnType<typeof mapLogsToExportRows>,
    subtitle: string,
    prefixSuffix = ''
  ) {
    if (rows.length === 0) return;
    try {
      await exportGenericTableToWord({
        title: isMasuk ? 'LAPORAN BARANG MASUK (+)' : 'LAPORAN BARANG KELUAR (-)',
        subtitle,
        headers: [
          'NO',
          'TANGGAL & JAM',
          'USER',
          'NAMA BARANG',
          'PACK UTUH',
          'PACK ECERAN',
          'TOTAL PACK',
          'TOTAL GRAM/PORSI',
          'KETERANGAN',
        ],
        colAligns: ['center', 'left', 'left', 'left', 'right', 'right', 'right', 'right', 'left'],
        rows: rows.map((r) => [
          r.no,
          r.waktu,
          r.user,
          r.namaBarang,
          r.packUtuh,
          r.packKurang,
          r.totalPack,
          r.totalGram,
          r.keterangan,
        ]),
        filePrefix: `${isMasuk ? 'BARANG_MASUK' : 'BARANG_KELUAR'}${prefixSuffix}`,
      });
      onNotify(
        `Data ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} disimpan (MS Word .docx).`,
        'success'
      );
    } catch {
      onNotify('Gagal menyimpan file MS Word (.docx).', 'error');
    }
  }

  async function runImageExport(
    rows: ReturnType<typeof mapLogsToExportRows>,
    subtitle: string,
    fmt: 'png' | 'jpg',
    prefixSuffix = ''
  ) {
    if (rows.length === 0) return;
    try {
      const sliced = rows.slice(0, 60);
      await exportReportAsImage({
        title: isMasuk ? 'LAPORAN BARANG MASUK (+)' : 'LAPORAN BARANG KELUAR (-)',
        subtitle,
        headers: [
          'NO',
          'TANGGAL & JAM',
          'USER',
          'NAMA BARANG',
          'UTUH',
          'ECERAN',
          'TOTAL PACK',
          'GRAM/PORSI',
          'KETERANGAN',
        ],
        colAligns: ['center', 'left', 'left', 'left', 'right', 'right', 'right', 'right', 'left'],
        rows: sliced.map((r) => ({
          cells: [
            String(r.no),
            r.waktu,
            r.user,
            r.namaBarang,
            String(r.packUtuh),
            r.packKurang,
            r.totalPack,
            r.totalGram,
            r.keterangan,
          ],
        })),
        footerCells: [
          'TOTAL',
          `${sliced.length} Baris`,
          userId,
          '',
          '',
          '',
          '',
          '',
          'Siap Kirim WA',
        ],
        fileNameBase: `${isMasuk ? 'BARANG_MASUK' : 'BARANG_KELUAR'}${prefixSuffix}`,
        format: fmt,
      });
      onNotify(
        `Gambar ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} (${fmt.toUpperCase()}) siap dikirim ke WA.`,
        'success'
      );
    } catch {
      onNotify(`Gagal membuat gambar (${fmt.toUpperCase()}).`, 'error');
    }
  }

  function runWhatsAppExport(rows: ReturnType<typeof mapLogsToExportRows>) {
    if (rows.length === 0) return;
    const textLines = rows
      .slice(0, 40)
      .map(
        (r) =>
          `${r.no}. [${r.waktu}] *${r.namaBarang}* — ${r.totalPack} pack (${r.totalGram}) _[${r.keterangan}]_`
      )
      .join('\n');
    const msg = `*${
      isMasuk ? 'LAPORAN BARANG MASUK' : 'LAPORAN BARANG KELUAR'
    }*\nDiekspor: ${new Date().toLocaleString('id-ID')}\nOleh: ${userId}\n\n${textLines}`;
    void openWhatsAppSafely(msg, (notice, tone) =>
      onNotify(notice, tone === 'error' ? 'error' : 'success')
    );
  }

  const historyExportRows = useMemo(
    () => mapLogsToExportRows(filteredHistoryLogs),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [filteredHistoryLogs, isMasuk]
  );

  function setQuickDatePreset(preset: 'all' | 'today' | '7days') {
    if (preset === 'all') {
      setDateFrom('');
      setDateTo('');
      return;
    }
    const today = new Date();
    const todayStr = toLocalDateInputValue(today);
    if (preset === 'today') {
      setDateFrom(todayStr);
      setDateTo(todayStr);
      return;
    }
    const past = new Date();
    past.setDate(past.getDate() - 6);
    setDateFrom(toLocalDateInputValue(past));
    setDateTo(todayStr);
  }

  return (
    <div className="max-w-5xl mx-auto space-y-6">
      {/* Header Banner */}
      <div className="p-5 sm:p-6 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3.5">
            <div
              className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${
                isMasuk
                  ? 'bg-emerald-100 text-emerald-700 dark:bg-emerald-950 dark:text-emerald-300'
                  : 'bg-rose-100 text-rose-700 dark:bg-rose-950 dark:text-rose-300'
              }`}
            >
              {isMasuk ? (
                <ArrowDownCircle className="w-5 h-5" />
              ) : (
                <ArrowUpCircle className="w-5 h-5" />
              )}
            </div>
            <div>
              <h1 className="font-display text-lg sm:text-xl font-bold text-slate-900 dark:text-white">
                {isMasuk ? 'Form Barang Masuk (+)' : 'Form Barang Keluar (-)'}
              </h1>
              <p className="text-sm text-slate-500 dark:text-slate-400">
                {isMasuk
                  ? 'Input penerimaan pack utuh dan pack eceran/kurang. Riwayat & tanggal tersimpan otomatis.'
                  : 'Input pengeluaran pack utuh dan pack eceran/kurang. Riwayat & tanggal tersimpan otomatis.'}
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={() => onOpenOcr(direction)}
            className="inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 dark:hover:bg-sky-500 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <Camera className="w-4 h-4" />
            <span>Scan Foto Nota / Catatan (AI OCR)</span>
          </button>
        </div>

        <div className="pt-3 border-t border-slate-100 dark:border-slate-800">
          <ExportToolbar
            label={`Save PC & Kirim ${isMasuk ? 'Masuk' : 'Keluar'}:`}
            disabled={exportDataset.rows.length === 0}
            wpsLinkedName={wpsSync.wpsLinkedName}
            wpsAutoSync={wpsSync.wpsAutoSync}
            wpsBusy={wpsSync.wpsBusy}
            inIframe={wpsSync.inIframe}
            canShareApk={wpsSync.canShareApk}
            onSaveSameWps={() => wpsSync.handleSaveSameWps(false)}
            onChangeWpsFile={() => wpsSync.handleSaveSameWps(true)}
            onToggleWpsAutoSync={wpsSync.handleToggleWpsAutoSync}
            onShareWpsApk={wpsSync.handleShareWpsApk}
            onExportDocx={() =>
              runWordExport(
                exportDataset.rows,
                `${
                  exportDataset.isDraft ? 'Daftar Input Saat Ini' : 'Riwayat Transaksi Tersimpan'
                } · Oleh: ${userId} · ${new Date().toLocaleString('id-ID')}`
              )
            }
            onExportXlsx={() =>
              runExcelExport(
                exportDataset.rows,
                `${
                  exportDataset.isDraft ? 'Daftar Input Saat Ini' : 'Riwayat Transaksi Tersimpan'
                } · Oleh: ${userId} · ${new Date().toLocaleString('id-ID')}`,
                'xlsx'
              )
            }
            onExportXls={() =>
              runExcelExport(
                exportDataset.rows,
                `${
                  exportDataset.isDraft ? 'Daftar Input Saat Ini' : 'Riwayat Transaksi Tersimpan'
                } · Oleh: ${userId} · ${new Date().toLocaleString('id-ID')}`,
                'xls'
              )
            }
            onExportPng={() =>
              runImageExport(
                exportDataset.rows,
                `${
                  exportDataset.isDraft ? 'Daftar Input' : 'Riwayat Transaksi'
                } · Oleh: ${userId} · ${new Date().toLocaleString('id-ID')}`,
                'png'
              )
            }
            onExportJpg={() =>
              runImageExport(
                exportDataset.rows,
                `${
                  exportDataset.isDraft ? 'Daftar Input' : 'Riwayat Transaksi'
                } · Oleh: ${userId} · ${new Date().toLocaleString('id-ID')}`,
                'jpg'
              )
            }
            onSendWhatsApp={() => runWhatsAppExport(exportDataset.rows)}
          />
        </div>
      </div>

      {/* Main Transaction Form */}
      <form
        onSubmit={handleSubmitNow}
        className="p-5 sm:p-6 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-6"
      >
        {/* Step 1: Barang + Tanggal Transaksi */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
          <div className="lg:col-span-8 space-y-2">
            <label className="block text-sm font-semibold text-slate-800 dark:text-slate-200">
              1. Pencarian Barang Cepat (Master Stok)
            </label>
            <SearchableItemSelect
              items={items}
              selectedId={selectedItemId}
              onSelect={(item) => setSelectedItemId(item?.id || '')}
            />
            {isSelectedInQueue && selectedItem && (
              <p className="text-xs font-semibold text-rose-600 dark:text-rose-400">
                Item &ldquo;{selectedItem.namaBarang}&rdquo; sudah ada di Antrian Batch — tidak dapat
                ditambahkan lagi.
              </p>
            )}
          </div>

          <div className="lg:col-span-4 space-y-2">
            <label className="flex items-center justify-between text-sm font-semibold text-slate-800 dark:text-slate-200">
              <span className="inline-flex items-center gap-1.5">
                <Calendar className="w-4 h-4 text-[#1B365D] dark:text-sky-400" />
                <span>Tanggal &amp; Jam {isMasuk ? 'Masuk' : 'Keluar'}</span>
              </span>
              <button
                type="button"
                onClick={() => setTransactionDateTime(toLocalDateTimeInputValue())}
                className="text-[11px] font-semibold text-[#1B365D] dark:text-sky-400 hover:underline"
              >
                Sekarang
              </button>
            </label>
            <input
              type="datetime-local"
              value={transactionDateTime}
              onChange={(e) => setTransactionDateTime(e.target.value)}
              className="w-full min-h-[44px] px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white font-mono-num text-xs sm:text-sm outline-none focus:ring-2 focus:ring-[#1B365D]"
            />
          </div>
        </div>

        {selectedItem && (
          <div className="space-y-3">
            <div className="p-3.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 text-xs sm:text-sm">
              <div>
                <span className="font-bold text-slate-900 dark:text-white">
                  {selectedItem.namaBarang}
                </span>
                <span className="mx-2 text-slate-400">·</span>
                <span className="text-slate-600 dark:text-slate-300">
                  Standar:{' '}
                  <strong className="font-mono-num">
                    {formatQty(selectedItem.isiPerSat)} {selectedItem.satHitung}/pack
                  </strong>
                </span>
              </div>
              <div className="font-mono-num text-slate-700 dark:text-slate-300">
                Stok Saat Ini:{' '}
                <strong>
                  {formatQty(computeSisaStok(selectedItem))} sat (
                  {formatQty(computeTotalGramasi(selectedItem))} {selectedItem.satHitung})
                </strong>
              </div>
            </div>

            {/* Smart Helper: Convert Portions/Weight Directly OR Split Mismatched Pack Totals */}
            <div className="p-3.5 rounded-lg border border-sky-200 dark:border-sky-800 bg-sky-50/70 dark:bg-sky-950/30 space-y-2.5">
              <div className="text-xs font-bold text-[#1B365D] dark:text-sky-300">
                Hitung Otomatis Porsian / Cek Selisih Pack (Opsional)
              </div>
              <p className="text-[11px] text-slate-600 dark:text-slate-300">
                Jika nota hanya menulis porsian (misal &ldquo;20 {selectedItem.satHitung}&rdquo;)
                atau jumlah pack tidak sesuai isinya (misal &ldquo;5 pack tapi hanya 48{' '}
                {selectedItem.satHitung}&rdquo;), isi di bawah untuk membagi pack utuh &amp; pack
                kurang beserta keterangannya otomatis.
              </p>
              <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5 items-end">
                <div className="sm:col-span-4">
                  <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                    Jumlah Pack di Nota (kosongkan jika hanya {selectedItem.satHitung})
                  </label>
                  <input
                    type="number"
                    step="any"
                    min="0"
                    value={quickPackCountInput}
                    onChange={(e) => setQuickPackCountInput(e.target.value)}
                    placeholder="Contoh: 5"
                    className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-mono-num"
                  />
                </div>
                <div className="sm:col-span-5">
                  <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                    Total {selectedItem.satHitung} Diterima
                  </label>
                  <input
                    type="number"
                    step="any"
                    min="0"
                    value={quickTotalContentInput}
                    onChange={(e) => setQuickTotalContentInput(e.target.value)}
                    placeholder={`Contoh: 20 atau 48 ${selectedItem.satHitung}`}
                    className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-mono-num"
                  />
                </div>
                <div className="sm:col-span-3">
                  <button
                    type="button"
                    onClick={applyQuickPackSplit}
                    className="w-full px-3 py-2 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 text-white text-xs font-semibold cursor-pointer whitespace-nowrap"
                  >
                    Hitung &amp; Terapkan
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* Step 2: Dual Input Columns (Pack Utuh vs Pack Eceran/Kurang) */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
          {/* Column 1: Pack Standar / Utuh */}
          <div className="p-4 sm:p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <h2 className="font-display text-sm font-bold text-slate-900 dark:text-white">
                Kolom 1 · Pack Standar / Utuh
              </h2>
              <span className="text-xs font-mono-num text-slate-500 dark:text-slate-400">
                Isi penuh standar
              </span>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1.5">
                Jumlah Pack Utuh
              </label>
              <input
                type="number"
                step="any"
                min="0"
                value={fullPacksInput}
                onChange={(e) => setFullPacksInput(e.target.value)}
                placeholder="0"
                className="w-full min-h-[44px] px-3.5 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white font-mono-num text-base font-semibold outline-none focus:ring-2 focus:ring-[#1B365D]"
              />
            </div>

            <div className="pt-2 border-t border-slate-200 dark:border-slate-800 flex items-center justify-between text-xs">
              <span className="text-slate-500 dark:text-slate-400">Otomatis Terhitung:</span>
              <span className="font-mono-num font-bold text-slate-900 dark:text-white text-sm">
                {selectedItem
                  ? `${formatQty(fullPacks)} × ${formatQty(selectedItem.isiPerSat)} = ${formatQty(
                      calc.fullGramasi
                    )} ${selectedItem.satHitung}`
                  : '0'}
              </span>
            </div>
          </div>

          {/* Column 2: Pack Isi Berbeda / Pack Kurang / Eceran */}
          <div className="p-4 sm:p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <h2 className="font-display text-sm font-bold text-slate-900 dark:text-white">
                Kolom 2 · Pack Kurang / Eceran
              </h2>
              <span className="text-xs font-mono-num text-slate-500 dark:text-slate-400">
                Isi tidak genap
              </span>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1.5">
                  Jumlah Pack Eceran
                </label>
                <input
                  type="number"
                  step="any"
                  min="0"
                  value={partialPackCountInput}
                  onChange={(e) => setPartialPackCountInput(e.target.value)}
                  placeholder="0"
                  className="w-full min-h-[44px] px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white font-mono-num text-base font-semibold outline-none focus:ring-2 focus:ring-[#1B365D]"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1.5">
                  Isi Manual ({selectedItem ? selectedItem.satHitung : 'porsi/kg'})
                </label>
                <input
                  type="number"
                  step="any"
                  min="0"
                  value={partialContentInput}
                  onChange={(e) => setPartialContentInput(e.target.value)}
                  placeholder="0"
                  className="w-full min-h-[44px] px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white font-mono-num text-base font-semibold outline-none focus:ring-2 focus:ring-[#1B365D]"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1.5">
                Keterangan Pack Kurang / Catatan
              </label>
              <input
                type="text"
                value={keterangan}
                onChange={(e) => setKeterangan(e.target.value)}
                placeholder="Contoh: 1 pack kurang isi 8 porsi / supplier A"
                className="w-full min-h-[42px] px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-white text-sm outline-none focus:ring-2 focus:ring-[#1B365D]"
              />
            </div>
          </div>
        </div>

        {/* Live Automatic Combination Summary */}
        {selectedItem && (
          <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-100/70 dark:bg-slate-800/50 grid grid-cols-1 sm:grid-cols-3 gap-4 items-center">
            <div>
              <div className="text-xs text-slate-500 dark:text-slate-400">
                Total Gabungan ke Master Stok
              </div>
              <div className="font-mono-num text-lg font-bold text-slate-900 dark:text-white">
                {isMasuk ? '+' : '-'}
                {formatQty(calc.totalPack)} pack
              </div>
            </div>
            <div>
              <div className="text-xs text-slate-500 dark:text-slate-400">
                Total Gramasi / Porsi
              </div>
              <div className="font-mono-num text-lg font-bold text-slate-900 dark:text-white">
                {isMasuk ? '+' : '-'}
                {formatQty(calc.totalGramasi)} {selectedItem.satHitung}
              </div>
            </div>
            <div>
              <div className="text-xs text-slate-500 dark:text-slate-400">
                Proyeksi Sisa Stok Setelah Simpan
              </div>
              <div
                className={`font-mono-num text-lg font-bold ${
                  calc.projectedSisa < 0
                    ? 'text-rose-600 dark:text-rose-400'
                    : calc.projectedSisa === 0
                    ? 'text-amber-600 dark:text-amber-400'
                    : 'text-emerald-700 dark:text-emerald-400'
                }`}
              >
                {formatQty(calc.projectedSisa)} pack ({formatQty(calc.projectedGramasi)}{' '}
                {selectedItem.satHitung})
              </div>
            </div>
          </div>
        )}

        {/* Action Buttons */}
        <div className="flex flex-wrap items-center justify-between gap-3 pt-2">
          <button
            type="button"
            disabled={!selectedItem || calc.totalPack <= 0}
            onClick={handleAddToQueue}
            className="inline-flex items-center gap-2 px-4 py-2.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-sm font-semibold transition-colors disabled:opacity-40 whitespace-nowrap"
          >
            <Plus className="w-4 h-4" />
            <span>Tambah ke Daftar Batch ({queue.length})</span>
          </button>

          <button
            type="submit"
            disabled={submitting || (queue.length === 0 && (!selectedItem || calc.totalPack <= 0))}
            className={`inline-flex items-center gap-2 px-6 py-2.5 rounded-lg text-white text-sm font-semibold transition-colors disabled:opacity-40 whitespace-nowrap ${
              isMasuk
                ? 'bg-emerald-700 hover:bg-emerald-800 dark:bg-emerald-600 dark:hover:bg-emerald-500'
                : 'bg-rose-700 hover:bg-rose-800 dark:bg-rose-600 dark:hover:bg-rose-500'
            }`}
          >
            <CheckCircle2 className="w-4 h-4" />
            <span>
              {submitting
                ? 'Menyimpan...'
                : queue.length > 0
                ? `Simpan ${
                    queue.length + (selectedItem && calc.totalPack > 0 ? 1 : 0)
                  } Item ke Master Stok`
                : isMasuk
                ? 'Simpan Barang Masuk'
                : 'Simpan Barang Keluar'}
            </span>
          </button>
        </div>
      </form>

      {/* Batch Queue List */}
      {queue.length > 0 && (
        <div className="p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-3">
          <div className="flex items-center justify-between">
            <h3 className="font-display text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <PackagePlus className="w-4 h-4 text-[#1B365D] dark:text-sky-400" />
              <span>Antrian Batch Transaksi ({queue.length} item)</span>
            </h3>
            <button
              type="button"
              onClick={() => setQueue([])}
              className="text-xs font-semibold text-rose-600 dark:text-rose-400 hover:underline"
            >
              Kosongkan Daftar
            </button>
          </div>
          <div className="divide-y divide-slate-100 dark:divide-slate-800">
            {queue.map((entry) => (
              <div
                key={entry.localId}
                className="py-2.5 flex items-center justify-between gap-4 text-sm"
              >
                <div className="min-w-0">
                  <div className="font-semibold text-slate-900 dark:text-white truncate">
                    {entry.item.namaBarang}
                  </div>
                  <div className="text-xs text-slate-500 dark:text-slate-400">
                    Utuh: {entry.fullPacks} pack · Eceran: {entry.partialPackCount} pack (
                    {entry.partialContent} {entry.item.satHitung})
                    {entry.keterangan ? ` · ${entry.keterangan}` : ''}
                  </div>
                </div>
                <div className="flex items-center gap-3 shrink-0">
                  <div className="text-right font-mono-num">
                    <div className="font-bold text-slate-900 dark:text-white">
                      {isMasuk ? '+' : '-'}
                      {formatQty(entry.totalPackDelta)} pack
                    </div>
                    <div className="text-xs text-slate-500 dark:text-slate-400">
                      {formatQty(entry.totalGramasiDelta)} {entry.item.satHitung}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      setQueue((prev) => prev.filter((q) => q.localId !== entry.localId))
                    }
                    aria-label="Hapus dari antrian"
                    className="p-1.5 text-slate-400 hover:text-rose-600"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Saved Transaction History (Always visible for Barang Masuk & Barang Keluar with Date Filter & Downloads) */}
      <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
        <div className="p-4 sm:p-5 border-b border-slate-200 dark:border-slate-800 space-y-3.5">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <div
                className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${
                  isMasuk
                    ? 'bg-emerald-100 text-emerald-700 dark:bg-emerald-950 dark:text-emerald-300'
                    : 'bg-rose-100 text-rose-700 dark:bg-rose-950 dark:text-rose-300'
                }`}
              >
                <History className="w-4 h-4" />
              </div>
              <div>
                <h2 className="font-display text-sm sm:text-base font-bold text-slate-900 dark:text-white">
                  Riwayat {isMasuk ? 'Barang Masuk (+)' : 'Barang Keluar (-)'} (
                  {filteredHistoryLogs.length})
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  Total terfilter:{' '}
                  <strong className="font-mono-num">
                    {isMasuk ? '+' : '-'}
                    {formatQty(historySummary.totalPack)} pack
                  </strong>{' '}
                  dari {historySummary.count} transaksi
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => setQuickDatePreset('all')}
                className={`px-2.5 py-1.5 rounded-lg border text-xs font-semibold transition-colors whitespace-nowrap ${
                  !dateFrom && !dateTo
                    ? 'border-[#1B365D] bg-[#1B365D] text-white dark:border-sky-500 dark:bg-sky-600'
                    : 'border-slate-300 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800'
                }`}
              >
                Semua
              </button>
              <button
                type="button"
                onClick={() => setQuickDatePreset('today')}
                className={`px-2.5 py-1.5 rounded-lg border text-xs font-semibold transition-colors whitespace-nowrap ${
                  dateFrom && dateFrom === dateTo && dateFrom === toLocalDateInputValue()
                    ? 'border-[#1B365D] bg-[#1B365D] text-white dark:border-sky-500 dark:bg-sky-600'
                    : 'border-slate-300 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800'
                }`}
              >
                Hari Ini
              </button>
              <button
                type="button"
                onClick={() => setQuickDatePreset('7days')}
                className="px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                7 Hari
              </button>
            </div>
          </div>

          {/* Search & Date Range Filters */}
          <div className="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-center">
            <div className="md:col-span-6 relative">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={historySearch}
                onChange={(e) => setHistorySearch(e.target.value)}
                placeholder={`Cari riwayat ${isMasuk ? 'barang masuk' : 'barang keluar'}...`}
                className="w-full min-h-[38px] pl-9 pr-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs sm:text-sm outline-none focus:ring-2 focus:ring-[#1B365D]"
              />
            </div>

            <div className="md:col-span-3 flex items-center gap-1.5">
              <span className="text-[11px] font-semibold text-slate-500 whitespace-nowrap">
                Dari:
              </span>
              <input
                type="date"
                value={dateFrom}
                onChange={(e) => setDateFrom(e.target.value)}
                aria-label="Filter dari tanggal"
                className="w-full min-h-[38px] px-2.5 py-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs font-mono-num"
              />
            </div>

            <div className="md:col-span-3 flex items-center gap-1.5">
              <span className="text-[11px] font-semibold text-slate-500 whitespace-nowrap">
                Sampai:
              </span>
              <input
                type="date"
                value={dateTo}
                onChange={(e) => setDateTo(e.target.value)}
                aria-label="Filter sampai tanggal"
                className="w-full min-h-[38px] px-2.5 py-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs font-mono-num"
              />
            </div>
          </div>

          {/* Dedicated Export Buttons for Saved History */}
          <div className="pt-2 border-t border-slate-100 dark:border-slate-800">
            <ExportToolbar
              label={`Download Riwayat ${isMasuk ? 'Masuk' : 'Keluar'}:`}
              disabled={historyExportRows.length === 0}
              onExportDocx={() =>
                runWordExport(
                  historyExportRows,
                  `Riwayat ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} (${
                    dateFrom || dateTo ? `${dateFrom || '...'} s/d ${dateTo || '...'}` : 'Semua Tanggal'
                  }) · Oleh: ${userId}`,
                  '_RIWAYAT'
                )
              }
              onExportXlsx={() =>
                runExcelExport(
                  historyExportRows,
                  `Riwayat ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} (${
                    dateFrom || dateTo ? `${dateFrom || '...'} s/d ${dateTo || '...'}` : 'Semua Tanggal'
                  }) · Oleh: ${userId}`,
                  'xlsx',
                  '_RIWAYAT'
                )
              }
              onExportXls={() =>
                runExcelExport(
                  historyExportRows,
                  `Riwayat ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} (${
                    dateFrom || dateTo ? `${dateFrom || '...'} s/d ${dateTo || '...'}` : 'Semua Tanggal'
                  }) · Oleh: ${userId}`,
                  'xls',
                  '_RIWAYAT'
                )
              }
              onExportPng={() =>
                runImageExport(
                  historyExportRows,
                  `Riwayat ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} · ${
                    dateFrom || dateTo ? `${dateFrom || '...'} s/d ${dateTo || '...'}` : 'Semua Tanggal'
                  }`,
                  'png',
                  '_RIWAYAT'
                )
              }
              onExportJpg={() =>
                runImageExport(
                  historyExportRows,
                  `Riwayat ${isMasuk ? 'Barang Masuk' : 'Barang Keluar'} · ${
                    dateFrom || dateTo ? `${dateFrom || '...'} s/d ${dateTo || '...'}` : 'Semua Tanggal'
                  }`,
                  'jpg',
                  '_RIWAYAT'
                )
              }
              onSendWhatsApp={() => runWhatsAppExport(historyExportRows)}
            />
          </div>
        </div>

        {/* History Table */}
        <div className="overflow-x-auto max-h-[420px] sheet-scroll">
          <table className="w-full border-collapse text-xs">
            <thead className="sticky top-0 z-10 bg-[#1B365D] text-white">
              <tr>
                <th className="border border-[#2A4A78] px-2.5 py-2.5 text-center w-10">No</th>
                <th className="border border-[#2A4A78] px-3 py-2.5 text-left whitespace-nowrap">
                  Tanggal &amp; Jam
                </th>
                <th className="border border-[#2A4A78] px-3 py-2.5 text-left whitespace-nowrap">
                  User ID
                </th>
                <th className="border border-[#2A4A78] px-3 py-2.5 text-left">Nama Barang</th>
                <th className="border border-[#2A4A78] px-2.5 py-2.5 text-right whitespace-nowrap">
                  Pack Utuh
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-2.5 text-right whitespace-nowrap">
                  Pack Eceran
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-2.5 text-right whitespace-nowrap">
                  Total Pack
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-2.5 text-right whitespace-nowrap">
                  Gramasi / Porsi
                </th>
                <th className="border border-[#2A4A78] px-3 py-2.5 text-left">Keterangan</th>
              </tr>
            </thead>
            <tbody>
              {filteredHistoryLogs.length === 0 ? (
                <tr>
                  <td
                    colSpan={9}
                    className="px-4 py-10 text-center text-slate-500 dark:text-slate-400"
                  >
                    Belum ada riwayat {isMasuk ? 'barang masuk' : 'barang keluar'} untuk filter
                    tanggal yang dipilih.
                  </td>
                </tr>
              ) : (
                filteredHistoryLogs.map((log, idx) => (
                  <tr
                    key={log.id}
                    className={
                      idx % 2 === 1
                        ? 'bg-[#F0F6FF]/60 dark:bg-slate-800/40'
                        : 'bg-white dark:bg-slate-900'
                    }
                  >
                    <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center font-mono-num">
                      {idx + 1}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 font-mono-num whitespace-nowrap text-slate-700 dark:text-slate-300">
                      {formatLogDateTime(log.timestamp)}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                      {log.userId}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 font-semibold text-slate-900 dark:text-slate-100">
                      {log.namaBarang}
                      {log.viaOcr && (
                        <span className="ml-1.5 text-[10px] font-bold text-sky-700 dark:text-sky-300">
                          [OCR]
                        </span>
                      )}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right font-mono-num">
                      {formatQty(log.packUtuh ?? 0)}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right font-mono-num">
                      {log.packKurangIsi
                        ? `${log.packKurangCount || 1} (${formatQty(log.packKurangIsi)} ${
                            log.satHitung || ''
                          })`
                        : '0'}
                    </td>
                    <td
                      className={`border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right font-mono-num font-bold whitespace-nowrap ${
                        isMasuk
                          ? 'text-emerald-700 dark:text-emerald-400'
                          : 'text-rose-700 dark:text-rose-400'
                      }`}
                    >
                      {isMasuk ? '+' : '-'}
                      {formatQty(log.totalPackDelta ?? 0)} sat
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                      {formatQty(log.totalGramasiDelta ?? 0)} {log.satHitung || ''}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-slate-700 dark:text-slate-300">
                      {log.keterangan}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
