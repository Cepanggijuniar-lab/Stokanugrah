import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDownCircle,
  ArrowUpCircle,
  Calendar,
  Camera,
  CheckCircle2,
  History,
  PackagePlus,
  Pencil,
  Plus,
  Search,
  Trash2,
  X,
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
  const [editingLocalId, setEditingLocalId] = useState<string | null>(null);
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
    () =>
      Boolean(
        selectedItem &&
          queue.some((q) => q.item.id === selectedItem.id && q.localId !== editingLocalId)
      ),
    [selectedItem, queue, editingLocalId]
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
    setEditingLocalId(null);
    setSelectedItemId('');
    setFullPacksInput('0');
    setPartialPackCountInput('0');
    setPartialContentInput('0');
    setKeterangan('');
    setIsPackMismatch(false);
    setQuickPackCountInput('');
    setQuickTotalContentInput('');
  }

  function handleStartEditQueueItem(entry: StockDraftEntry) {
    setEditingLocalId(entry.localId);
    setSelectedItemId(entry.item.id);
    setFullPacksInput(String(entry.fullPacks));
    setPartialPackCountInput(String(entry.partialPackCount));
    setPartialContentInput(String(entry.partialContent));
    setKeterangan(entry.keterangan || '');
    setIsPackMismatch(Boolean(entry.isPackMismatch));
    setQuickPackCountInput('');
    setQuickTotalContentInput('');
    window.scrollTo({ top: 0, behavior: 'smooth' });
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

    const duplicate = queue.some(
      (q) => q.item.id === selectedItem.id && q.localId !== editingLocalId
    );
    if (duplicate) {
      onNotify(
        `Item "${selectedItem.namaBarang}" sudah ada di daftar Antrian Batch. Tidak bisa ditambahkan dua kali.`,
        'error'
      );
      return;
    }

    if (editingLocalId) {
      setQueue((prev) =>
        prev.map((q) =>
          q.localId === editingLocalId
            ? {
                ...q,
                item: selectedItem,
                fullPacks,
                partialPackCount,
                partialContent,
                totalPackDelta: calc.totalPack,
                totalGramasiDelta: calc.totalGramasi,
                keterangan: keterangan.trim(),
                isPackMismatch,
              }
            : q
        )
      );
      onNotify(`Item "${selectedItem.namaBarang}" berhasil diperbarui.`, 'success');
      resetFields();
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
    let entriesToSend = [...queue];

    if (selectedItem && calc.totalPack > 0) {
      const duplicate = queue.some(
        (q) => q.item.id === selectedItem.id && q.localId !== editingLocalId
      );
      if (duplicate) {
        onNotify(
          `Item "${selectedItem.namaBarang}" sudah ada di daftar Antrian Batch. Hapus dari antrian atau ganti barang sebelum menyimpan.`,
          'error'
        );
        return;
      }

      const currentPayload: StockDraftEntry = {
        localId: editingLocalId || 'current',
        item: selectedItem,
        fullPacks,
        partialPackCount,
        partialContent,
        totalPackDelta: calc.totalPack,
        totalGramasiDelta: calc.totalGramasi,
        keterangan: keterangan.trim(),
        isPackMismatch,
      };

      if (editingLocalId) {
        entriesToSend = entriesToSend.map((q) =>
          q.localId === editingLocalId ? currentPayload : q
        );
      } else {
        entriesToSend.push(currentPayload);
      }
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
      let list = [...queue];
      if (selectedItem && calc.totalPack > 0) {
        const draftObj: StockDraftEntry = {
          localId: editingLocalId || 'current',
          item: selectedItem,
          fullPacks,
          partialPackCount,
          partialContent,
          totalPackDelta: calc.totalPack,
          totalGramasiDelta: calc.totalGramasi,
          keterangan: keterangan.trim(),
        };
        if (editingLocalId) {
          list = list.map((q) => (q.localId === editingLocalId ? draftObj : q));
        } else {
          list.push(draftObj);
        }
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
    editingLocalId,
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

  const pendingSubmitCount =
    queue.length +
    (selectedItem && calc.totalPack > 0 && !editingLocalId ? 1 : 0);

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
        className={`p-5 sm:p-6 rounded-xl border bg-white dark:bg-slate-900 space-y-6 ${
          editingLocalId
            ? 'border-amber-400 dark:border-amber-500 ring-2 ring-amber-200 dark:ring-amber-900/40'
            : 'border-slate-200 dark:border-slate-800'
        }`}
      >
        {editingLocalId && (
          <div className="p-3 rounded-lg bg-amber-50 dark:bg-amber-950/50 border border-amber-300 dark:border-amber-700 flex items-center justify-between gap-2 text-xs">
            <span className="font-semibold text-amber-800 dark:text-amber-200">
              Mode Edit Item Antrian — ubah barang atau jumlah pack di bawah, lalu klik &ldquo;Simpan
              Perubahan Item&rdquo;.
            </span>
            <button
              type="button"
              onClick={resetFields}
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-white dark:bg-slate-800 border border-amber-300 dark:border-amber-700 text-amber-800 dark:text-amber-200 font-semibold whitespace-nowrap"
            >
              <X className="w-3.5 h-3.5" />
              <span>Batal Edit</span>
            </button>
          </div>
        )}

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
                    className="w-full px-3 py-2 rounded-lg border border-slate-3
