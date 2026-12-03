import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Check,
  Pencil,
  Plus,
  Search,
  ShoppingCart,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useWpsDirectSync } from '../hooks/useWpsDirectSync';
import {
  KATEGORI_LIST,
  MasterItem,
  SAT_HITUNG_OPTIONS,
  computeSisaStok,
  computeTotalGramasi,
  findDuplicateMasterItem,
  formatQty,
  getItemMinStok,
  getStockHealthStatus,
  getStockStatusNote,
  roundQty,
} from '../types/inventory';
import {
  buildMasterExcelBuffer,
  exportMasterToExcel,
  parseWpsExcelFile,
} from '../utils/excelSync';
import { exportMasterStockReportImage } from '../utils/imageExport';
import { exportGenericTableToWord } from '../utils/wordExport';
import { ExportToolbar } from './ExportToolbar';

interface MasterStokTableProps {
  items: MasterItem[];
  userId: string;
  token?: string;
  onUpdateItem: (id: string, patch: Partial<MasterItem>) => Promise<void>;
  onAddItem: (payload: {
    kategori: string;
    namaBarang: string;
    isiPerSat: number;
    satHitung: string;
    stokAwal: number;
    minStok: number;
    keterangan: string;
  }) => Promise<MasterItem>;
  onDeleteItem: (id: string) => Promise<void>;
  onSyncExcelRows: (
    rows: unknown[],
    fileName: string
  ) => Promise<{ updatedCount: number; addedCount: number }>;
  onGoToOrder: () => void;
  onNotify: (msg: string, type?: 'success' | 'error') => void;
}

export const MasterStokTable: React.FC<MasterStokTableProps> = ({
  items,
  userId,
  token,
  onUpdateItem,
  onAddItem,
  onDeleteItem,
  onSyncExcelRows,
  onGoToOrder,
  onNotify,
}) => {
  const [search, setSearch] = useState('');
  const [kategoriFilter, setKategoriFilter] = useState<string>('ALL');
  const [statusFilter, setStatusFilter] = useState<
    'ALL' | 'OK' | 'MENIPIS' | 'ZERO' | 'MINUS'
  >('ALL');
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState<Partial<MasterItem>>({});
  const [savingEdit, setSavingEdit] = useState(false);

  const [addingItem, setAddingItem] = useState(false);
  const [newRowDraft, setNewRowDraft] = useState<{
    kategori: string;
    namaBarang: string;
    isiPerSat: number;
    satHitung: string;
    stokAwal: number;
    minStok: number;
    keterangan: string;
  } | null>(null);
  const [pendingFocusNewRow, setPendingFocusNewRow] = useState(false);

  const [exporting, setExporting] = useState(false);
  const [importing, setImporting] = useState(false);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const newRowRef = useRef<HTMLTableRowElement | null>(null);
  const newNameInputRef = useRef<HTMLInputElement | null>(null);
  const nameInputRef = useRef<HTMLInputElement | null>(null);

  const filteredItems = useMemo(() => {
    const q = search.trim().toLowerCase();
    return items.filter((item) => {
      if (kategoriFilter !== 'ALL' && item.kategori !== kategoriFilter) return false;
      const health = getStockHealthStatus(item);
      if (statusFilter === 'ZERO' && health !== 'HABIS') return false;
      if (statusFilter === 'MINUS' && health !== 'MINUS') return false;
      if (statusFilter === 'MENIPIS' && health !== 'MENIPIS') return false;
      if (statusFilter === 'OK' && health !== 'AMAN') return false;
      if (!q) return true;
      return (
        item.namaBarang.toLowerCase().includes(q) ||
        item.kategori.toLowerCase().includes(q) ||
        item.satHitung.toLowerCase().includes(q) ||
        getStockStatusNote(item).toLowerCase().includes(q) ||
        String(item.no).includes(q)
      );
    });
  }, [items, search, kategoriFilter, statusFilter]);

  useEffect(() => {
    if (!pendingFocusNewRow || !newRowDraft) return;
    if (newRowRef.current) {
      newRowRef.current.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
    if (newNameInputRef.current) {
      newNameInputRef.current.focus();
      newNameInputRef.current.select();
    }
    setPendingFocusNewRow(false);
  }, [pendingFocusNewRow, newRowDraft]);

  const duplicateEditItem = useMemo(() => {
    if (!editingId) return undefined;
    return findDuplicateMasterItem(items, editDraft.namaBarang ?? '', editingId);
  }, [items, editingId, editDraft.namaBarang]);

  const duplicateNewItem = useMemo(() => {
    if (!newRowDraft) return undefined;
    return findDuplicateMasterItem(items, newRowDraft.namaBarang);
  }, [items, newRowDraft]);

  const globalCounts = useMemo(() => {
    let low = 0;
    let zero = 0;
    let minus = 0;
    for (const item of items) {
      const h = getStockHealthStatus(item);
      if (h === 'MENIPIS') low += 1;
      else if (h === 'HABIS') zero += 1;
      else if (h === 'MINUS') minus += 1;
    }
    return { low, zero, minus, needOrder: low + zero + minus };
  }, [items]);

  const totals = useMemo(() => {
    return filteredItems.reduce(
      (acc, item) => {
        const sisa = computeSisaStok(item);
        return {
          stokAwal: roundQty(acc.stokAwal + item.stokAwal),
          masuk: roundQty(acc.masuk + item.masuk),
          keluar: roundQty(acc.keluar + item.keluar),
          sisaStok: roundQty(acc.sisaStok + sisa),
        };
      },
      { stokAwal: 0, masuk: 0, keluar: 0, sisaStok: 0 }
    );
  }, [filteredItems]);

  function startEdit(item: MasterItem) {
    setEditingId(item.id);
    setEditDraft({
      kategori: item.kategori,
      namaBarang: item.namaBarang,
      isiPerSat: item.isiPerSat,
      satHitung: item.satHitung,
      stokAwal: item.stokAwal,
      masuk: item.masuk,
      keluar: item.keluar,
      minStok: getItemMinStok(item),
      keterangan: item.keterangan || '',
    });
  }

  async function saveEdit() {
    if (!editingId) return;
    const trimmedName = String(editDraft.namaBarang ?? '').trim();
    if (!trimmedName) {
      onNotify('Nama barang wajib diisi.', 'error');
      return;
    }
    const dup = findDuplicateMasterItem(items, trimmedName, editingId);
    if (dup) {
      onNotify(
        `Item "${dup.namaBarang}" sudah ada di Master Stok (Baris #${dup.no}). Tidak bisa menggunakan nama yang sama.`,
        'error'
      );
      return;
    }
    setSavingEdit(true);
    try {
      await onUpdateItem(editingId, { ...editDraft, namaBarang: trimmedName });
      setEditingId(null);
      setEditDraft({});
    } finally {
      setSavingEdit(false);
    }
  }

  function handleInlineKeyDown(e: React.KeyboardEvent) {
    if (e.key === 'Enter') {
      e.preventDefault();
      saveEdit();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      setEditingId(null);
      setEditDraft({});
    }
  }

  function handleOpenNewRowDraft() {
    setEditingId(null);
    setEditDraft({});
    setSearch('');
    setKategoriFilter('ALL');
    setStatusFilter('ALL');
    if (!newRowDraft) {
      setNewRowDraft({
        kategori: 'Item Baru / Tambahan',
        namaBarang: '',
        isiPerSat: 1,
        satHitung: 'pack',
        stokAwal: 0,
        minStok: 5,
        keterangan: '',
      });
    }
    setPendingFocusNewRow(true);
  }

  async function saveNewRowDraft() {
    if (!newRowDraft || addingItem) return;
    const trimmedName = newRowDraft.namaBarang.trim();
    if (!trimmedName) {
      onNotify('Nama barang baru wajib diisi.', 'error');
      newNameInputRef.current?.focus();
      return;
    }
    const dup = findDuplicateMasterItem(items, trimmedName);
    if (dup) {
      onNotify(
        `Item "${dup.namaBarang}" sudah ada di Master Stok (Baris #${dup.no}). Tidak bisa ditambahkan lagi.`,
        'error'
      );
      return;
    }
    if (!Number.isFinite(newRowDraft.isiPerSat) || newRowDraft.isiPerSat <= 0) {
      onNotify('ISI / SAT harus lebih dari 0.', 'error');
      return;
    }
    setAddingItem(true);
    try {
      await onAddItem({
        ...newRowDraft,
        namaBarang: trimmedName,
      });
      setNewRowDraft(null);
    } finally {
      setAddingItem(false);
    }
  }

  function handleNewRowKeyDown(e: React.KeyboardEvent) {
    if (e.key === 'Enter') {
      e.preventDefault();
      saveNewRowDraft();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      setNewRowDraft(null);
    }
  }

  async function handleExportExcel(fmt: 'xlsx' | 'xls') {
    setExporting(true);
    try {
      await exportMasterToExcel(filteredItems, userId, fmt);
      onNotify(`File ${fmt.toUpperCase()} Master Stok berhasil diunduh.`, 'success');
    } catch {
      onNotify(`Gagal mengekspor file ${fmt.toUpperCase()}.`, 'error');
    } finally {
      setExporting(false);
    }
  }

  const buildMasterWpsBinary = useCallback(
    (fmt: 'xls' | 'xlsx') => buildMasterExcelBuffer(filteredItems, userId, fmt),
    [filteredItems, userId]
  );

  const wpsSync = useWpsDirectSync({
    docKey: 'master',
    buildBinary: buildMasterWpsBinary,
    token,
    onNotify,
  });

  useEffect(() => {
    if (!wpsSync.wpsAutoSync || items.length === 0) return;
    const timer = window.setTimeout(() => {
      wpsSync.triggerAutoSync();
    }, 900);
    return () => window.clearTimeout(timer);
  }, [items, wpsSync.wpsAutoSync, wpsSync.triggerAutoSync]);

  async function handleExportWord() {
    if (filteredItems.length === 0) return;
    setExporting(true);
    try {
      const todayIso = new Date().toISOString().slice(0, 10);
      await exportGenericTableToWord({
        title: 'LAPORAN STOK BARANG — MASTER STOK GUDANG CENTRAL',
        subtitle: `Dicetak oleh: ${userId} · ${new Date().toLocaleString('id-ID')} · ${filteredItems.length} dari ${items.length} item`,
        headers: [
          'NO',
          'TANGGAL',
          'NAMA BARANG',
          'ISI / SATUAN',
          'AWAL',
          'MASUK',
          'KELUAR',
          'AKHIR',
          'TOTAL GRAMASI/PORSI',
          'STATUS',
        ],
        colAligns: [
          'center',
          'center',
          'left',
          'right',
          'right',
          'right',
          'right',
          'right',
          'right',
          'center',
        ],
        rows: filteredItems.map((item) => [
          item.no,
          item.updatedAt ? item.updatedAt.slice(0, 10) : todayIso,
          item.namaBarang,
          `${formatQty(item.isiPerSat)} ${item.satHitung}`,
          formatQty(item.stokAwal),
          `+${formatQty(item.masuk)}`,
          `-${formatQty(item.keluar)}`,
          `${formatQty(computeSisaStok(item))} ${item.satKemasan || 'pack'}`,
          `${formatQty(computeTotalGramasi(item))} ${item.satHitung}`,
          getStockHealthStatus(item),
        ]),
        footerRow: [
          'TOTAL',
          '',
          `${filteredItems.length} Item`,
          '',
          formatQty(totals.stokAwal),
          `+${formatQty(totals.masuk)}`,
          `-${formatQty(totals.keluar)}`,
          formatQty(totals.sisaStok),
          '',
          `${globalCounts.needOrder} Menipis`,
        ],
        filePrefix: 'Laporan_Stok',
      });
      onNotify('File MS Word (.docx) Laporan Stok berhasil diunduh.', 'success');
    } catch {
      onNotify('Gagal mengekspor file MS Word (.docx).', 'error');
    } finally {
      setExporting(false);
    }
  }

  async function handleExportImage(fmt: 'png' | 'jpg') {
    if (filteredItems.length === 0) return;
    setExporting(true);
    try {
      const todayIso = new Date().toISOString().slice(0, 10);
      const printedAt = new Date().toLocaleString('id-ID', {
        weekday: 'long',
        day: '2-digit',
        month: 'long',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit',
      });

      await exportMasterStockReportImage({
        reportTitle: `Laporan Stok Barang — ${userId}`,
        printedSubtitle: `Dicetak: ${printedAt} · Master Stok Gudang Central Real-Time`,
        totalItemsCount: filteredItems.length,
        totalAllItemsCount: items.length,
        totalMasukText: `+${formatQty(totals.masuk)}`,
        totalKeluarText: `-${formatQty(totals.keluar)}`,
        lowOrEmptyCount: globalCounts.needOrder,
        rows: filteredItems.map((item) => {
          const sisa = computeSisaStok(item);
          const totalGram = computeTotalGramasi(item);
          const h = getStockHealthStatus(item);
          const kem = item.satKemasan || 'pack';
          return {
            tanggal: item.updatedAt ? item.updatedAt.slice(0, 10) : todayIso,
            namaBarang: item.namaBarang,
            isiSatuan: `${formatQty(item.isiPerSat)} ${item.satHitung}`,
            awal: formatQty(item.stokAwal),
            masuk: `+${formatQty(item.masuk)}`,
            keluar: `-${formatQty(item.keluar)}`,
            akhir: `${formatQty(sisa)} ${kem}`,
            totalGramasi: `${formatQty(totalGram)} ${item.satHitung}`,
            status: h,
          };
        }),
        format: fmt,
      });
      onNotify(`Gambar Laporan Stok (${fmt.toUpperCase()}) siap dikirim ke WhatsApp.`, 'success');
    } catch {
      onNotify(`Gagal membuat gambar Laporan Stok (${fmt.toUpperCase()}).`, 'error');
    } finally {
      setExporting(false);
    }
  }

  async function handleFileUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    setImporting(true);
    try {
      const rows = await parseWpsExcelFile(file);
      const res = await onSyncExcelRows(rows, file.name);
      onNotify(
        `Sinkronisasi WPS/Excel selesai: ${res.updatedCount} barang diperbarui, ${res.addedCount} barang baru ditambahkan.`,
        'success'
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal membaca file Excel/WPS.';
      onNotify(msg, 'error');
    } finally {
      setImporting(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  }

  return (
    <div className="space-y-4">
      {/* Spreadsheet Toolbar */}
      <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-3">
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
          <div>
            <h1 className="font-display text-base sm:text-lg font-bold text-slate-900 dark:text-white tracking-tight">
              MASTER STOK GUDANG CENTRAL (AUTO PACK &amp; AUTO GRAMASI/PORSI)
            </h1>
            <div className="text-xs text-slate-500 dark:text-slate-400 flex flex-wrap items-center gap-x-2 gap-y-1 mt-0.5">
              <span>Total {items.length} Item Master</span>
              <span aria-hidden="true">·</span>
              <span className="text-orange-700 dark:text-orange-400 font-semibold">
                Menipis: {globalCounts.low}
              </span>
              <span aria-hidden="true">·</span>
              <span className="text-amber-700 dark:text-amber-400 font-semibold">
                Habis (0): {globalCounts.zero}
              </span>
              <span aria-hidden="true">·</span>
              <span className="text-rose-700 dark:text-rose-400 font-semibold">
                Minus (&lt;0): {globalCounts.minus}
              </span>
              <span aria-hidden="true">·</span>
              <span className="text-slate-400 dark:text-slate-500">
                Klik ganda baris atau ikon pensil untuk edit langsung · Tekan Enter untuk simpan
              </span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={addingItem}
              onClick={handleOpenNewRowDraft}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 dark:hover:bg-sky-500 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0 disabled:opacity-60 cursor-pointer"
            >
              <Plus className="w-4 h-4" />
              <span>
                {addingItem ? 'Menyimpan...' : `Tambah Barang (Baris #${items.length + 1})`}
              </span>
            </button>

            {globalCounts.needOrder > 0 && (
              <button
                type="button"
                onClick={onGoToOrder}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <ShoppingCart className="w-4 h-4" />
                <span>Order Barang Menipis ({globalCounts.needOrder})</span>
              </button>
            )}

            <input
              id="master-excel-upload"
              ref={fileInputRef}
              type="file"
              disabled={importing}
              accept=".xlsx,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv,*/*"
              onChange={handleFileUpload}
              className="sr-only"
            />
            <label
              htmlFor="master-excel-upload"
              className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                importing ? 'opacity-60 pointer-events-none' : ''
              }`}
            >
              <Upload className="w-4 h-4 text-sky-600 dark:text-sky-400" />
              <span>{importing ? 'Sinkronisasi...' : 'Upload / Sync File WPS (.xlsx)'}</span>
            </label>
          </div>
        </div>

        {/* Universal Export Row */}
        <div className="pt-2 border-t border-slate-100 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <ExportToolbar
            label="Save PC & Download Gambar:"
            disabled={exporting || filteredItems.length === 0}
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

        {/* Search & Filters */}
        <div className="flex flex-col md:flex-row gap-2.5 pt-2 border-t border-slate-100 dark:border-slate-800">
          <div className="relative flex-1">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari nomor, nama barang, kategori, satuan, atau keterangan stok..."
              className="w-full min-h-[40px] pl-9 pr-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-sm text-slate-900 dark:text-slate-100 outline-none focus:ring-2 focus:ring-[#1B365D] dark:focus:ring-sky-500"
            />
          </div>

          <select
            value={kategoriFilter}
            onChange={(e) => setKategoriFilter(e.target.value)}
            aria-label="Filter Kategori"
            className="min-h-[40px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-sm text-slate-800 dark:text-slate-100 outline-none focus:ring-2 focus:ring-[#1B365D]"
          >
            <option value="ALL">Semua Kategori</option>
            {KATEGORI_LIST.map((kat) => (
              <option key={kat} value={kat}>
                {kat}
              </option>
            ))}
          </select>

          <div className="flex items-center gap-1 p-1 rounded-lg bg-slate-100 dark:bg-slate-800 shrink-0 overflow-x-auto">
            {(
              [
                ['ALL', 'Semua'],
                ['OK', 'Aman'],
                ['MENIPIS', `Menipis (${globalCounts.low})`],
                ['ZERO', `Habis (${globalCounts.zero})`],
                ['MINUS', `Minus (${globalCounts.minus})`],
              ] as const
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                onClick={() => setStatusFilter(key)}
                className={`px-2.5 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  statusFilter === key
                    ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-sm'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Summary KPI Strip matching Laporan Stok */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
          <div className="text-xs text-slate-500 dark:text-slate-400">Total Item</div>
          <div className="font-display text-lg sm:text-xl font-bold text-slate-900 dark:text-white mt-0.5">
            {items.length} Barang
          </div>
        </div>
        <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
          <div className="text-xs text-slate-500 dark:text-slate-400">Total Masuk</div>
          <div className="font-display text-lg sm:text-xl font-bold font-mono-num text-emerald-600 dark:text-emerald-400 mt-0.5">
            +{formatQty(totals.masuk)}
          </div>
        </div>
        <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
          <div className="text-xs text-slate-500 dark:text-slate-400">Total Keluar</div>
          <div className="font-display text-lg sm:text-xl font-bold font-mono-num text-slate-900 dark:text-white mt-0.5">
            -{formatQty(totals.keluar)}
          </div>
        </div>
        <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
          <div className="text-xs text-slate-500 dark:text-slate-400">Stok Menipis / Habis</div>
          <div
            className={`font-display text-lg sm:text-xl font-bold mt-0.5 ${
              globalCounts.needOrder > 0
                ? 'text-rose-600 dark:text-rose-400'
                : 'text-emerald-600 dark:text-emerald-400'
            }`}
          >
            {globalCounts.needOrder} Item
          </div>
        </div>
      </div>

      {/* Professional Excel Replica Table */}
      <div className="rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 overflow-hidden shadow-xs">
        <div className="overflow-x-auto max-h-[66vh] sheet-scroll">
          <table className="w-full border-collapse text-xs sm:text-[13px]">
            <thead className="sticky top-0 z-20">
              <tr className="bg-[#1B365D] text-white">
                <th className="border border-[#2A4A78] px-2.5 py-3 text-center font-semibold whitespace-nowrap w-12">
                  NO
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-3 text-center font-semibold whitespace-nowrap">
                  TANGGAL
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-left font-semibold whitespace-nowrap min-w-[140px]">
                  KATEGORI
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-left font-semibold whitespace-nowrap min-w-[180px]">
                  NAMA BARANG
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-3 text-right font-semibold whitespace-nowrap">
                  ISI / SAT
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-3 text-center font-semibold whitespace-nowrap">
                  SAT HITUNG
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-right font-semibold whitespace-nowrap">
                  AWAL
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-right font-semibold whitespace-nowrap">
                  MASUK (+)
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-right font-semibold whitespace-nowrap">
                  KELUAR (-)
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-right font-semibold whitespace-nowrap">
                  AKHIR (SISA)
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-right font-semibold whitespace-nowrap min-w-[145px]">
                  TOTAL GRAMASI / PORSI
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-3 text-center font-semibold whitespace-nowrap">
                  STATUS
                </th>
                <th className="border border-[#2A4A78] px-2.5 py-3 text-right font-semibold whitespace-nowrap">
                  BATAS MIN
                </th>
                <th className="border border-[#2A4A78] px-3 py-3 text-left font-semibold whitespace-nowrap min-w-[200px]">
                  KETERANGAN STOK
                </th>
                <th className="sticky right-0 z-30 bg-[#1B365D] border border-[#2A4A78] px-2.5 py-3 text-center font-semibold whitespace-nowrap w-24 shadow-[-6px_0_12px_-6px_rgba(15,23,42,0.35)]">
                  AKSI
                </th>
              </tr>
            </thead>

            <tbody>
              {filteredItems.length === 0 ? (
                <tr>
                  <td
                    colSpan={15}
                    className="px-6 py-12 text-center text-sm text-slate-500 dark:text-slate-400"
                  >
                    Tidak ada barang yang cocok dengan filter pencarian Anda.
                  </td>
                </tr>
              ) : (
                filteredItems.map((item, idx) => {
                  const isEditing = editingId === item.id;
                  const draftItem: MasterItem = isEditing
                    ? {
                        ...item,
                        ...editDraft,
                        isiPerSat: Number(editDraft.isiPerSat ?? item.isiPerSat),
                        stokAwal: Number(editDraft.stokAwal ?? item.stokAwal),
                        masuk: Number(editDraft.masuk ?? item.masuk),
                        keluar: Number(editDraft.keluar ?? item.keluar),
                        minStok: Number(editDraft.minStok ?? getItemMinStok(item)),
                      }
                    : item;
                  const sisa = computeSisaStok(draftItem);
                  const totalGram = computeTotalGramasi(draftItem);
                  const health = getStockHealthStatus(draftItem);

                  const rowStripe =
                    idx % 2 === 1
                      ? 'bg-[#F0F6FF] dark:bg-slate-800/40'
                      : 'bg-white dark:bg-slate-900';

                  const sisaCellClass =
                    health === 'MINUS'
                      ? 'bg-rose-100 dark:bg-rose-950/70 text-rose-900 dark:text-rose-200 font-bold'
                      : health === 'HABIS'
                      ? 'bg-amber-100 dark:bg-amber-950/70 text-amber-900 dark:text-amber-200 font-bold'
                      : health === 'MENIPIS'
                      ? 'bg-orange-100 dark:bg-orange-950/60 text-orange-900 dark:text-orange-200 font-bold'
                      : 'font-bold text-slate-900 dark:text-slate-100';

                  return (
                    <tr
                      key={item.id}
                      onDoubleClick={() => {
                        if (!isEditing) startEdit(item);
                      }}
                      title={!isEditing ? 'Klik ganda untuk mengedit baris ini' : undefined}
                      className={`${
                        isEditing ? 'bg-sky-50 dark:bg-sky-950/40' : rowStripe
                      } hover:bg-sky-50/80 dark:hover:bg-slate-800/80 transition-colors`}
                    >
                      <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center font-mono-num text-slate-600 dark:text-slate-400">
                        {item.no}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                        {item.updatedAt ? item.updatedAt.slice(0, 10) : '2026-12-01'}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-slate-700 dark:text-slate-300">
                        {isEditing ? (
                          <select
                            value={editDraft.kategori ?? item.kategori}
                            onChange={(e) =>
                              setEditDraft((d) => ({ ...d, kategori: e.target.value }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            className="w-full px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-xs"
                          >
                            {KATEGORI_LIST.map((k) => (
                              <option key={k} value={k}>
                                {k}
                              </option>
                            ))}
                          </select>
                        ) : (
                          item.kategori
                        )}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 font-semibold text-slate-900 dark:text-slate-100">
                        {isEditing ? (
                          <div className="space-y-1">
                            <input
                              ref={nameInputRef}
                              type="text"
                              value={editDraft.namaBarang ?? item.namaBarang}
                              onChange={(e) =>
                                setEditDraft((d) => ({ ...d, namaBarang: e.target.value }))
                              }
                              onKeyDown={handleInlineKeyDown}
                              className={`w-full px-2 py-1 rounded border bg-white dark:bg-slate-950 text-xs ${
                                duplicateEditItem
                                  ? 'border-rose-500 ring-1 ring-rose-500'
                                  : 'border-slate-300 dark:border-slate-600'
                              }`}
                            />
                            {duplicateEditItem && (
                              <div className="text-[11px] font-semibold text-rose-600 dark:text-rose-400">
                                Item &ldquo;{duplicateEditItem.namaBarang}&rdquo; sudah ada (Baris #
                                {duplicateEditItem.no})!
                              </div>
                            )}
                          </div>
                        ) : (
                          <div className="flex items-center justify-between gap-2">
                            <span>{item.namaBarang}</span>
                            <button
                              type="button"
                              onClick={() => startEdit(item)}
                              aria-label={`Edit cepat ${item.namaBarang}`}
                              className="sm:hidden p-1 rounded text-slate-400 hover:text-[#1B365D] dark:hover:text-sky-400 shrink-0"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        )}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right font-mono-num text-slate-800 dark:text-slate-200">
                        {isEditing ? (
                          <input
                            type="number"
                            step="any"
                            min="0.001"
                            value={editDraft.isiPerSat ?? item.isiPerSat}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                isiPerSat: parseFloat(e.target.value) || 0,
                              }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            className="w-20 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                          />
                        ) : (
                          formatQty(item.isiPerSat)
                        )}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center text-slate-700 dark:text-slate-300">
                        {isEditing ? (
                          <select
                            value={editDraft.satHitung ?? item.satHitung}
                            onChange={(e) =>
                              setEditDraft((d) => ({ ...d, satHitung: e.target.value }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            className="px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-xs"
                          >
                            {SAT_HITUNG_OPTIONS.map((u) => (
                              <option key={u} value={u}>
                                {u}
                              </option>
                            ))}
                          </select>
                        ) : (
                          item.satHitung
                        )}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num text-slate-800 dark:text-slate-200">
                        {isEditing ? (
                          <input
                            type="number"
                            step="any"
                            value={editDraft.stokAwal ?? item.stokAwal}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                stokAwal: parseFloat(e.target.value) || 0,
                              }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            className="w-20 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                          />
                        ) : (
                          formatQty(item.stokAwal)
                        )}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                        {isEditing ? (
                          <input
                            type="number"
                            step="any"
                            min="0"
                            value={editDraft.masuk ?? item.masuk}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                masuk: parseFloat(e.target.value) || 0,
                              }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            className="w-20 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                          />
                        ) : (
                          formatQty(item.masuk)
                        )}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num text-rose-700 dark:text-rose-400">
                        {isEditing ? (
                          <input
                            type="number"
                            step="any"
                            min="0"
                            value={editDraft.keluar ?? item.keluar}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                keluar: parseFloat(e.target.value) || 0,
                              }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            className="w-20 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                          />
                        ) : (
                          formatQty(item.keluar)
                        )}
                      </td>
                      <td
                        className={`border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num whitespace-nowrap ${sisaCellClass}`}
                      >
                        <div className="inline-flex items-center justify-end gap-1">
                          {health !== 'AMAN' && <AlertTriangle className="w-3.5 h-3.5 shrink-0" />}
                          <span>
                            {formatQty(sisa)} {draftItem.satKemasan || 'pack'}
                          </span>
                        </div>
                      </td>
                      <td
                        className={`border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num whitespace-nowrap ${sisaCellClass}`}
                      >
                        {formatQty(totalGram)} {draftItem.satHitung}
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center font-bold whitespace-nowrap">
                        <span
                          className={
                            health === 'MINUS'
                              ? 'text-rose-600 dark:text-rose-400'
                              : health === 'HABIS'
                              ? 'text-amber-700 dark:text-amber-400'
                              : health === 'MENIPIS'
                              ? 'text-orange-600 dark:text-orange-400'
                              : 'text-emerald-600 dark:text-emerald-400'
                          }
                        >
                          {health}
                        </span>
                      </td>
                      <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right font-mono-num text-slate-600 dark:text-slate-300">
                        {isEditing ? (
                          <input
                            type="number"
                            step="any"
                            min="0"
                            value={editDraft.minStok ?? getItemMinStok(item)}
                            onChange={(e) =>
                              setEditDraft((d) => ({
                                ...d,
                                minStok: parseFloat(e.target.value) || 0,
                              }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            className="w-16 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                          />
                        ) : (
                          formatQty(getItemMinStok(item))
                        )}
                      </td>
                      <td
                        className={`border border-slate-200 dark:border-slate-700 px-3 py-2 text-xs ${
                          health !== 'AMAN'
                            ? sisaCellClass
                            : 'text-slate-600 dark:text-slate-400'
                        }`}
                      >
                        {isEditing ? (
                          <input
                            type="text"
                            value={editDraft.keterangan ?? item.keterangan ?? ''}
                            onChange={(e) =>
                              setEditDraft((d) => ({ ...d, keterangan: e.target.value }))
                            }
                            onKeyDown={handleInlineKeyDown}
                            placeholder="Catatan tambahan..."
                            className="w-full px-2 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-xs font-normal text-slate-900 dark:text-slate-100"
                          />
                        ) : (
                          getStockStatusNote(draftItem)
                        )}
                      </td>
                      <td
                        className={`sticky right-0 z-10 border border-slate-200 dark:border-slate-700 px-2 py-1.5 text-center shadow-[-6px_0_12px_-6px_rgba(15,23,42,0.12)] ${
                          isEditing
                            ? 'bg-sky-50 dark:bg-sky-950'
                            : idx % 2 === 1
                            ? 'bg-[#F0F6FF] dark:bg-slate-800'
                            : 'bg-white dark:bg-slate-900'
                        }`}
                      >
                        {isEditing ? (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              disabled={savingEdit || Boolean(duplicateEditItem)}
                              onClick={saveEdit}
                              aria-label="Simpan perubahan"
                              title={
                                duplicateEditItem
                                  ? `Item "${duplicateEditItem.namaBarang}" sudah ada`
                                  : 'Simpan perubahan'
                              }
                              className="p-1.5 rounded bg-emerald-600 text-white hover:bg-emerald-700 disabled:opacity-40 cursor-pointer"
                            >
                              <Check className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => {
                                setEditingId(null);
                                setEditDraft({});
                              }}
                              aria-label="Batal edit"
                              className="p-1.5 rounded bg-slate-200 dark:bg-slate-700 text-slate-700 dark:text-slate-200 cursor-pointer"
                            >
                              <X className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        ) : confirmDeleteId === item.id ? (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={async () => {
                                setConfirmDeleteId(null);
                                await onDeleteItem(item.id);
                              }}
                              className="px-2 py-1 rounded bg-rose-600 hover:bg-rose-700 text-white text-[11px] font-bold cursor-pointer"
                            >
                              Hapus
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteId(null)}
                              className="px-2 py-1 rounded bg-slate-200 dark:bg-slate-700 text-slate-700 dark:text-slate-200 text-[11px] font-semibold cursor-pointer"
                            >
                              Batal
                            </button>
                          </div>
                        ) : (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => {
                                setConfirmDeleteId(null);
                                startEdit(item);
                              }}
                              aria-label={`Edit ${item.namaBarang}`}
                              className="p-1.5 rounded text-slate-500 hover:text-[#1B365D] dark:hover:text-sky-400 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteId(item.id)}
                              aria-label={`Hapus ${item.namaBarang}`}
                              className="p-1.5 rounded text-slate-400 hover:text-rose-600 dark:hover:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/50 cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}

              {/* Inline New Row Draft (#76+) with Live Duplicate Check */}
              {newRowDraft && (
                <tr
                  ref={newRowRef}
                  className="bg-sky-50 dark:bg-sky-950/50 border-t-2 border-sky-300 dark:border-sky-700"
                >
                  <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center font-mono-num font-bold text-[#1B365D] dark:text-sky-300">
                    {items.length + 1}
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                    {new Date().toISOString().slice(0, 10)}
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2">
                    <select
                      value={newRowDraft.kategori}
                      onChange={(e) =>
                        setNewRowDraft((d) => (d ? { ...d, kategori: e.target.value } : d))
                      }
                      onKeyDown={handleNewRowKeyDown}
                      className="w-full px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-xs"
                    >
                      {KATEGORI_LIST.map((k) => (
                        <option key={k} value={k}>
                          {k}
                        </option>
                      ))}
                    </select>
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2">
                    <div className="space-y-1">
                      <input
                        ref={newNameInputRef}
                        type="text"
                        value={newRowDraft.namaBarang}
                        onChange={(e) =>
                          setNewRowDraft((d) => (d ? { ...d, namaBarang: e.target.value } : d))
                        }
                        onKeyDown={handleNewRowKeyDown}
                        placeholder="Ketik nama barang baru..."
                        className={`w-full px-2 py-1 rounded border bg-white dark:bg-slate-950 text-xs font-semibold ${
                          duplicateNewItem
                            ? 'border-rose-500 ring-1 ring-rose-500'
                            : 'border-slate-300 dark:border-slate-600'
                        }`}
                      />
                      {duplicateNewItem && (
                        <div className="text-[11px] font-semibold text-rose-600 dark:text-rose-400">
                          Item &ldquo;{duplicateNewItem.namaBarang}&rdquo; sudah ada (Baris #
                          {duplicateNewItem.no}) — tidak bisa ditambahkan!
                        </div>
                      )}
                    </div>
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right">
                    <input
                      type="number"
                      step="any"
                      min="0.001"
                      value={newRowDraft.isiPerSat}
                      onChange={(e) =>
                        setNewRowDraft((d) =>
                          d ? { ...d, isiPerSat: parseFloat(e.target.value) || 0 } : d
                        )
                      }
                      onKeyDown={handleNewRowKeyDown}
                      className="w-20 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                    />
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center">
                    <select
                      value={newRowDraft.satHitung}
                      onChange={(e) =>
                        setNewRowDraft((d) => (d ? { ...d, satHitung: e.target.value } : d))
                      }
                      onKeyDown={handleNewRowKeyDown}
                      className="px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-xs"
                    >
                      {SAT_HITUNG_OPTIONS.map((u) => (
                        <option key={u} value={u}>
                          {u}
                        </option>
                      ))}
                    </select>
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right">
                    <input
                      type="number"
                      step="any"
                      min="0"
                      value={newRowDraft.stokAwal}
                      onChange={(e) =>
                        setNewRowDraft((d) =>
                          d ? { ...d, stokAwal: parseFloat(e.target.value) || 0 } : d
                        )
                      }
                      onKeyDown={handleNewRowKeyDown}
                      className="w-20 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                    />
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                    0
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num text-rose-700 dark:text-rose-400">
                    0
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num font-bold">
                    {formatQty(newRowDraft.stokAwal)} pack
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num font-bold">
                    {formatQty(roundQty(newRowDraft.stokAwal * newRowDraft.isiPerSat))}{' '}
                    {newRowDraft.satHitung}
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-center font-bold text-xs text-slate-500">
                    BARU
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-2.5 py-2 text-right">
                    <input
                      type="number"
                      step="any"
                      min="0"
                      value={newRowDraft.minStok}
                      onChange={(e) =>
                        setNewRowDraft((d) =>
                          d ? { ...d, minStok: parseFloat(e.target.value) || 0 } : d
                        )
                      }
                      onKeyDown={handleNewRowKeyDown}
                      className="w-16 px-1.5 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-right text-xs font-mono-num"
                    />
                  </td>
                  <td className="border border-slate-200 dark:border-slate-700 px-3 py-2">
                    <input
                      type="text"
                      value={newRowDraft.keterangan}
                      onChange={(e) =>
                        setNewRowDraft((d) => (d ? { ...d, keterangan: e.target.value } : d))
                      }
                      onKeyDown={handleNewRowKeyDown}
                      placeholder="Catatan tambahan..."
                      className="w-full px-2 py-1 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-950 text-xs"
                    />
                  </td>
                  <td className="sticky right-0 z-10 bg-sky-50 dark:bg-sky-950 border border-slate-200 dark:border-slate-700 px-2 py-1.5 text-center shadow-[-6px_0_12px_-6px_rgba(15,23,42,0.12)]">
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        disabled={addingItem || Boolean(duplicateNewItem)}
                        onClick={saveNewRowDraft}
                        aria-label="Simpan barang baru"
                        title={
                          duplicateNewItem
                            ? `Item "${duplicateNewItem.namaBarang}" sudah ada`
                            : 'Simpan barang baru'
                        }
                        className="p-1.5 rounded bg-emerald-600 text-white hover:bg-emerald-700 disabled:opacity-40 cursor-pointer"
                      >
                        <Check className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() => setNewRowDraft(null)}
                        aria-label="Batal tambah barang"
                        className="p-1.5 rounded bg-slate-200 dark:bg-slate-700 text-slate-700 dark:text-slate-200 cursor-pointer"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </td>
                </tr>
              )}

              {/* Quick Bottom Row Button for Adding #73+ directly inside spreadsheet */}
              <tr className="bg-slate-50 dark:bg-slate-950">
                <td
                  colSpan={15}
                  className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-left"
                >
                  <button
                    type="button"
                    disabled={addingItem}
                    onClick={handleOpenNewRowDraft}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md bg-sky-50 dark:bg-sky-950/60 hover:bg-sky-100 dark:hover:bg-sky-900/70 border border-sky-200 dark:border-sky-800 text-[#1B365D] dark:text-sky-300 text-xs font-semibold transition-colors cursor-pointer disabled:opacity-60"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>
                      {addingItem
                        ? 'Menyimpan baris...'
                        : `+ Tambah Baris Baru Langsung ke Master Stok (Baris #${items.length + 1})`}
                    </span>
                  </button>
                </td>
              </tr>
            </tbody>

            {/* Sticky Bottom Totals Row */}
            <tfoot className="sticky bottom-0 z-20">
              <tr className="bg-[#1B365D] text-white font-bold">
                <td
                  colSpan={6}
                  className="border border-[#2A4A78] px-3 py-3 text-center tracking-wide"
                >
                  TOTAL KESELURUHAN ({filteredItems.length} ITEM)
                </td>
                <td className="border border-[#2A4A78] px-3 py-3 text-right font-mono-num">
                  {formatQty(totals.stokAwal)}
                </td>
                <td className="border border-[#2A4A78] px-3 py-3 text-right font-mono-num text-emerald-200">
                  +{formatQty(totals.masuk)}
                </td>
                <td className="border border-[#2A4A78] px-3 py-3 text-right font-mono-num text-rose-200">
                  -{formatQty(totals.keluar)}
                </td>
                <td className="border border-[#2A4A78] px-3 py-3 text-right font-mono-num">
                  {formatQty(totals.sisaStok)}
                </td>
                <td
                  colSpan={5}
                  className="border border-[#2A4A78] px-3 py-3 text-center text-xs font-normal text-sky-100"
                >
                  Rumus: AWAL + MASUK - KELUAR · Batas Menipis otomatis terpantau
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  );
};
