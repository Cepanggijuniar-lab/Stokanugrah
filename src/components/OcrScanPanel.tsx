import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  Camera,
  CheckCircle2,
  ClipboardPaste,
  FileImage,
  Loader2,
  Plus,
  RefreshCw,
  ScanText,
  Sparkles,
  Trash2,
  Upload,
  Video,
  X,
} from 'lucide-react';
import { useWpsDirectSync } from '../hooks/useWpsDirectSync';
import {
  MasterItem,
  OcrMatchedItem,
  WarehouseState,
  findDuplicateMasterItem,
  formatQty,
} from '../types/inventory';
import {
  buildGenericTableExcelBuffer,
  exportGenericTableToExcel,
} from '../utils/excelSync';
import { exportReportAsImage } from '../utils/imageExport';
import { openWhatsAppSafely } from '../utils/mobileDownload';
import {
  findBestMasterMatch,
  normalizeQuantityForMasterItem,
} from '../utils/stockNormalization';
import { exportGenericTableToWord } from '../utils/wordExport';
import { apiFetch } from '../utils/apiClient';
import { ExportToolbar } from './ExportToolbar';
import { SearchableItemSelect } from './SearchableItemSelect';

async function compressImageFileForOcr(file: File): Promise<{ dataUrl: string; mimeType: string }> {
  const rawDataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : '');
    reader.onerror = () => reject(new Error('Gagal membaca file gambar'));
    reader.readAsDataURL(file);
  });
  if (!rawDataUrl) throw new Error('File gambar kosong');

  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('Gagal memuat gambar'));
      el.src = rawDataUrl;
    });
    const maxDim = 1600;
    const scale = Math.min(1, maxDim / Math.max(img.width || 1, img.height || 1));
    if (scale === 1 && rawDataUrl.length <= 2_500_000) {
      return { dataUrl: rawDataUrl, mimeType: file.type || 'image/jpeg' };
    }
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(img.width * scale));
    canvas.height = Math.max(1, Math.round(img.height * scale));
    const ctx = canvas.getContext('2d');
    if (!ctx) return { dataUrl: rawDataUrl, mimeType: file.type || 'image/jpeg' };
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
    const compressed = canvas.toDataURL('image/jpeg', 0.84);
    return { dataUrl: compressed, mimeType: 'image/jpeg' };
  } catch {
    return { dataUrl: rawDataUrl, mimeType: file.type || 'image/jpeg' };
  }
}

export type OcrTargetMode = 'MASUK' | 'KELUAR' | 'PREP';
type InputSourceTab = 'IMAGE' | 'TEXT';

interface OcrScanPanelProps {
  items: MasterItem[];
  prepUnits: string[];
  token: string;
  initialMode?: OcrTargetMode;
  onWarehouseUpdated: (warehouse: WarehouseState) => void;
  onAddMasterItem: (payload: {
    kategori: string;
    namaBarang: string;
    isiPerSat: number;
    satHitung: string;
    stokAwal: number;
    minStok: number;
    keterangan: string;
  }) => Promise<MasterItem>;
  onConfirmStock: (
    direction: 'MASUK' | 'KELUAR',
    entries: Array<{
      itemId: string;
      fullPacks: number;
      partialPackCount: number;
      partialContent: number;
      keterangan: string;
      viaOcr: boolean;
      isPackMismatch?: boolean;
    }>
  ) => Promise<void>;
  onConfirmPrep: (
    entries: Array<{
      itemId: string;
      prepSatuan: string;
      gramasiTersedia: number;
      gramasiBelumTersedia: number;
      keterangan: string;
      viaOcr: boolean;
    }>
  ) => Promise<void>;
  onNotify: (msg: string, type?: 'success' | 'error') => void;
}

export const OcrScanPanel: React.FC<OcrScanPanelProps> = ({
  items,
  prepUnits,
  token,
  initialMode = 'MASUK',
  onWarehouseUpdated,
  onAddMasterItem,
  onConfirmStock,
  onConfirmPrep,
  onNotify,
}) => {
  const [targetMode, setTargetMode] = useState<OcrTargetMode>(initialMode);
  const [sourceTab, setSourceTab] = useState<InputSourceTab>('IMAGE');
  const [autoSync, setAutoSync] = useState<boolean>(true);

  const [previewUrl, setPreviewUrl] = useState<string>('');
  const [mimeType, setMimeType] = useState<string>('image/jpeg');
  const [pastedText, setPastedText] = useState<string>('');

  const [scanning, setScanning] = useState(false);
  const [rawText, setRawText] = useState('');
  const [autoSyncedItems, setAutoSyncedItems] = useState<OcrMatchedItem[]>([]);
  const [reviewItems, setReviewItems] = useState<OcrMatchedItem[]>([]);
  const [submitting, setSubmitting] = useState(false);
  const [creatingIdx, setCreatingIdx] = useState<number | null>(null);

  const [cameraOpen, setCameraOpen] = useState(false);
  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);

  const fileUploadRef = useRef<HTMLInputElement>(null);
  const mobileCameraRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    setTargetMode(initialMode);
  }, [initialMode]);

  useEffect(() => {
    return () => {
      stopWebcam();
    };
  }, []);

  function stopWebcam() {
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    }
    setCameraOpen(false);
  }

  async function startWebcam() {
    if (typeof navigator === 'undefined' || !navigator.mediaDevices?.getUserMedia) {
      onNotify(
        'Webcam langsung tidak didukung di perangkat/APK ini. Gunakan "Upload Foto Nota" atau "Ambil Foto (Kamera HP)".',
        'error'
      );
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: 'environment' },
        audio: false,
      });
      streamRef.current = stream;
      setCameraOpen(true);
      requestAnimationFrame(() => {
        if (videoRef.current) {
          videoRef.current.srcObject = stream;
          videoRef.current.play().catch(() => {});
        }
      });
    } catch {
      onNotify(
        'Kamera tidak dapat diakses. Gunakan tombol Upload Foto atau Kamera HP.',
        'error'
      );
    }
  }

  function captureWebcamFrame() {
    const video = videoRef.current;
    if (!video) return;
    const canvas = document.createElement('canvas');
    canvas.width = video.videoWidth || 1280;
    canvas.height = video.videoHeight || 720;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    ctx.drawImage(video, 0, 0, canvas.width, canvas.height);
    const dataUrl = canvas.toDataURL('image/jpeg', 0.85);
    setPreviewUrl(dataUrl);
    setMimeType('image/jpeg');
    stopWebcam();
    runSmartScan({ imageBase64: dataUrl, imgMime: 'image/jpeg' });
  }

  async function handleFileChange(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const { dataUrl, mimeType: resolvedMime } = await compressImageFileForOcr(file);
      setPreviewUrl(dataUrl);
      setMimeType(resolvedMime);
      await runSmartScan({ imageBase64: dataUrl, imgMime: resolvedMime });
    } catch {
      onNotify('Gagal membaca file gambar dari perangkat.', 'error');
    }
  }

  async function runSmartScan(opts: { imageBase64?: string; imgMime?: string; textInput?: string }) {
    setScanning(true);
    setRawText('');
    setAutoSyncedItems([]);
    setReviewItems([]);
    try {
      const res = await apiFetch<{
        error?: string;
        warehouse?: WarehouseState;
        rawText?: string;
        matchedItems?: OcrMatchedItem[];
      }>('/api/ocr/scan', {
        method: 'POST',
        token,
        body: {
          imageBase64: opts.imageBase64 || undefined,
          mimeType: opts.imgMime || 'image/jpeg',
          textInput: opts.textInput || undefined,
          targetMode,
          autoSync,
        },
      });
      if (!res.ok) {
        onNotify(res.data.error || 'Gagal memindai nota atau teks.', 'error');
        return;
      }

      if (res.data.warehouse) {
        onWarehouseUpdated(res.data.warehouse);
      }

      setRawText(res.data.rawText || opts.textInput || '');
      const allItems: OcrMatchedItem[] = res.data.matchedItems || [];
      const synced = allItems.filter((i) => i.autoSynced);
      const pending = allItems.filter((i) => !i.autoSynced);

      setAutoSyncedItems(synced);
      setReviewItems(pending);

      if (allItems.length === 0) {
        onNotify(
          'Teks terbaca tetapi belum ada baris barang terdeteksi. Tambah baris manual atau perjelas format teks.',
          'error'
        );
      } else if (synced.length > 0 && pending.length > 0) {
        onNotify(
          `${synced.length} item otomatis sinkron ke Master Stok! ${pending.length} item berbeda (<70%) perlu cek/ubah nama.`,
          'success'
        );
      } else if (synced.length > 0) {
        onNotify(
          `Berhasil! ${synced.length} item langsung tersinkron otomatis ke Master Stok.`,
          'success'
        );
      } else {
        onNotify(
          `${pending.length} item terdeteksi & menunggu konfirmasi / penyesuaian nama.`,
          'success'
        );
      }
    } catch {
      onNotify('Terjadi kesalahan jaringan saat memproses OCR/teks.', 'error');
    } finally {
      setScanning(false);
    }
  }

  function updateReviewRow(idx: number, patch: Partial<OcrMatchedItem>) {
    setReviewItems((prev) =>
      prev.map((row, i) => {
        if (i !== idx) return row;
        const next = { ...row, ...patch };
        if (patch.masterItemId) {
          const master = items.find((m) => m.id === patch.masterItemId);
          if (master) {
            next.namaBarang = master.namaBarang;
            if ((row.rawPackCount || 0) > 0 || (row.rawTotalContent || 0) > 0) {
              const norm = normalizeQuantityForMasterItem({
                item: master,
                packCount: row.rawPackCount,
                totalContent: row.rawTotalContent,
                inputUnit: row.rawUnit,
              });
              next.fullPacks = norm.fullPacks;
              next.partialPackCount = norm.partialPackCount;
              next.partialContent = norm.partialContent;
              next.isPackMismatch = norm.isPackMismatch;
              if (norm.autoNote) {
                next.keterangan = norm.autoNote;
              }
            }
          }
        }
        return next;
      })
    );
  }

  function recheckSimilarity(idx: number) {
    const row = reviewItems[idx];
    if (!row) return;
    const query = (row.rawItemName || row.detectedText || '').trim();
    if (!query) return;
    const res = findBestMasterMatch(query, items);
    if (!res.bestItem) return;

    const norm = normalizeQuantityForMasterItem({
      item: res.bestItem,
      packCount: row.rawPackCount,
      totalContent: row.rawTotalContent,
      inputUnit: row.rawUnit,
    });

    updateReviewRow(idx, {
      masterItemId: res.bestItem.id,
      namaBarang: res.bestItem.namaBarang,
      similarity: res.similarity,
      confidence: res.similarity >= 85 ? 'high' : res.similarity >= 70 ? 'medium' : 'low',
      fullPacks: norm.fullPacks || row.fullPacks,
      partialPackCount: norm.partialPackCount,
      partialContent: norm.partialContent,
      isPackMismatch: norm.isPackMismatch,
      suggestedAlternatives: res.topAlternatives,
      keterangan:
        res.similarity >= 70
          ? norm.autoNote || `Nama diubah & cocok ${res.similarity}% ke ${res.bestItem.namaBarang}`
          : `Kemiripan ${res.similarity}% (terdekat: ${res.bestItem.namaBarang}). Pilih manual atau tambah item baru.`,
    });
  }

  async function handleAddNewMasterFromReview(idx: number) {
    const row = reviewItems[idx];
    if (!row) return;
    const newName = (row.rawItemName || row.detectedText || '').trim();
    if (!newName) {
      onNotify('Isi nama barang terlebih dahulu sebelum menambah ke Master Stok.', 'error');
      return;
    }
    const existing = findDuplicateMasterItem(items, newName);
    if (existing) {
      onNotify(
        `Item "${existing.namaBarang}" sudah ada di Master Stok (Baris #${existing.no}). Tidak bisa menambahkan item dengan nama yang sama.`,
        'error'
      );
      updateReviewRow(idx, {
        masterItemId: existing.id,
        namaBarang: existing.namaBarang,
        similarity: 100,
        confidence: 'high',
        matchStatus: 'matched',
        keterangan: `Sudah ada di Master Stok (#${existing.no} ${existing.namaBarang})`,
      });
      return;
    }
    setCreatingIdx(idx);
    try {
      const created = await onAddMasterItem({
        kategori: 'Item Baru / Tambahan',
        namaBarang: newName,
        isiPerSat: 1,
        satHitung: row.rawUnit || 'pack',
        stokAwal: 0,
        minStok: 5,
        keterangan: 'Ditambahkan dari Scan Nota / Teks',
      });
      updateReviewRow(idx, {
        masterItemId: created.id,
        namaBarang: created.namaBarang,
        similarity: 100,
        confidence: 'high',
        matchStatus: 'matched',
        keterangan: `Item baru #${created.no} (${created.namaBarang}) dibuat · siap sinkron`,
      });
    } finally {
      setCreatingIdx(null);
    }
  }

  function addBlankRow() {
    const first = items[0];
    if (!first) return;
    setReviewItems((prev) => [
      ...prev,
      {
        masterItemId: first.id,
        namaBarang: first.namaBarang,
        detectedText: 'Input manual',
        rawItemName: first.namaBarang,
        confidence: 'medium',
        similarity: 100,
        matchStatus: 'matched',
        autoSynced: false,
        fullPacks: 1,
        partialPackCount: 0,
        partialContent: 0,
        prepAmount: 1,
        prepUnit: first.satHitung || 'pack',
        keterangan: 'Ditambahkan manual',
      },
    ]);
  }

  async function handleConfirmReviewRows() {
    if (reviewItems.length === 0) return;
    setSubmitting(true);
    try {
      if (targetMode === 'PREP') {
        await onConfirmPrep(
          reviewItems.map((m) => ({
            itemId: m.masterItemId,
            prepSatuan: m.prepUnit || 'pack',
            gramasiTersedia: Number(m.prepAmount) || Number(m.fullPacks) || 1,
            gramasiBelumTersedia: 0,
            keterangan: m.keterangan || `Scan OCR (${m.detectedText})`,
            viaOcr: true,
          }))
        );
      } else {
        await onConfirmStock(
          targetMode,
          reviewItems.map((m) => ({
            itemId: m.masterItemId,
            fullPacks: Number(m.fullPacks) || 0,
            partialPackCount: Number(m.partialPackCount) || 0,
            partialContent: Number(m.partialContent) || 0,
            keterangan: m.keterangan || `Scan OCR (${m.detectedText})`,
            viaOcr: true,
            isPackMismatch: Boolean(m.isPackMismatch),
          }))
        );
      }
      setReviewItems([]);
    } finally {
      setSubmitting(false);
    }
  }

  const combinedOcrRows = [...autoSyncedItems, ...reviewItems];
  const hasResults = Boolean(
    previewUrl || scanning || rawText || autoSyncedItems.length > 0 || reviewItems.length > 0
  );

  function buildOcrExportRows() {
    return combinedOcrRows.map((row, i) => [
      i + 1,
      row.namaBarang,
      row.rawItemName || row.detectedText,
      row.autoSynced ? 'Tersinkron' : 'Review',
      targetMode === 'PREP'
        ? `${formatQty(row.prepAmount)} ${row.prepUnit}`
        : `${formatQty(row.fullPacks)} utuh / ${formatQty(row.partialPackCount)} eceran (${formatQty(
            row.partialContent
          )})`,
      row.keterangan || '-',
    ]);
  }

  async function handleExportOcrWord() {
    if (combinedOcrRows.length === 0) return;
    try {
      await exportGenericTableToWord({
        title: `HASIL SCAN FOTO / SALIN TEKS (${targetMode})`,
        subtitle: `Diekspor: ${new Date().toLocaleString('id-ID')} · ${combinedOcrRows.length} item`,
        headers: ['NO', 'MASTER STOK', 'TERBACA', 'STATUS', 'JUMLAH', 'KETERANGAN'],
        colAligns: ['center', 'left', 'left', 'center', 'right', 'left'],
        rows: buildOcrExportRows(),
        filePrefix: `HASIL_SCAN_OCR_${targetMode}`,
      });
      onNotify('Hasil Scan OCR berhasil disimpan (MS Word .docx).', 'success');
    } catch {
      onNotify('Gagal menyimpan hasil scan OCR (MS Word .docx).', 'error');
    }
  }

  async function handleExportOcrExcel(fmt: 'xlsx' | 'xls') {
    if (combinedOcrRows.length === 0) return;
    try {
      await exportGenericTableToExcel({
        title: `HASIL SCAN FOTO / SALIN TEKS (${targetMode})`,
        subtitle: `Diekspor: ${new Date().toLocaleString('id-ID')} · ${combinedOcrRows.length} item`,
        sheetName: 'HASIL SCAN OCR',
        headers: ['NO', 'MASTER STOK', 'TERBACA', 'STATUS', 'JUMLAH', 'KETERANGAN'],
        rows: buildOcrExportRows(),
        filePrefix: `HASIL_SCAN_OCR_${targetMode}`,
        format: fmt,
        colWidths: [6, 26, 26, 14, 24, 34],
      });
      onNotify(`Hasil Scan OCR berhasil disimpan (${fmt.toUpperCase()}).`, 'success');
    } catch {
      onNotify(`Gagal menyimpan hasil scan OCR (${fmt.toUpperCase()}).`, 'error');
    }
  }

  const buildOcrWpsBinary = useCallback(
    (fmt: 'xls' | 'xlsx') =>
      buildGenericTableExcelBuffer({
        title: `HASIL SCAN FOTO / SALIN TEKS (${targetMode})`,
        subtitle: `Diekspor: ${new Date().toLocaleString('id-ID')} · ${combinedOcrRows.length} item`,
        sheetName: 'HASIL SCAN OCR',
        headers: ['NO', 'MASTER STOK', 'TERBACA', 'STATUS', 'JUMLAH', 'KETERANGAN'],
        rows: [...autoSyncedItems, ...reviewItems].map((row, i) => [
          i + 1,
          row.namaBarang,
          row.rawItemName || row.detectedText,
          row.autoSynced ? 'Tersinkron' : 'Review',
          targetMode === 'PREP'
            ? `${formatQty(row.prepAmount)} ${row.prepUnit}`
            : `${formatQty(row.fullPacks)} utuh / ${formatQty(row.partialPackCount)} eceran (${formatQty(
                row.partialContent
              )})`,
          row.keterangan || '-',
        ]),
        format: fmt,
        colWidths: [6, 26, 26, 14, 24, 34],
      }),
    [autoSyncedItems, reviewItems, targetMode, combinedOcrRows.length]
  );

  const wpsSync = useWpsDirectSync({
    docKey: 'ocr',
    buildBinary: buildOcrWpsBinary,
    token,
    onNotify,
  });

  async function handleExportOcrImage(fmt: 'png' | 'jpg') {
    if (combinedOcrRows.length === 0) return;
    try {
      await exportReportAsImage({
        title: `HASIL SCAN FOTO / SALIN TEKS (${targetMode})`,
        subtitle: `Diekspor: ${new Date().toLocaleString('id-ID')} · ${combinedOcrRows.length} item`,
        headers: ['NO', 'MASTER STOK', 'TERBACA', 'STATUS', 'JUMLAH', 'KETERANGAN'],
        colAligns: ['center', 'left', 'left', 'center', 'right', 'left'],
        rows: buildOcrExportRows().map((cells) => ({ cells: cells.map(String) })),
        fileNameBase: `HASIL_SCAN_OCR_${targetMode}`,
        format: fmt,
      });
      onNotify(`Gambar Hasil Scan OCR (${fmt.toUpperCase()}) siap dikirim ke WA.`, 'success');
    } catch {
      onNotify(`Gagal membuat gambar OCR (${fmt.toUpperCase()}).`, 'error');
    }
  }

  function handleSendOcrWhatsApp() {
    if (combinedOcrRows.length === 0) return;
    const linesText = buildOcrExportRows()
      .map((r) => `${r[0]}. *${r[1]}* — ${r[4]} (${r[3]}: ${r[5]})`)
      .join('\n');
    const msg = `*HASIL SCAN OCR (${targetMode})*\nTanggal: ${new Date().toLocaleString('id-ID')}\n\n${linesText}`;
    void openWhatsAppSafely(msg, (notice, tone) =>
      onNotify(notice, tone === 'error' ? 'error' : 'success')
    );
  }

  return (
    <div className="max-w-6xl mx-auto space-y-6">
      <div className="p-5 sm:p-6 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-5">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-start gap-3.5">
            <div className="w-10 h-10 rounded-lg bg-[#1B365D] text-white flex items-center justify-center shrink-0">
              <ScanText className="w-5 h-5" />
            </div>
            <div>
              <h1 className="font-display text-lg sm:text-xl font-bold text-slate-900 dark:text-white">
                Auto-Sync Foto Nota &amp; Salinan Teks (AI OCR)
              </h1>
              <p className="text-sm text-slate-500 dark:text-slate-400">
                Ambil dari foto/kamera atau tempel salinan teks. Nama ≥70% cocok langsung sinkron ke
                Master Stok (termasuk konversi porsian &amp; deteksi selisih pack); nama berbeda
                ditandai untuk ubah nama.
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1 p-1 rounded-lg bg-slate-100 dark:bg-slate-800 shrink-0">
            {(
              [
                ['MASUK', '+ Barang Masuk'],
                ['KELUAR', '- Barang Keluar'],
                ['PREP', 'Form Prep Dapur'],
              ] as const
            ).map(([m, label]) => (
              <button
                key={m}
                type="button"
                onClick={() => setTargetMode(m)}
                className={`px-3 py-2 rounded-md text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  targetMode === m
                    ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-sm'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>

        {/* Source Selector + Auto Sync Toggle */}
        <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100 dark:border-slate-800">
          <div className="flex items-center gap-1 p-1 rounded-lg bg-slate-100 dark:bg-slate-800">
            <button
              type="button"
              onClick={() => setSourceTab('IMAGE')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                sourceTab === 'IMAGE'
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              <Camera className="w-3.5 h-3.5" />
              <span>Foto / Kamera Nota</span>
            </button>
            <button
              type="button"
              onClick={() => setSourceTab('TEXT')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                sourceTab === 'TEXT'
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400'
              }`}
            >
              <ClipboardPaste className="w-3.5 h-3.5" />
              <span>Salinan Teks / WhatsApp</span>
            </button>
          </div>

          <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-700 dark:text-slate-200 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={autoSync}
              onChange={(e) => setAutoSync(e.target.checked)}
              className="w-4 h-4 rounded border-slate-300 text-emerald-600 focus:ring-emerald-500"
            />
            <Sparkles className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
            <span>Otomatis langsung sinkron ke Master Stok (Kemiripan ≥70%)</span>
          </label>
        </div>

        <div className="pt-2 border-t border-slate-100 dark:border-slate-800">
          <ExportToolbar
            label="Save PC & Hasil Scan:"
            disabled={combinedOcrRows.length === 0}
            wpsLinkedName={wpsSync.wpsLinkedName}
            wpsAutoSync={wpsSync.wpsAutoSync}
            wpsBusy={wpsSync.wpsBusy}
            inIframe={wpsSync.inIframe}
            canShareApk={wpsSync.canShareApk}
            onSaveSameWps={() => wpsSync.handleSaveSameWps(false)}
            onChangeWpsFile={() => wpsSync.handleSaveSameWps(true)}
            onToggleWpsAutoSync={wpsSync.handleToggleWpsAutoSync}
            onShareWpsApk={wpsSync.handleShareWpsApk}
            onExportDocx={handleExportOcrWord}
            onExportXlsx={() => handleExportOcrExcel('xlsx')}
            onExportXls={() => handleExportOcrExcel('xls')}
            onExportPng={() => handleExportOcrImage('png')}
            onExportJpg={() => handleExportOcrImage('jpg')}
            onSendWhatsApp={handleSendOcrWhatsApp}
          />
        </div>

        {/* Input Mode 1: Photo / Camera */}
        {sourceTab === 'IMAGE' && (
          <div className="flex flex-wrap items-center gap-3">
            <input
              id="ocr-file-input"
              ref={fileUploadRef}
              type="file"
              disabled={scanning}
              accept="image/*"
              onChange={handleFileChange}
              className="sr-only"
            />
            <label
              htmlFor="ocr-file-input"
              className={`inline-flex items-center gap-2 px-4 py-2.5 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 dark:hover:bg-sky-500 text-white text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                scanning ? 'opacity-50 pointer-events-none' : ''
              }`}
            >
              <Upload className="w-4 h-4" />
              <span>Upload Foto Nota / Catatan</span>
            </label>

            <input
              id="ocr-camera-input"
              ref={mobileCameraRef}
              type="file"
              disabled={scanning}
              accept="image/*"
              capture="environment"
              onChange={handleFileChange}
              className="sr-only"
            />
            <label
              htmlFor="ocr-camera-input"
              className={`inline-flex items-center gap-2 px-4 py-2.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                scanning ? 'opacity-50 pointer-events-none' : ''
              }`}
            >
              <Camera className="w-4 h-4" />
              <span>Ambil Foto (Kamera HP)</span>
            </label>

            <button
              type="button"
              disabled={scanning}
              onClick={cameraOpen ? stopWebcam : startWebcam}
              className="inline-flex items-center gap-2 px-4 py-2.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-xs sm:text-sm font-semibold transition-colors disabled:opacity-50 whitespace-nowrap cursor-pointer"
            >
              <Video className="w-4 h-4" />
              <span>{cameraOpen ? 'Tutup Webcam' : 'Kamera Langsung (Laptop)'}</span>
            </button>

            {previewUrl && !scanning && (
              <button
                type="button"
                onClick={() => runSmartScan({ imageBase64: previewUrl, imgMime: mimeType })}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-lg border border-sky-300 dark:border-sky-700 text-sky-700 dark:text-sky-300 text-xs sm:text-sm font-semibold hover:bg-sky-50 dark:hover:bg-sky-950/40 whitespace-nowrap cursor-pointer"
              >
                <ScanText className="w-4 h-4" />
                <span>Scan Ulang Gambar</span>
              </button>
            )}
          </div>
        )}

        {/* Input Mode 2: Pasted Text / WhatsApp */}
        {sourceTab === 'TEXT' && (
          <div className="space-y-3">
            <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300">
              Tempel Daftar Barang Masuk / Nota WhatsApp (satu barang per baris):
            </label>
            <textarea
              rows={5}
              value={pastedText}
              onChange={(e) => setPastedText(e.target.value)}
              placeholder={`Contoh salinan teks:\nsoy cold 20 porsi\nayam kampung 5 pack 48 porsi\nkwetiaw brs 10 kg\nsambal spesial baru 3 botol`}
              className="w-full p-3 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-sm text-slate-900 dark:text-slate-100 font-mono-num outline-none focus:ring-2 focus:ring-[#1B365D]"
            />
            <div className="flex flex-wrap items-center justify-between gap-3">
              <span className="text-xs text-slate-500 dark:text-slate-400">
                Otomatis konversi porsian ke pack, memisahkan pack kurang isi, dan langsung sinkron
                bila nama ≥70% mirip.
              </span>
              <button
                type="button"
                disabled={scanning || !pastedText.trim()}
                onClick={() => runSmartScan({ textInput: pastedText })}
                className="inline-flex items-center gap-2 px-5 py-2.5 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 dark:hover:bg-sky-500 text-white text-xs sm:text-sm font-semibold transition-colors disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                {scanning ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Sparkles className="w-4 h-4" />
                )}
                <span>
                  {autoSync
                    ? 'Baca Teks & Langsung Sinkron Otomatis'
                    : 'Baca & Tampilkan Preview'}
                </span>
              </button>
            </div>
          </div>
        )}

        {cameraOpen && (
          <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-950 space-y-3">
            <video
              ref={videoRef}
              autoPlay
              playsInline
              muted
              className="w-full max-h-96 object-contain rounded-lg mx-auto bg-black"
            />
            <div className="flex justify-center gap-3">
              <button
                type="button"
                onClick={captureWebcamFrame}
                className="inline-flex items-center gap-2 px-5 py-2.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-semibold cursor-pointer"
              >
                <Camera className="w-4 h-4" />
                <span>Jepret &amp; Jalankan OCR</span>
              </button>
              <button
                type="button"
                onClick={stopWebcam}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-lg bg-slate-800 text-slate-200 text-sm font-semibold cursor-pointer"
              >
                <X className="w-4 h-4" />
                <span>Batal</span>
              </button>
            </div>
          </div>
        )}
      </div>

      {hasResults && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
          {/* Left Preview / Raw Text */}
          <div className="lg:col-span-4 p-4 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-4">
            <div className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <FileImage className="w-4 h-4 text-slate-500" />
              <span>Sumber Data Terbaca</span>
            </div>
            {previewUrl && (
              <img
                src={previewUrl}
                alt="Pratinjau foto nota atau catatan dapur"
                referrerPolicy="no-referrer"
                className="w-full max-h-72 object-contain rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950"
              />
            )}

            {scanning ? (
              <div className="py-6 flex flex-col items-center justify-center gap-2 text-sm text-slate-600 dark:text-slate-300">
                <Loader2 className="w-6 h-6 animate-spin text-[#1B365D] dark:text-sky-400" />
                <span>Membaca teks, hitung porsi/pack &amp; sinkronisasi Master Stok...</span>
              </div>
            ) : (
              rawText && (
                <div className="space-y-1.5">
                  <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
                    Teks Asli Terbaca:
                  </div>
                  <pre className="p-3 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-xs font-mono-num text-slate-700 dark:text-slate-300 whitespace-pre-wrap max-h-64 overflow-y-auto sheet-scroll">
                    {rawText}
                  </pre>
                </div>
              )
            )}
          </div>

          {/* Right Results: Auto-Synced + Needs Review */}
          <div className="lg:col-span-8 space-y-5">
            {/* 1. Already Auto-Synced Section */}
            {autoSyncedItems.length > 0 && (
              <div className="p-4 sm:p-5 rounded-xl border border-emerald-200 dark:border-emerald-800 bg-emerald-50/50 dark:bg-emerald-950/20 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <CheckCircle2 className="w-5 h-5 text-emerald-600 dark:text-emerald-400" />
                    <div>
                      <h2 className="font-display text-sm sm:text-base font-bold text-emerald-950 dark:text-emerald-100">
                        Langsung Tersinkron ke Master Stok ({autoSyncedItems.length} Item · ≥70%
                        Cocok)
                      </h2>
                      <p className="text-xs text-emerald-800 dark:text-emerald-300">
                        Stok Master dan Riwayat Aktivitas sudah diperbarui otomatis secara real-time.
                      </p>
                    </div>
                  </div>
                </div>

                <div className="overflow-x-auto bg-white dark:bg-slate-900 rounded-lg border border-emerald-200 dark:border-emerald-800">
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-emerald-700 text-white">
                        <th className="px-2.5 py-2 text-left">Master Stok</th>
                        <th className="px-2.5 py-2 text-center">Cocok</th>
                        <th className="px-2.5 py-2 text-right">Pack Utuh</th>
                        <th className="px-2.5 py-2 text-right">Pack Kurang</th>
                        <th className="px-2.5 py-2 text-right">Isi Eceran</th>
                        <th className="px-2.5 py-2 text-left">Keterangan Otomatis</th>
                      </tr>
                    </thead>
                    <tbody>
                      {autoSyncedItems.map((row, i) => (
                        <tr
                          key={i}
                          className={`border-b border-slate-100 dark:border-slate-800 ${
                            row.isPackMismatch ? 'bg-amber-50/70 dark:bg-amber-950/20' : ''
                          }`}
                        >
                          <td className="px-2.5 py-2 font-semibold text-slate-900 dark:text-white">
                            <div>{row.namaBarang}</div>
                            <div className="text-[11px] font-normal text-slate-500">
                              Terbaca: &ldquo;{row.rawItemName || row.detectedText}&rdquo;
                            </div>
                          </td>
                          <td className="px-2.5 py-2 text-center font-mono-num">
                            <span className="inline-block px-1.5 py-0.5 rounded bg-emerald-100 dark:bg-emerald-900/60 text-emerald-800 dark:text-emerald-200 font-bold">
                              {row.similarity ?? 100}%
                            </span>
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num font-bold">
                            {formatQty(row.fullPacks)}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {formatQty(row.partialPackCount)}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {formatQty(row.partialContent)}
                          </td>
                          <td className="px-2.5 py-2 text-slate-700 dark:text-slate-300">
                            {row.isPackMismatch && (
                              <span className="inline-flex items-center gap-1 text-[11px] font-bold text-amber-700 dark:text-amber-300 mr-1.5">
                                <AlertTriangle className="w-3 h-3" />
                                Selisih Isi:
                              </span>
                            )}
                            <span>{row.keterangan}</span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* 2. Needs Review / Rename (<70% similarity) or Manual Preview */}
            <div className="p-4 sm:p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h2 className="font-display text-base font-bold text-slate-900 dark:text-white flex items-center gap-2">
                    {reviewItems.some((r) => r.matchStatus === 'needs_review') && (
                      <AlertTriangle className="w-4 h-4 text-amber-600" />
                    )}
                    <span>
                      {reviewItems.some((r) => r.matchStatus === 'needs_review')
                        ? `Nama Berbeda / Perlu Ubah Nama (${reviewItems.length} Baris)`
                        : `Daftar Review / Input Tambahan (${reviewItems.length} Baris)`}
                    </span>
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    Item dengan kemiripan &lt;70% tidak masuk otomatis. Ubah nama lalu cek ulang,
                    pilih barang Master Stok, atau tambah sebagai item baru (#{items.length + 1}+).
                  </p>
                </div>
                <button
                  type="button"
                  onClick={addBlankRow}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>Tambah Baris</span>
                </button>
              </div>

              {reviewItems.length === 0 && !scanning ? (
                <div className="py-8 text-center text-sm text-slate-500 dark:text-slate-400 border border-dashed border-slate-300 dark:border-slate-700 rounded-lg">
                  {autoSyncedItems.length > 0
                    ? 'Semua item yang terbaca sudah otomatis tersinkron ke Master Stok.'
                    : 'Belum ada baris review. Klik "Tambah Baris" jika perlu mencatat item manual.'}
                </div>
              ) : (
                <div className="space-y-3">
                  {reviewItems.map((row, idx) => {
                    const isMismatchName = row.matchStatus === 'needs_review';
                    const existingDuplicateMaster = findDuplicateMasterItem(
                      items,
                      row.rawItemName ?? row.detectedText ?? ''
                    );
                    return (
                      <div
                        key={idx}
                        className={`p-3.5 rounded-xl border space-y-3 ${
                          isMismatchName
                            ? 'border-amber-300 dark:border-amber-700 bg-amber-50/50 dark:bg-amber-950/20'
                            : 'border-slate-200 dark:border-slate-700 bg-slate-50/60 dark:bg-slate-950/50'
                        }`}
                      >
                        <div className="flex flex-wrap items-start justify-between gap-2">
                          <div className="space-y-1 flex-1 min-w-[220px]">
                            <div className="flex flex-wrap items-center gap-2 text-xs">
                              <span className="font-semibold text-slate-700 dark:text-slate-200">
                                Terbaca: &ldquo;{row.detectedText}&rdquo;
                              </span>
                              <span
                                className={`px-1.5 py-0.5 rounded font-mono-num font-bold ${
                                  (row.similarity ?? 0) >= 70
                                    ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-900/60 dark:text-emerald-200'
                                    : 'bg-amber-200/80 text-amber-950 dark:bg-amber-900/70 dark:text-amber-100'
                                }`}
                              >
                                Kemiripan {row.similarity ?? 0}%
                              </span>
                            </div>
                            <div className="text-xs text-amber-900 dark:text-amber-200">
                              {row.keterangan}
                            </div>
                          </div>

                          <button
                            type="button"
                            onClick={() =>
                              setReviewItems((prev) => prev.filter((_, i) => i !== idx))
                            }
                            aria-label="Hapus baris review"
                            className="p-1.5 rounded text-slate-400 hover:text-rose-600 cursor-pointer"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        </div>

                        {/* Editable Raw Name + Re-check + Add New Master Item */}
                        <div className="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-end">
                          <div className="md:col-span-5">
                            <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                              Ubah Nama Barang (dari nota/teks)
                            </label>
                            <div className="flex gap-1.5">
                              <input
                                type="text"
                                value={row.rawItemName ?? row.detectedText}
                                onChange={(e) =>
                                  updateReviewRow(idx, { rawItemName: e.target.value })
                                }
                                placeholder="Ketik nama yang benar..."
                                className="flex-1 px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs"
                              />
                              <button
                                type="button"
                                onClick={() => recheckSimilarity(idx)}
                                title="Cek kecocokan ke Master Stok"
                                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-100 text-xs font-semibold cursor-pointer whitespace-nowrap"
                              >
                                <RefreshCw className="w-3.5 h-3.5" />
                                <span>Cocokkan</span>
                              </button>
                            </div>
                          </div>

                          <div className="md:col-span-5">
                            <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                              Pilih Item Master Stok Tujuan
                            </label>
                            <SearchableItemSelect
                              items={items}
                              selectedId={row.masterItemId}
                              onSelect={(item) => {
                                if (item) updateReviewRow(idx, { masterItemId: item.id });
                              }}
                              placeholder="Cari barang Master Stok..."
                            />
                          </div>

                          <div className="md:col-span-2">
                            <button
                              type="button"
                              disabled={creatingIdx === idx}
                              onClick={() => handleAddNewMasterFromReview(idx)}
                              className="w-full inline-flex items-center justify-center gap-1 px-2.5 py-2 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 text-white text-xs font-semibold whitespace-nowrap cursor-pointer disabled:opacity-50"
                            >
                              <Plus className="w-3.5 h-3.5" />
                              <span>{creatingIdx === idx ? 'Membuat...' : 'Item Baru'}</span>
                            </button>
                          </div>
                          {isMismatchName && existingDuplicateMaster && (
                            <div className="md:col-span-12 text-xs font-semibold text-amber-800 dark:text-amber-300">
                              Keterangan: Item &ldquo;{existingDuplicateMaster.namaBarang}&rdquo; sudah
                              ada di Master Stok (Baris #{existingDuplicateMaster.no}) — klik
                              &ldquo;Cocokkan&rdquo; atau pilih dari daftar Master Stok.
                            </div>
                          )}
                        </div>

                        {/* Quantities + Keterangan */}
                        <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                          {targetMode === 'PREP' ? (
                            <>
                              <div>
                                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                                  Qty Prep
                                </label>
                                <input
                                  type="number"
                                  step="any"
                                  min="0"
                                  value={row.prepAmount}
                                  onChange={(e) =>
                                    updateReviewRow(idx, {
                                      prepAmount: parseFloat(e.target.value) || 0,
                                    })
                                  }
                                  className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num text-xs"
                                />
                              </div>
                              <div>
                                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                                  Satuan
                                </label>
                                <select
                                  value={row.prepUnit}
                                  onChange={(e) =>
                                    updateReviewRow(idx, { prepUnit: e.target.value })
                                  }
                                  className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs"
                                >
                                  {prepUnits.map((u) => (
                                    <option key={u} value={u}>
                                      {u}
                                    </option>
                                  ))}
                                </select>
                              </div>
                            </>
                          ) : (
                            <>
                              <div>
                                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                                  Pack Utuh
                                </label>
                                <input
                                  type="number"
                                  step="any"
                                  min="0"
                                  value={row.fullPacks}
                                  onChange={(e) =>
                                    updateReviewRow(idx, {
                                      fullPacks: parseFloat(e.target.value) || 0,
                                    })
                                  }
                                  className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num text-xs"
                                />
                              </div>
                              <div>
                                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                                  Pack Kurang
                                </label>
                                <input
                                  type="number"
                                  step="any"
                                  min="0"
                                  value={row.partialPackCount}
                                  onChange={(e) =>
                                    updateReviewRow(idx, {
                                      partialPackCount: parseFloat(e.target.value) || 0,
                                    })
                                  }
                                  className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num text-xs"
                                />
                              </div>
                              <div>
                                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                                  Isi Eceran
                                </label>
                                <input
                                  type="number"
                                  step="any"
                                  min="0"
                                  value={row.partialContent}
                                  onChange={(e) =>
                                    updateReviewRow(idx, {
                                      partialContent: parseFloat(e.target.value) || 0,
                                    })
                                  }
                                  className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num text-xs"
                                />
                              </div>
                            </>
                          )}
                          <div className={targetMode === 'PREP' ? 'col-span-2' : ''}>
                            <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                              Keterangan
                            </label>
                            <input
                              type="text"
                              value={row.keterangan}
                              onChange={(e) =>
                                updateReviewRow(idx, { keterangan: e.target.value })
                              }
                              className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs"
                            />
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}

              {reviewItems.length > 0 && (
                <div className="flex justify-end pt-2">
                  <button
                    type="button"
                    disabled={submitting}
                    onClick={handleConfirmReviewRows}
                    className="inline-flex items-center gap-2 px-5 py-2.5 rounded-lg bg-emerald-700 hover:bg-emerald-800 dark:bg-emerald-600 dark:hover:bg-emerald-500 text-white text-sm font-semibold transition-colors disabled:opacity-50 cursor-pointer"
                  >
                    <CheckCircle2 className="w-4 h-4" />
                    <span>
                      {submitting
                        ? 'Menyimpan...'
                        : `Sinkronkan ${reviewItems.length} Item Review ke ${
                            targetMode === 'MASUK'
                              ? 'Barang Masuk'
                              : targetMode === 'KELUAR'
                              ? 'Barang Keluar'
                              : 'Form Prep Dapur'
                          }`}
                    </span>
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
