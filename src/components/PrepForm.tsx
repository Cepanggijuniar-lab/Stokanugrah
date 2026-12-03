import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Camera,
  Check,
  ChefHat,
  CheckCircle2,
  Copy,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import { useWpsDirectSync } from '../hooks/useWpsDirectSync';
import {
  ActivityLog,
  MasterItem,
  PrepSheetData,
  UserPrepWorkspaceDraft,
  computeSisaStok,
  computeTotalGramasi,
  formatQty,
  normalizeItemName,
  roundQty,
} from '../types/inventory';
import { buildPrepFormExcelBuffer, exportPrepFormToExcel } from '../utils/excelSync';
import { exportPrepFormAsImage } from '../utils/imageExport';
import { copyTextSafely, openWhatsAppSafely } from '../utils/mobileDownload';
import { exportPrepFormToWord } from '../utils/wordExport';
import { ExportToolbar } from './ExportToolbar';
import { SearchableItemSelect } from './SearchableItemSelect';

interface PrepDraftEntry {
  localId: string;
  item: MasterItem;
  prepSatuan: string;
  gramasiTersedia: number;
  gramasiBelumTersedia: number;
  packDeduction: number;
  keterangan: string;
}

interface PrepFormProps {
  items: MasterItem[];
  prepUnits: string[];
  prepHistory: ActivityLog[];
  userId: string;
  token?: string;
  initialDraft?: UserPrepWorkspaceDraft;
  onSavePrepDraft?: (draft: UserPrepWorkspaceDraft) => Promise<void>;
  onAddPrepUnit: (unit: string) => Promise<void>;
  onSubmitPrepBatch: (
    entries: Array<{
      itemId: string;
      prepSatuan: string;
      gramasiTersedia: number;
      gramasiBelumTersedia: number;
      packDeduction?: number;
      keterangan: string;
    }>
  ) => Promise<void>;
  onOpenOcr: () => void;
  onNotify: (msg: string, tone?: 'success' | 'error') => void;
}

function getTodayIndonesianDate(): string {
  return new Date().toLocaleDateString('id-ID', {
    day: '2-digit',
    month: 'long',
    year: 'numeric',
  });
}

export const PrepForm: React.FC<PrepFormProps> = ({
  items,
  prepUnits,
  prepHistory,
  userId,
  token,
  initialDraft,
  onSavePrepDraft,
  onAddPrepUnit,
  onSubmitPrepBatch,
  onOpenOcr,
  onNotify,
}) => {
  const [selectedItemId, setSelectedItemId] = useState('');
  const [prepSatuan, setPrepSatuan] = useState(prepUnits[0] || 'gram');
  const [gramasiTersediaInput, setGramasiTersediaInput] = useState('');
  const [gramasiBelumInput, setGramasiBelumInput] = useState('0');
  const [keterangan, setKeterangan] = useState('');

  // Paper-form header & summary fields matching attached image
  const [divisi, setDivisi] = useState(() => initialDraft?.divisi || 'Kitchen / Prep');
  const [tanggalForm, setTanggalForm] = useState(
    () => initialDraft?.tanggalForm || getTodayIndonesianDate()
  );
  const [namaMenu, setNamaMenu] = useState(() => initialDraft?.namaMenu || '');
  const [namaPetugas, setNamaPetugas] = useState(() => initialDraft?.namaPetugas || userId);
  const [totalHasilOverride, setTotalHasilOverride] = useState(
    () => initialDraft?.totalHasilOverride || ''
  );
  const [totalPackOverride, setTotalPackOverride] = useState(
    () => initialDraft?.totalPackOverride || ''
  );
  const [gramasiPerPackOverride, setGramasiPerPackOverride] = useState(
    () => initialDraft?.gramasiPerPackOverride || ''
  );
  const [noteForm, setNoteForm] = useState(() => initialDraft?.noteForm || '');
  const [copiedWa, setCopiedWa] = useState(false);

  const [showAddUnit, setShowAddUnit] = useState(false);
  const [newUnitName, setNewUnitName] = useState('');
  const [addingUnit, setAddingUnit] = useState(false);

  const [customPackOverride, setCustomPackOverride] = useState<string>('');
  const [prepQueue, setPrepQueue] = useState<PrepDraftEntry[]>([]);
  const [submitting, setSubmitting] = useState(false);
  const hydratedRef = useRef(false);

  useEffect(() => {
    if (hydratedRef.current || items.length === 0) return;
    if (initialDraft) {
      if (initialDraft.divisi !== undefined) setDivisi(initialDraft.divisi || 'Kitchen / Prep');
      if (initialDraft.tanggalForm) setTanggalForm(initialDraft.tanggalForm);
      if (initialDraft.namaMenu !== undefined) setNamaMenu(initialDraft.namaMenu);
      if (initialDraft.namaPetugas !== undefined) setNamaPetugas(initialDraft.namaPetugas || userId);
      if (initialDraft.totalHasilOverride !== undefined)
        setTotalHasilOverride(initialDraft.totalHasilOverride);
      if (initialDraft.totalPackOverride !== undefined)
        setTotalPackOverride(initialDraft.totalPackOverride);
      if (initialDraft.gramasiPerPackOverride !== undefined)
        setGramasiPerPackOverride(initialDraft.gramasiPerPackOverride);
      if (initialDraft.noteForm !== undefined) setNoteForm(initialDraft.noteForm);
      if (Array.isArray(initialDraft.queue) && initialDraft.queue.length > 0) {
        const mapped = initialDraft.queue
          .map((q) => {
            const matched = items.find((it) => it.id === q.itemId);
            if (!matched) return null;
            return {
              localId: q.localId || `${Date.now()}-${Math.random()}`,
              item: matched,
              prepSatuan: q.prepSatuan || 'gram',
              gramasiTersedia: Number(q.gramasiTersedia) || 0,
              gramasiBelumTersedia: Number(q.gramasiBelumTersedia) || 0,
              packDeduction: Number(q.packDeduction) || 0,
              keterangan: q.keterangan || '',
            };
          })
          .filter((x): x is PrepDraftEntry => Boolean(x));
        if (mapped.length > 0) setPrepQueue(mapped);
      }
    }
    hydratedRef.current = true;
  }, [initialDraft, items, userId]);

  useEffect(() => {
    if (!hydratedRef.current || !onSavePrepDraft) return;
    const timer = window.setTimeout(() => {
      onSavePrepDraft({
        divisi,
        tanggalForm,
        namaMenu,
        namaPetugas,
        totalHasilOverride,
        totalPackOverride,
        gramasiPerPackOverride,
        noteForm,
        queue: prepQueue.map((q) => ({
          localId: q.localId,
          itemId: q.item.id,
          prepSatuan: q.prepSatuan,
          gramasiTersedia: q.gramasiTersedia,
          gramasiBelumTersedia: q.gramasiBelumTersedia,
          packDeduction: q.packDeduction,
          keterangan: q.keterangan,
        })),
      });
    }, 550);
    return () => window.clearTimeout(timer);
  }, [
    divisi,
    tanggalForm,
    namaMenu,
    namaPetugas,
    totalHasilOverride,
    totalPackOverride,
    gramasiPerPackOverride,
    noteForm,
    prepQueue,
    onSavePrepDraft,
  ]);

  const selectedItem = useMemo(
    () => items.find((i) => i.id === selectedItemId) || null,
    [items, selectedItemId]
  );
  const isSelectedInPrepQueue = useMemo(
    () => Boolean(selectedItem && prepQueue.some((q) => q.item.id === selectedItem.id)),
    [selectedItem, prepQueue]
  );

  const gramasiTersedia = Math.max(0, parseFloat(gramasiTersediaInput) || 0);
  const gramasiBelumTersedia = Math.max(0, parseFloat(gramasiBelumInput) || 0);

  const autoPackDeduction = useMemo(() => {
    if (!selectedItem || gramasiTersedia <= 0) return 0;
    const u = prepSatuan.toLowerCase();
    const itemUnit = selectedItem.satHitung.toLowerCase();
    const isi = selectedItem.isiPerSat || 1;

    if (u === 'pack' || u === 'carton' || u === 'karton' || u === 'dus') {
      return roundQty(gramasiTersedia);
    }
    if (u === 'gram' && itemUnit === 'kg') {
      return roundQty((gramasiTersedia / 1000) / isi);
    }
    if (u === 'kg' && itemUnit === 'kg') {
      return roundQty(gramasiTersedia / isi);
    }
    if ((u === 'liter' || u === 'l') && itemUnit === 'l') {
      return roundQty(gramasiTersedia / isi);
    }
    if ((u === 'botol' || u === 'btl') && itemUnit === 'btl') {
      return roundQty(gramasiTersedia / isi);
    }
    return roundQty(gramasiTersedia / isi);
  }, [selectedItem, prepSatuan, gramasiTersedia]);

  const effectivePackDeduction =
    customPackOverride.trim() !== ''
      ? Math.max(0, parseFloat(customPackOverride) || 0)
      : autoPackDeduction;

  const projectedSisa = selectedItem
    ? roundQty(computeSisaStok(selectedItem) - effectivePackDeduction)
    : 0;

  async function handleSaveNewUnit() {
    const clean = newUnitName.trim();
    if (!clean) return;
    if (prepUnits.some((u) => normalizeItemName(u) === normalizeItemName(clean))) {
      onNotify(`Satuan "${clean}" sudah ada di daftar satuan prep.`, 'error');
      return;
    }
    setAddingUnit(true);
    try {
      await onAddPrepUnit(clean);
      setPrepSatuan(clean);
      setNewUnitName('');
      setShowAddUnit(false);
    } finally {
      setAddingUnit(false);
    }
  }

  function clearInputs() {
    setSelectedItemId('');
    setGramasiTersediaInput('');
    setGramasiBelumInput('0');
    setKeterangan('');
    setCustomPackOverride('');
  }

  function handleAddToBatch() {
    if (!selectedItem || gramasiTersedia <= 0) return;
    if (prepQueue.some((q) => q.item.id === selectedItem.id)) {
      onNotify(
        `Item "${selectedItem.namaBarang}" sudah ada di daftar Batch Prep. Tidak bisa ditambahkan dua kali.`,
        'error'
      );
      return;
    }
    setPrepQueue((prev) => [
      ...prev,
      {
        localId: `${Date.now()}-${Math.random()}`,
        item: selectedItem,
        prepSatuan,
        gramasiTersedia,
        gramasiBelumTersedia,
        packDeduction: effectivePackDeduction,
        keterangan: keterangan.trim(),
      },
    ]);
    clearInputs();
  }

  async function handleSubmit(e: React.FormEvent) {
    e.preventDefault();
    const toSubmit = [...prepQueue];
    if (selectedItem && gramasiTersedia > 0) {
      if (prepQueue.some((q) => q.item.id === selectedItem.id)) {
        onNotify(
          `Item "${selectedItem.namaBarang}" sudah ada di daftar Batch Prep. Hapus dari daftar atau ganti bahan sebelum menyimpan.`,
          'error'
        );
        return;
      }
      toSubmit.push({
        localId: 'current',
        item: selectedItem,
        prepSatuan,
        gramasiTersedia,
        gramasiBelumTersedia,
        packDeduction: effectivePackDeduction,
        keterangan: keterangan.trim(),
      });
    }
    if (toSubmit.length === 0) return;

    setSubmitting(true);
    try {
      await onSubmitPrepBatch(
        toSubmit.map((entry) => ({
          itemId: entry.item.id,
          prepSatuan: entry.prepSatuan,
          gramasiTersedia: entry.gramasiTersedia,
          gramasiBelumTersedia: entry.gramasiBelumTersedia,
          packDeduction: entry.packDeduction,
          keterangan: entry.keterangan,
        }))
      );
      setPrepQueue([]);
      clearInputs();
    } finally {
      setSubmitting(false);
    }
  }

  // Build rows for Prep Export (prioritizes current draft batch if any, otherwise recent Prep logs)
  const sourcePrepEntries = useMemo(() => {
    if (prepQueue.length > 0 || (selectedItem && gramasiTersedia > 0)) {
      const combined = [...prepQueue];
      if (selectedItem && gramasiTersedia > 0) {
        combined.push({
          localId: 'preview',
          item: selectedItem,
          prepSatuan,
          gramasiTersedia,
          gramasiBelumTersedia,
          packDeduction: effectivePackDeduction,
          keterangan: keterangan.trim(),
        });
      }
      return {
        isDraft: true,
        entries: combined.map((r) => ({
          namaBahan: r.item.namaBarang,
          qtyNum: r.gramasiTersedia,
          qty: formatQty(r.gramasiTersedia),
          unit: r.prepSatuan,
          packNum: r.packDeduction,
          belumTersedia: r.gramasiBelumTersedia,
          keterangan: r.keterangan,
        })),
      };
    }

    return {
      isDraft: false,
      entries: prepHistory.slice(0, 40).map((log) => ({
        namaBahan: log.namaBarang,
        qtyNum: log.gramasiTersedia ?? 0,
        qty: formatQty(log.gramasiTersedia ?? 0),
        unit: log.prepSatuan || log.satHitung || '-',
        packNum: log.totalPackDelta ?? 0,
        belumTersedia: log.gramasiBelumTersedia ?? 0,
        keterangan: log.keterangan,
      })),
    };
  }, [
    prepQueue,
    selectedItem,
    gramasiTersedia,
    prepSatuan,
    gramasiBelumTersedia,
    effectivePackDeduction,
    keterangan,
    prepHistory,
  ]);

  // Compute default summary numbers & build PrepSheetData matching the attached paper form
  const prepSheetData: PrepSheetData = useMemo(() => {
    const entries = sourcePrepEntries.entries;
    const totalQty = roundQty(entries.reduce((acc, e) => acc + e.qtyNum, 0));
    const totalPackNum = roundQty(entries.reduce((acc, e) => acc + e.packNum, 0));
    const uniqueUnits = Array.from(new Set(entries.map((e) => e.unit).filter(Boolean)));
    const primaryUnit = uniqueUnits.length === 1 ? uniqueUnits[0] : uniqueUnits[0] || 'gram';

    const autoTotalHasil =
      entries.length > 0 ? `${formatQty(totalQty)} ${primaryUnit}` : '';
    const autoTotalPack =
      entries.length > 0 ? `${formatQty(totalPackNum)} pack` : '';
    const autoGramPerPack =
      entries.length > 0 && totalPackNum > 0
        ? `${formatQty(roundQty(totalQty / totalPackNum))} ${primaryUnit}/pack`
        : '';

    const autoNotes = entries
      .filter((e) => e.belumTersedia > 0 || (e.keterangan && e.keterangan !== '-'))
      .slice(0, 3)
      .map((e) =>
        e.belumTersedia > 0
          ? `${e.namaBahan}: kurang ${formatQty(e.belumTersedia)} ${e.unit}`
          : `${e.namaBahan}: ${e.keterangan}`
      )
      .join(' · ');

    return {
      divisi: divisi.trim() || 'Kitchen / Prep',
      tanggal: tanggalForm.trim() || getTodayIndonesianDate(),
      namaMenu:
        namaMenu.trim() ||
        (selectedItem ? selectedItem.namaBarang : entries[0]?.namaBahan || '-'),
      nama: namaPetugas.trim() || userId,
      rows: entries.map((e) => ({
        namaBahan: e.namaBahan,
        qty: e.qty,
        unit: e.unit,
      })),
      totalHasilAkhir: totalHasilOverride.trim() || autoTotalHasil,
      totalPack: totalPackOverride.trim() || autoTotalPack,
      gramasiPerPack: gramasiPerPackOverride.trim() || autoGramPerPack,
      note: noteForm.trim() || autoNotes,
    };
  }, [
    sourcePrepEntries.entries,
    divisi,
    tanggalForm,
    namaMenu,
    selectedItem,
    namaPetugas,
    userId,
    totalHasilOverride,
    totalPackOverride,
    gramasiPerPackOverride,
    noteForm,
  ]);

  function buildPrepWhatsAppMessage(): string {
    const itemLines =
      prepSheetData.rows.length > 0
        ? prepSheetData.rows
            .map((r, i) => `${i + 1}. *${r.namaBahan}* — ${r.qty} ${r.unit}`)
            .join('\n')
        : '_Belum ada item bahan_';

    return [
      '*FORM PREPAREAN DAPUR*',
      `Divisi    : ${prepSheetData.divisi}`,
      `Tanggal   : ${prepSheetData.tanggal}`,
      `Nama Menu : ${prepSheetData.namaMenu}`,
      `Nama      : ${prepSheetData.nama}`,
      '',
      '*Daftar Bahan (No. | Nama Bahan | Qty | Unit):*',
      itemLines,
      '',
      `*Total hasil akhir (gramasi total)* : ${prepSheetData.totalHasilAkhir || '-'}`,
      `*Total pack* : ${prepSheetData.totalPack || '-'}`,
      `*Gramasi per pack* : ${prepSheetData.gramasiPerPack || '-'}`,
      `Note : ${prepSheetData.note || '-'}`,
    ].join('\n');
  }

  async function handleExportPrepWord() {
    try {
      await exportPrepFormToWord(prepSheetData);
      onNotify('Form Preparean Dapur berhasil disimpan (MS Word .docx).', 'success');
    } catch {
      onNotify('Gagal menyimpan Form Preparean (MS Word .docx).', 'error');
    }
  }

  async function handleExportPrepExcel(fmt: 'xlsx' | 'xls') {
    try {
      await exportPrepFormToExcel(prepSheetData, userId, fmt);
      onNotify(
        `Form Preparean Dapur berhasil disimpan (${fmt === 'xlsx' ? 'MS Excel .xlsx' : 'WPS/Excel .xls'}).`,
        'success'
      );
    } catch {
      onNotify(`Gagal menyimpan Form Preparean (${fmt.toUpperCase()}).`, 'error');
    }
  }

  const buildPrepWpsBinary = useCallback(
    (fmt: 'xls' | 'xlsx') => buildPrepFormExcelBuffer(prepSheetData, userId, fmt),
    [prepSheetData, userId]
  );

  const wpsSync = useWpsDirectSync({
    docKey: 'prep',
    buildBinary: buildPrepWpsBinary,
    token,
    onNotify,
  });

  useEffect(() => {
    if (!wpsSync.wpsAutoSync || prepSheetData.rows.length === 0) return;
    const timer = window.setTimeout(() => {
      wpsSync.triggerAutoSync();
    }, 900);
    return () => window.clearTimeout(timer);
  }, [prepSheetData, wpsSync.wpsAutoSync, wpsSync.triggerAutoSync]);

  async function handleExportPrepImage(fmt: 'png' | 'jpg') {
    try {
      await exportPrepFormAsImage(prepSheetData, fmt);
      onNotify(`Gambar Form Preparean (${fmt.toUpperCase()}) siap dikirim ke WhatsApp.`, 'success');
    } catch {
      onNotify(`Gagal membuat gambar Form Preparean (${fmt.toUpperCase()}).`, 'error');
    }
  }

  function handleSendPrepWhatsApp() {
    void openWhatsAppSafely(buildPrepWhatsAppMessage(), (notice, tone) =>
      onNotify(notice, tone === 'error' ? 'error' : 'success')
    );
  }

  async function handleCopyPrepWhatsApp() {
    const ok = await copyTextSafely(buildPrepWhatsAppMessage());
    if (ok) {
      setCopiedWa(true);
      window.setTimeout(() => setCopiedWa(false), 2500);
      onNotify('Format pesan WhatsApp Preparean disalin ke clipboard!', 'success');
    } else {
      onNotify('Gagal menyalin otomatis. Silakan gunakan tombol WhatsApp.', 'error');
    }
  }

  const previewRowCount = Math.max(20, prepSheetData.rows.length);

  return (
    <div className="max-w-5xl mx-auto space-y-6">
      {/* Header & Export Toolbar */}
      <div className="p-5 sm:p-6 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3.5">
            <div className="w-10 h-10 rounded-lg bg-amber-100 text-amber-800 dark:bg-amber-950 dark:text-amber-300 flex items-center justify-center shrink-0">
              <ChefHat className="w-5 h-5" />
            </div>
            <div>
              <h1 className="font-display text-lg sm:text-xl font-bold text-slate-900 dark:text-white">
                Form Prep / Preparean Dapur (Auto-Deduct Gudang)
              </h1>
              <p className="text-sm text-slate-500 dark:text-slate-400">
                Catat preparean dapur (otomatis potong Master Stok) lalu ekspor sesuai format lembar
                Preparean ke MS Word, MS Excel, WPS/XLS, Gambar PNG/JPG, atau WhatsApp.
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onOpenOcr}
            className="inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 dark:hover:bg-sky-500 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Camera className="w-4 h-4" />
            <span>Scan Foto Catatan Prep (AI OCR)</span>
          </button>
        </div>

        <div className="pt-3 border-t border-slate-100 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
          <ExportToolbar
            label="Save PC & Kirim Prep WA:"
            wpsLinkedName={wpsSync.wpsLinkedName}
            wpsAutoSync={wpsSync.wpsAutoSync}
            wpsBusy={wpsSync.wpsBusy}
            inIframe={wpsSync.inIframe}
            canShareApk={wpsSync.canShareApk}
            onSaveSameWps={() => wpsSync.handleSaveSameWps(false)}
            onChangeWpsFile={() => wpsSync.handleSaveSameWps(true)}
            onToggleWpsAutoSync={wpsSync.handleToggleWpsAutoSync}
            onShareWpsApk={wpsSync.handleShareWpsApk}
            onExportDocx={handleExportPrepWord}
            onExportXlsx={() => handleExportPrepExcel('xlsx')}
            onExportXls={() => handleExportPrepExcel('xls')}
            onExportPng={() => handleExportPrepImage('png')}
            onExportJpg={() => handleExportPrepImage('jpg')}
            onSendWhatsApp={handleSendPrepWhatsApp}
          />
          <button
            type="button"
            onClick={handleCopyPrepWhatsApp}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap cursor-pointer"
          >
            {copiedWa ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5" />
            )}
            <span>{copiedWa ? 'Tersalin!' : 'Salin Teks WA'}</span>
          </button>
        </div>
      </div>

      {/* Form Input Prep (Auto-Deduct Gudang) */}
      <form
        onSubmit={handleSubmit}
        className="p-5 sm:p-6 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-5"
      >
        {/* Identitas Lembar Preparean (Sesuai Gambar Form Cetak) */}
        <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 space-y-3">
          <div className="text-xs font-bold text-[#1B365D] dark:text-sky-300 uppercase tracking-wide">
            Identitas Form Preparean (Untuk Cetak Gambar, MS Word, Excel/WPS &amp; WhatsApp)
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Divisi
              </label>
              <input
                type="text"
                value={divisi}
                onChange={(e) => setDivisi(e.target.value)}
                placeholder="Kitchen / Prep"
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>

            <div>
              <label className="flex items-center justify-between text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                <span>Tanggal</span>
                <button
                  type="button"
                  onClick={() => setTanggalForm(getTodayIndonesianDate())}
                  className="text-[11px] text-[#1B365D] dark:text-sky-400 hover:underline"
                >
                  Hari Ini
                </button>
              </label>
              <input
                type="text"
                value={tanggalForm}
                onChange={(e) => setTanggalForm(e.target.value)}
                placeholder="02 Desember 2026"
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Nama Menu
              </label>
              <input
                type="text"
                value={namaMenu}
                onChange={(e) => setNamaMenu(e.target.value)}
                placeholder="Misal: Ayam Curry / Kaldu Laksa"
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Nama (Petugas Prep)
              </label>
              <input
                type="text"
                value={namaPetugas}
                onChange={(e) => setNamaPetugas(e.target.value)}
                placeholder={userId}
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>
          </div>
        </div>

        <div>
          <label className="block text-sm font-semibold text-slate-800 dark:text-slate-200 mb-1.5">
            1. Nama Bahan (Master Stok)
          </label>
          <SearchableItemSelect
            items={items}
            selectedId={selectedItemId}
            onSelect={(item) => {
              setSelectedItemId(item?.id || '');
              setCustomPackOverride('');
            }}
          />
          {isSelectedInPrepQueue && selectedItem && (
            <p className="mt-1.5 text-xs font-semibold text-rose-600 dark:text-rose-400">
              Item &ldquo;{selectedItem.namaBarang}&rdquo; sudah ada di Daftar Batch Prep — tidak
              dapat ditambahkan lagi.
            </p>
          )}
          {selectedItem && (
            <div className="mt-2 p-3 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 text-xs sm:text-sm">
              <div>
                <span className="font-bold text-slate-900 dark:text-white">
                  {selectedItem.namaBarang}
                </span>
                <span className="mx-2 text-slate-400">·</span>
                <span className="text-slate-600 dark:text-slate-300">
                  Standar: {formatQty(selectedItem.isiPerSat)} {selectedItem.satHitung}/satuan
                </span>
              </div>
              <div className="font-mono-num text-slate-700 dark:text-slate-300">
                Tersedia di Gudang:{' '}
                <strong>
                  {formatQty(computeSisaStok(selectedItem))} sat (
                  {formatQty(computeTotalGramasi(selectedItem))} {selectedItem.satHitung})
                </strong>
              </div>
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          {/* Satuan + Inline Add Custom Unit */}
          <div>
            <label className="block text-sm font-semibold text-slate-800 dark:text-slate-200 mb-1.5">
              2. Satuan Prep (Unit)
            </label>
            <div className="flex items-center gap-2">
              <select
                value={prepSatuan}
                onChange={(e) => setPrepSatuan(e.target.value)}
                className="flex-1 min-h-[44px] px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 text-slate-900 dark:text-white text-sm outline-none focus:ring-2 focus:ring-[#1B365D]"
              >
                {prepUnits.map((unit) => (
                  <option key={unit} value={unit}>
                    {unit}
                  </option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => setShowAddUnit((v) => !v)}
                title="Tambah Satuan Baru"
                aria-label="Tambah Satuan Baru"
                className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:bg-slate-100 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 transition-colors shrink-0"
              >
                <Plus className="w-4 h-4" />
              </button>
            </div>

            {showAddUnit && (
              <div className="mt-2 flex items-center gap-1.5">
                <input
                  type="text"
                  value={newUnitName}
                  onChange={(e) => setNewUnitName(e.target.value)}
                  placeholder="Ketik satuan baru..."
                  className="flex-1 min-h-[38px] px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 text-xs outline-none focus:ring-2 focus:ring-[#1B365D]"
                />
                <button
                  type="button"
                  disabled={addingUnit || !newUnitName.trim()}
                  onClick={handleSaveNewUnit}
                  aria-label="Simpan satuan baru"
                  className="min-h-[38px] px-2.5 rounded-lg bg-[#1B365D] dark:bg-sky-600 text-white text-xs font-semibold disabled:opacity-50"
                >
                  <Check className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => setShowAddUnit(false)}
                  aria-label="Batal tambah satuan"
                  className="min-h-[38px] px-2 rounded-lg border border-slate-300 dark:border-slate-700 text-slate-500"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            )}
          </div>

          {/* Gramasi Tersedia */}
          <div>
            <label className="block text-sm font-semibold text-slate-800 dark:text-slate-200 mb-1.5">
              3. Qty / Gramasi Tersedia ({prepSatuan})
            </label>
            <input
              type="number"
              step="any"
              min="0.0001"
              value={gramasiTersediaInput}
              onChange={(e) => setGramasiTersediaInput(e.target.value)}
              placeholder="Misal: 500 atau 2.5"
              className="w-full min-h-[44px] px-3.5 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 text-slate-900 dark:text-white font-mono-num text-sm font-semibold outline-none focus:ring-2 focus:ring-[#1B365D]"
            />
          </div>

          {/* Gramasi Belum Tersedia */}
          <div>
            <label className="block text-sm font-semibold text-slate-800 dark:text-slate-200 mb-1.5">
              4. Belum Tersedia ({prepSatuan})
            </label>
            <input
              type="number"
              step="any"
              min="0"
              value={gramasiBelumInput}
              onChange={(e) => setGramasiBelumInput(e.target.value)}
              placeholder="0"
              className="w-full min-h-[44px] px-3.5 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 text-slate-900 dark:text-white font-mono-num text-sm font-semibold outline-none focus:ring-2 focus:ring-[#1B365D]"
            />
          </div>
        </div>

        {/* Keterangan */}
        <div>
          <label className="block text-sm font-semibold text-slate-800 dark:text-slate-200 mb-1.5">
            5. Keterangan Bahan / Catatan Baris
          </label>
          <input
            type="text"
            value={keterangan}
            onChange={(e) => setKeterangan(e.target.value)}
            placeholder="Contoh: Prep shift pagi untuk line wok / sisa kurang 200 gram"
            className="w-full min-h-[44px] px-3.5 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 text-slate-900 dark:text-white text-sm outline-none focus:ring-2 focus:ring-[#1B365D]"
          />
        </div>

        {/* Auto-Deduct Preview */}
        {selectedItem && (
          <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 grid grid-cols-1 md:grid-cols-3 gap-4 items-center">
            <div>
              <div className="text-xs text-slate-500 dark:text-slate-400">
                Potong Otomatis ke KELUAR (-) [PREP]
              </div>
              <div className="font-mono-num text-lg font-bold text-rose-700 dark:text-rose-400">
                -{formatQty(effectivePackDeduction)} sat (
                {formatQty(roundQty(effectivePackDeduction * selectedItem.isiPerSat))}{' '}
                {selectedItem.satHitung})
              </div>
            </div>

            <div>
              <label className="block text-xs text-slate-500 dark:text-slate-400 mb-1">
                Koreksi Manual Potongan Satuan (Opsional)
              </label>
              <input
                type="number"
                step="any"
                min="0"
                value={customPackOverride}
                onChange={(e) => setCustomPackOverride(e.target.value)}
                placeholder={`Otomatis: ${formatQty(autoPackDeduction)}`}
                className="w-full min-h-[38px] px-3 py-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-mono-num"
              />
            </div>

            <div>
              <div className="text-xs text-slate-500 dark:text-slate-400">
                Proyeksi Sisa Stok Gudang
              </div>
              <div
                className={`font-mono-num text-lg font-bold ${
                  projectedSisa < 0
                    ? 'text-rose-600 dark:text-rose-400'
                    : projectedSisa === 0
                    ? 'text-amber-600 dark:text-amber-400'
                    : 'text-emerald-700 dark:text-emerald-400'
                }`}
              >
                {formatQty(projectedSisa)} sat (
                {formatQty(roundQty(projectedSisa * selectedItem.isiPerSat))}{' '}
                {selectedItem.satHitung})
              </div>
            </div>
          </div>
        )}

        {/* Ringkasan Hasil Akhir (Opsional Edit Manual untuk Lembar Cetak) */}
        <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 space-y-3">
          <div className="text-xs font-bold text-slate-700 dark:text-slate-300 uppercase tracking-wide">
            Ringkasan Bawah Lembar Preparean (Otomatis atau Isi Manual)
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Total hasil akhir (gramasi total)
              </label>
              <input
                type="text"
                value={totalHasilOverride}
                onChange={(e) => setTotalHasilOverride(e.target.value)}
                placeholder={prepSheetData.totalHasilAkhir || 'Otomatis terhitung'}
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Total pack
              </label>
              <input
                type="text"
                value={totalPackOverride}
                onChange={(e) => setTotalPackOverride(e.target.value)}
                placeholder={prepSheetData.totalPack || 'Otomatis terhitung'}
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Gramasi per pack
              </label>
              <input
                type="text"
                value={gramasiPerPackOverride}
                onChange={(e) => setGramasiPerPackOverride(e.target.value)}
                placeholder={prepSheetData.gramasiPerPack || 'Otomatis terhitung'}
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Note
              </label>
              <input
                type="text"
                value={noteForm}
                onChange={(e) => setNoteForm(e.target.value)}
                placeholder="Catatan tambahan..."
                className="w-full min-h-[38px] px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs sm:text-sm"
              />
            </div>
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 pt-2">
          <button
            type="button"
            disabled={!selectedItem || gramasiTersedia <= 0}
            onClick={handleAddToBatch}
            className="inline-flex items-center gap-2 px-4 py-2.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-800 dark:text-slate-100 text-sm font-semibold transition-colors disabled:opacity-40 whitespace-nowrap cursor-pointer"
          >
            <Plus className="w-4 h-4" />
            <span>Tambah ke Daftar Prep ({prepQueue.length})</span>
          </button>

          <button
            type="submit"
            disabled={
              submitting || (prepQueue.length === 0 && (!selectedItem || gramasiTersedia <= 0))
            }
            className="inline-flex items-center gap-2 px-6 py-2.5 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 dark:hover:bg-sky-500 text-white text-sm font-semibold transition-colors disabled:opacity-40 whitespace-nowrap cursor-pointer"
          >
            <CheckCircle2 className="w-4 h-4" />
            <span>
              {submitting
                ? 'Memotong Stok...'
                : prepQueue.length > 0
                ? `Simpan ${
                    prepQueue.length + (selectedItem && gramasiTersedia > 0 ? 1 : 0)
                  } Item Prep & Potong Stok`
                : 'Simpan Prep & Potong Stok Gudang'}
            </span>
          </button>
        </div>
      </form>

      {/* Active Prep Batch Queue */}
      {prepQueue.length > 0 && (
        <div className="p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-3">
          <div className="flex items-center justify-between">
            <h2 className="font-display text-sm font-bold text-slate-900 dark:text-white">
              Daftar Batch Prep Siap Simpan ({prepQueue.length} item)
            </h2>
            <button
              type="button"
              onClick={() => setPrepQueue([])}
              className="text-xs font-semibold text-rose-600 dark:text-rose-400 hover:underline"
            >
              Kosongkan Daftar
            </button>
          </div>
          <div className="divide-y divide-slate-100 dark:divide-slate-800">
            {prepQueue.map((entry) => (
              <div
                key={entry.localId}
                className="py-2.5 flex items-center justify-between gap-4 text-sm"
              >
                <div className="min-w-0">
                  <div className="font-semibold text-slate-900 dark:text-white truncate">
                    {entry.item.namaBarang}
                  </div>
                  <div className="text-xs text-slate-500 dark:text-slate-400">
                    Qty: {formatQty(entry.gramasiTersedia)} {entry.prepSatuan} · Belum Tersedia:{' '}
                    {formatQty(entry.gramasiBelumTersedia)} {entry.prepSatuan}
                    {entry.keterangan ? ` · ${entry.keterangan}` : ''}
                  </div>
                </div>
                <div className="flex items-center gap-3 shrink-0">
                  <span className="font-mono-num font-bold text-rose-700 dark:text-rose-400">
                    -{formatQty(entry.packDeduction)} sat
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      setPrepQueue((prev) => prev.filter((q) => q.localId !== entry.localId))
                    }
                    aria-label="Hapus dari daftar prep"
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

      {/* Paper-Style Preparean Sheet Preview Matching Uploaded Photo */}
      <div className="p-5 sm:p-8 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 shadow-sm space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-slate-100 dark:border-slate-800">
          <h2 className="font-display text-sm font-bold text-slate-900 dark:text-white">
            Pratinjau Format Preparean (Sesuai Form Cetak &amp; Kirim WA / Word / Excel / Gambar)
          </h2>
          <span className="text-xs text-slate-500 dark:text-slate-400">
            {sourcePrepEntries.isDraft
              ? 'Menampilkan Draft Batch Prep Saat Ini'
              : 'Menampilkan Rekap Preparean Tersimpan'}
          </span>
        </div>

        <div className="max-w-3xl mx-auto space-y-4">
          {/* Shaded Top Banner Box */}
          <div className="w-full py-2.5 px-4 bg-[#E2E4E7] dark:bg-slate-800 border border-slate-700 dark:border-slate-600 text-center font-display font-bold text-sm text-slate-900 dark:text-white tracking-wide">
            FORM PREPAREAN DAPUR
          </div>

          {/* 4 Aligned Metadata Lines */}
          <div className="pl-12 sm:pl-20 space-y-1 text-xs sm:text-sm text-slate-900 dark:text-slate-100">
            <div className="grid grid-cols-12">
              <span className="col-span-4 sm:col-span-3 font-bold">Divisi</span>
              <span className="col-span-1 font-bold text-center">:</span>
              <span className="col-span-7 sm:col-span-8 font-medium">{prepSheetData.divisi}</span>
            </div>
            <div className="grid grid-cols-12">
              <span className="col-span-4 sm:col-span-3 font-bold">Tanggal</span>
              <span className="col-span-1 font-bold text-center">:</span>
              <span className="col-span-7 sm:col-span-8 font-medium">{prepSheetData.tanggal}</span>
            </div>
            <div className="grid grid-cols-12">
              <span className="col-span-4 sm:col-span-3 font-bold">Nama Menu</span>
              <span className="col-span-1 font-bold text-center">:</span>
              <span className="col-span-7 sm:col-span-8 font-medium">
                {prepSheetData.namaMenu}
              </span>
            </div>
            <div className="grid grid-cols-12">
              <span className="col-span-4 sm:col-span-3 font-bold">Nama</span>
              <span className="col-span-1 font-bold text-center">:</span>
              <span className="col-span-7 sm:col-span-8 font-medium">{prepSheetData.nama}</span>
            </div>
          </div>

          {/* 4-Column Table matching Paper Form (Rows 1..20 + 3 Shaded Summary Rows) */}
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs sm:text-[13px]">
              <thead>
                <tr className="bg-[#D9DBDE] dark:bg-slate-800 text-slate-900 dark:text-white">
                  <th className="border border-slate-700 dark:border-slate-600 px-2 py-2 text-center font-bold w-16">
                    No.
                  </th>
                  <th className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center font-bold">
                    Nama Bahan
                  </th>
                  <th className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center font-bold w-32">
                    Qty
                  </th>
                  <th className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center font-bold w-32">
                    Unit
                  </th>
                </tr>
              </thead>
              <tbody>
                {Array.from({ length: previewRowCount }).map((_, idx) => {
                  const row = prepSheetData.rows[idx];
                  return (
                    <tr key={idx} className="bg-white dark:bg-slate-900">
                      <td className="border border-slate-600 dark:border-slate-700 px-2 py-1.5 text-center font-mono-num">
                        {idx + 1}
                      </td>
                      <td className="border border-slate-600 dark:border-slate-700 px-3 py-1.5 font-semibold text-slate-900 dark:text-slate-100">
                        {row?.namaBahan || ''}
                      </td>
                      <td className="border border-slate-600 dark:border-slate-700 px-3 py-1.5 text-center font-mono-num">
                        {row?.qty || ''}
                      </td>
                      <td className="border border-slate-600 dark:border-slate-700 px-3 py-1.5 text-center">
                        {row?.unit || ''}
                      </td>
                    </tr>
                  );
                })}
                {/* 3 Bottom Shaded Summary Rows */}
                <tr className="bg-[#D9DBDE] dark:bg-slate-800 font-bold text-slate-900 dark:text-white">
                  <td className="border border-slate-700 dark:border-slate-600 px-2 py-2" />
                  <td className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center">
                    Total hasil akhir (gramasi total)
                  </td>
                  <td
                    colSpan={2}
                    className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center font-mono-num"
                  >
                    {prepSheetData.totalHasilAkhir}
                  </td>
                </tr>
                <tr className="bg-[#D9DBDE] dark:bg-slate-800 font-bold text-slate-900 dark:text-white">
                  <td className="border border-slate-700 dark:border-slate-600 px-2 py-2" />
                  <td className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center">
                    Total pack
                  </td>
                  <td
                    colSpan={2}
                    className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center font-mono-num"
                  >
                    {prepSheetData.totalPack}
                  </td>
                </tr>
                <tr className="bg-[#D9DBDE] dark:bg-slate-800 font-bold text-slate-900 dark:text-white">
                  <td className="border border-slate-700 dark:border-slate-600 px-2 py-2" />
                  <td className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center">
                    Gramasi per pack
                  </td>
                  <td
                    colSpan={2}
                    className="border border-slate-700 dark:border-slate-600 px-3 py-2 text-center font-mono-num"
                  >
                    {prepSheetData.gramasiPerPack}
                  </td>
                </tr>
              </tbody>
            </table>
          </div>

          <div className="pl-12 sm:pl-20 pt-1 text-xs sm:text-sm font-bold text-slate-900 dark:text-slate-100">
            Note : <span className="font-normal">{prepSheetData.note}</span>
          </div>
        </div>
      </div>

      {/* Saved Prep History Table */}
      <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
          <h2 className="font-display text-sm font-bold text-slate-900 dark:text-white">
            Rekap Data Preparean Tersimpan ({prepHistory.length})
          </h2>
          <span className="text-xs text-slate-500 dark:text-slate-400">
            Semua riwayat prep di bawah otomatis mengisi form jika belum ada draft baru
          </span>
        </div>
        <div className="overflow-x-auto max-h-72 sheet-scroll">
          <table className="w-full border-collapse text-xs">
            <thead className="sticky top-0 bg-[#1B365D] text-white">
              <tr>
                <th className="border border-[#2A4A78] px-3 py-2 text-left">Waktu</th>
                <th className="border border-[#2A4A78] px-3 py-2 text-left">User</th>
                <th className="border border-[#2A4A78] px-3 py-2 text-left">Nama Bahan</th>
                <th className="border border-[#2A4A78] px-3 py-2 text-right">Qty</th>
                <th className="border border-[#2A4A78] px-3 py-2 text-right">Belum Tersedia</th>
                <th className="border border-[#2A4A78] px-3 py-2 text-right">Potong Gudang</th>
                <th className="border border-[#2A4A78] px-3 py-2 text-left">Keterangan</th>
              </tr>
            </thead>
            <tbody>
              {prepHistory.length === 0 ? (
                <tr>
                  <td
                    colSpan={7}
                    className="px-4 py-8 text-center text-slate-500 dark:text-slate-400"
                  >
                    Belum ada catatan preparean dapur tersimpan.
                  </td>
                </tr>
              ) : (
                prepHistory.slice(0, 30).map((log, idx) => (
                  <tr
                    key={log.id}
                    className={
                      idx % 2 === 1
                        ? 'bg-[#F0F6FF]/60 dark:bg-slate-800/40'
                        : 'bg-white dark:bg-slate-900'
                    }
                  >
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 font-mono-num whitespace-nowrap">
                      {new Date(log.timestamp).toLocaleString('id-ID', {
                        day: '2-digit',
                        month: 'short',
                        hour: '2-digit',
                        minute: '2-digit',
                      })}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 font-mono-num font-semibold">
                      {log.userId}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 font-semibold">
                      {log.namaBarang}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num">
                      {formatQty(log.gramasiTersedia ?? 0)} {log.prepSatuan || ''}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num">
                      {formatQty(log.gramasiBelumTersedia ?? 0)} {log.prepSatuan || ''}
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2 text-right font-mono-num text-rose-700 dark:text-rose-400 font-semibold">
                      -{formatQty(log.totalPackDelta ?? 0)} sat
                    </td>
                    <td className="border border-slate-200 dark:border-slate-700 px-3 py-2">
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
