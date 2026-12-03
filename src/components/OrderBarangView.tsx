import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Check,
  Copy,
  MessageCircle,
  Plus,
  RotateCcw,
  Save,
  ShoppingCart,
  Trash2,
} from 'lucide-react';
import { useWpsDirectSync } from '../hooks/useWpsDirectSync';
import {
  MasterItem,
  OrderFormLine,
  OrderFormState,
  OrderSection,
  computeSisaStok,
  createOrderFormFromLowStock,
  formatQty,
  getItemMinStok,
  getStockHealthStatus,
  normalizeItemName,
} from '../types/inventory';
import { buildOrderFormExcelBuffer, exportOrderFormToExcel } from '../utils/excelSync';
import { downloadTextFile, exportOrderFormAsImage } from '../utils/imageExport';
import { copyTextSafely, openWhatsAppSafely } from '../utils/mobileDownload';
import { exportOrderFormToWord } from '../utils/wordExport';
import { ExportToolbar } from './ExportToolbar';
import { SearchableItemSelect } from './SearchableItemSelect';

interface OrderBarangViewProps {
  items: MasterItem[];
  orderForm?: OrderFormState;
  userId: string;
  token?: string;
  onSaveOrderForm: (form: OrderFormState, silent?: boolean) => Promise<void>;
  onLogOrder: (payload: {
    poNumber: string;
    format: string;
    itemCount: number;
    summary: string;
  }) => Promise<void>;
  onNotify: (msg: string, tone?: 'success' | 'error' | 'warning') => void;
}

const KET_QUICK_OPTIONS = ['V', 'X', 'Online'];

export const OrderBarangView: React.FC<OrderBarangViewProps> = ({
  items,
  orderForm,
  userId,
  token,
  onSaveOrderForm,
  onLogOrder,
  onNotify,
}) => {
  const [form, setForm] = useState<OrderFormState>(() =>
    orderForm && Array.isArray(orderForm.rows)
      ? orderForm
      : createOrderFormFromLowStock(items, userId)
  );
  const [hasUnsavedChanges, setHasUnsavedChanges] = useState(false);
  const [saving, setSaving] = useState(false);
  const [addMasterId, setAddMasterId] = useState('');
  const [targetSection, setTargetSection] = useState<OrderSection>('KITCHEN');
  const [newNama, setNewNama] = useState('');
  const [newJumlah, setNewJumlah] = useState('1');
  const [newUnit, setNewUnit] = useState('Pack');
  const [newKet, setNewKet] = useState('V');
  const [copiedWa, setCopiedWa] = useState(false);

  // Sync from real-time server updates when local edits are not pending
  useEffect(() => {
    if (!hasUnsavedChanges && orderForm && Array.isArray(orderForm.rows)) {
      setForm(orderForm);
    }
  }, [orderForm, hasUnsavedChanges]);

  // Auto-save edits after 500ms debounce so logout/re-login never loses changes
  useEffect(() => {
    if (!hasUnsavedChanges) return;
    const timer = window.setTimeout(async () => {
      setSaving(true);
      try {
        await onSaveOrderForm(form, true);
        setHasUnsavedChanges(false);
      } catch {
        // leave hasUnsavedChanges true if failed
      } finally {
        setSaving(false);
      }
    }, 500);
    return () => window.clearTimeout(timer);
  }, [hasUnsavedChanges, form, onSaveOrderForm]);

  // Quick lookup of Master items by lowercase name or ID for live stock hint
  const masterById = useMemo(() => {
    const map = new Map<string, MasterItem>();
    items.forEach((it) => map.set(it.id, it));
    return map;
  }, [items]);

  const masterByName = useMemo(() => {
    const map = new Map<string, MasterItem>();
    items.forEach((it) => map.set(normalizeItemName(it.namaBarang), it));
    return map;
  }, [items]);

  const duplicateCustomOrderItem = useMemo(() => {
    const key = normalizeItemName(newNama);
    if (!key) return undefined;
    return form.rows.find((r) => normalizeItemName(r.namaBarang) === key);
  }, [form.rows, newNama]);

  function findMasterForRow(row: OrderFormLine): MasterItem | undefined {
    if (row.masterItemId && masterById.has(row.masterItemId)) {
      return masterById.get(row.masterItemId);
    }
    const key = row.namaBarang.trim().toLowerCase();
    if (masterByName.has(key)) return masterByName.get(key);
    // Common alias fallback (e.g. "Kwaytiaw Lebar" -> "Kwetiaw lebar")
    if (key.includes('kwaytiaw lebar')) return masterByName.get('kwetiaw lebar');
    if (key.includes('kerupuk udang')) return masterByName.get('kerupuk udang windu');
    if (key === 'cabe ijo') return masterByName.get('sambal ijo');
    return undefined;
  }

  function updateForm(updater: (prev: OrderFormState) => OrderFormState) {
    setForm((prev) => updater(prev));
    setHasUnsavedChanges(true);
  }

  function updateRow(rowId: string, patch: Partial<OrderFormLine>) {
    updateForm((prev) => ({
      ...prev,
      rows: prev.rows.map((r) => (r.id === rowId ? { ...r, ...patch } : r)),
    }));
  }

  function removeRow(rowId: string) {
    updateForm((prev) => ({
      ...prev,
      rows: prev.rows.filter((r) => r.id !== rowId),
    }));
  }

  function handleAddCustomRow(e: React.FormEvent) {
    e.preventDefault();
    const nama = newNama.trim();
    if (!nama) {
      onNotify('Nama barang wajib diisi.', 'error');
      return;
    }
    const existing = form.rows.find(
      (r) => normalizeItemName(r.namaBarang) === normalizeItemName(nama)
    );
    if (existing) {
      onNotify(
        `Item "${existing.namaBarang}" sudah ada di daftar Order Barang (${existing.section}). Tidak bisa ditambahkan lagi.`,
        'error'
      );
      return;
    }
    const newRow: OrderFormLine = {
      id: `ord-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      section: targetSection,
      namaBarang: nama,
      jumlah: newJumlah.trim() || '1',
      unit: newUnit.trim() || 'Pack',
      keterangan: newKet.trim() || 'V',
      selected: true,
    };
    updateForm((prev) => ({
      ...prev,
      rows: [...prev.rows, newRow],
    }));
    setNewNama('');
    setNewJumlah('1');
    onNotify(`"${nama}" ditambahkan ke bagian ${targetSection}.`, 'success');
  }

  function handleAddFromMaster(item: MasterItem | null) {
    if (!item) return;
    const existing = form.rows.find(
      (r) =>
        r.masterItemId === item.id ||
        normalizeItemName(r.namaBarang) === normalizeItemName(item.namaBarang)
    );
    if (existing) {
      setAddMasterId('');
      onNotify(
        `Item "${existing.namaBarang}" sudah ada di daftar Order Barang (${existing.section}). Tidak bisa ditambahkan lagi.`,
        'error'
      );
      return;
    }
    setAddMasterId(item.id);
    const minStok = getItemMinStok(item);
    const sisa = computeSisaStok(item);
    const suggestedQty = Math.max(1, Math.ceil(minStok * 2 - sisa));
    const unitLabel = item.satHitung
      ? item.satHitung.charAt(0).toUpperCase() + item.satHitung.slice(1)
      : 'Pack';

    const newRow: OrderFormLine = {
      id: `ord-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      section: targetSection,
      namaBarang: item.namaBarang,
      jumlah: String(suggestedQty),
      unit: unitLabel,
      keterangan: 'V',
      selected: true,
      masterItemId: item.id,
    };
    updateForm((prev) => ({
      ...prev,
      rows: [...prev.rows, newRow],
    }));
    setAddMasterId('');
    onNotify(`"${item.namaBarang}" ditambahkan ke bagian ${targetSection}.`, 'success');
  }

  function handleAppendLowStockFromMaster() {
    const lowItems = items.filter((item) => computeSisaStok(item) <= getItemMinStok(item));
    if (lowItems.length === 0) {
      onNotify('Semua item Master Stok saat ini dalam kondisi aman (tidak ada yang menipis).', 'warning');
      return;
    }
    const existingNames = new Set(form.rows.map((r) => normalizeItemName(r.namaBarang)));
    const existingIds = new Set(form.rows.map((r) => r.masterItemId).filter(Boolean));
    const toAdd: OrderFormLine[] = [];

    lowItems.forEach((item) => {
      if (existingIds.has(item.id) || existingNames.has(normalizeItemName(item.namaBarang))) return;
      const sisa = computeSisaStok(item);
      const minStok = getItemMinStok(item);
      const health = getStockHealthStatus(item);
      const qty = Math.max(1, Math.ceil(minStok * 2 - sisa));
      toAdd.push({
        id: `ord-low-${item.id}-${Date.now()}`,
        section: 'KITCHEN',
        namaBarang: item.namaBarang,
        jumlah: String(qty),
        unit: item.satHitung ? item.satHitung.charAt(0).toUpperCase() + item.satHitung.slice(1) : 'Pack',
        keterangan:
          health === 'MINUS'
            ? `Minus (${formatQty(sisa)})`
            : health === 'HABIS'
            ? 'Habis (0)'
            : `Menipis (${formatQty(sisa)})`,
        selected: true,
        masterItemId: item.id,
      });
    });

    if (toAdd.length === 0) {
      onNotify('Semua item stok menipis sudah ada di daftar Form Order.', 'success');
      return;
    }

    updateForm((prev) => ({
      ...prev,
      rows: [...prev.rows, ...toAdd],
    }));
    onNotify(`${toAdd.length} item stok menipis/habis dari Master Stok ditambahkan.`, 'success');
  }

  function handleResetToTemplate() {
    const fresh = createOrderFormFromLowStock(items, userId);
    setForm(fresh);
    setHasUnsavedChanges(true);
    onNotify(
      `Daftar Order diisi ulang dengan ${fresh.rows.length} barang stok menipis/habis dari Master Stok.`,
      'success'
    );
  }

  async function handleSaveToServer() {
    setSaving(true);
    try {
      await onSaveOrderForm(form);
      setHasUnsavedChanges(false);
      onNotify('Form Order Barang tersimpan & tersinkron real-time ke semua user.', 'success');
    } finally {
      setSaving(false);
    }
  }

  function setTodayTanggalOrder() {
    const formatted = new Date().toLocaleDateString('id-ID', {
      day: 'numeric',
      month: 'long',
      year: 'numeric',
    });
    updateForm((prev) => ({ ...prev, tanggalOrder: formatted }));
  }

  const kitchenRows = useMemo(
    () => form.rows.filter((r) => r.section === 'KITCHEN'),
    [form.rows]
  );
  const floorRows = useMemo(
    () => form.rows.filter((r) => r.section === 'FLOOR'),
    [form.rows]
  );

  const activeKitchenRows = useMemo(
    () => kitchenRows.filter((r) => r.selected),
    [kitchenRows]
  );
  const activeFloorRows = useMemo(
    () => floorRows.filter((r) => r.selected),
    [floorRows]
  );
  const totalActiveCount = activeKitchenRows.length + activeFloorRows.length;

  function buildPlainTextReport(): string {
    const lines: string[] = [
      `==========================================`,
      `${form.title || 'FORM ORDER BARANG'} — ${form.brandName} ${form.brandSub}`,
      `Tanggal Order : ${form.tanggalOrder}`,
      `Dipesan Oleh  : ${form.dipesanOleh || userId}`,
      `==========================================`,
      `[ KITCHEN ]`,
      ...activeKitchenRows.map(
        (r, idx) =>
          `${idx + 1}. ${r.namaBarang} | ${r.jumlah} ${r.unit} | Ket: ${r.keterangan || '-'}`
      ),
      `------------------------------------------`,
      `[ FLOOR ]`,
      ...activeFloorRows.map(
        (r, idx) =>
          `${idx + 1}. ${r.namaBarang} | ${r.jumlah} ${r.unit} | Ket: ${r.keterangan || '-'}`
      ),
      `==========================================`,
      `Total Item: ${totalActiveCount} item`,
    ];
    return lines.join('\n');
  }

  function buildWhatsAppMessage(): string {
    const kitchenText = activeKitchenRows
      .map(
        (r, idx) =>
          `${idx + 1}. *${r.namaBarang}* — ${r.jumlah} ${r.unit} (${r.keterangan || '-'})`
      )
      .join('\n');
    const floorText = activeFloorRows
      .map(
        (r, idx) =>
          `${idx + 1}. *${r.namaBarang}* — ${r.jumlah} ${r.unit} (${r.keterangan || '-'})`
      )
      .join('\n');

    return `*${form.title || 'FORM ORDER BARANG'}*\n*${form.brandName} ${form.brandSub}*\nTanggal Order: ${form.tanggalOrder}\n\n*KITCHEN*\n${kitchenText || '-'}\n\n*FLOOR*\n${floorText || '-'}\n\nDipesan Oleh: *${form.dipesanOleh || userId}*`;
  }

  async function recordOrderExport(formatLabel: string) {
    try {
      if (hasUnsavedChanges) {
        await onSaveOrderForm(form);
        setHasUnsavedChanges(false);
      }
      await onLogOrder({
        poNumber: `ORDER-${form.tanggalOrder || new Date().toLocaleDateString('id-ID')}`,
        format: formatLabel,
        itemCount: totalActiveCount,
        summary: `Form Order Barang (${form.tanggalOrder}) · ${totalActiveCount} item · Dipesan Oleh: ${form.dipesanOleh} [${formatLabel}]`,
      });
    } catch {
      // non-blocking
    }
  }

  async function handleExportWord() {
    if (totalActiveCount === 0) return;
    try {
      await exportOrderFormToWord(form, userId);
      await recordOrderExport('DOCX');
      onNotify('Form Order Barang berhasil disimpan (MS Word .docx).', 'success');
    } catch {
      onNotify('Gagal menyimpan Form Order (MS Word .docx).', 'error');
    }
  }

  async function handleExportExcel(fmt: 'xlsx' | 'xls') {
    if (totalActiveCount === 0) return;
    try {
      await exportOrderFormToExcel(form, userId, fmt);
      await recordOrderExport(fmt.toUpperCase());
      onNotify(`Form Order Barang berhasil disimpan (${fmt.toUpperCase()}).`, 'success');
    } catch {
      onNotify(`Gagal menyimpan Form Order (${fmt.toUpperCase()}).`, 'error');
    }
  }

  const buildOrderWpsBinary = useCallback(
    (fmt: 'xls' | 'xlsx') => buildOrderFormExcelBuffer(form, userId, fmt),
    [form, userId]
  );

  const wpsSync = useWpsDirectSync({
    docKey: 'order',
    buildBinary: buildOrderWpsBinary,
    token,
    onNotify,
  });

  useEffect(() => {
    if (!wpsSync.wpsAutoSync || totalActiveCount === 0) return;
    const timer = window.setTimeout(() => {
      wpsSync.triggerAutoSync();
    }, 900);
    return () => window.clearTimeout(timer);
  }, [form, totalActiveCount, wpsSync.wpsAutoSync, wpsSync.triggerAutoSync]);

  async function handleExportImage(fmt: 'png' | 'jpg') {
    if (totalActiveCount === 0) return;
    try {
      await exportOrderFormAsImage({
        title: form.title || 'FORM ORDER BARANG',
        tanggalOrder: form.tanggalOrder,
        brandName: form.brandName,
        brandSub: form.brandSub,
        brandCode: form.brandCode,
        dipesanOleh: form.dipesanOleh || userId,
        kitchenRows: activeKitchenRows.map((r, i) => ({
          no: String(i + 1),
          namaBarang: r.namaBarang,
          jumlah: r.jumlah,
          unit: r.unit,
          keterangan: r.keterangan,
        })),
        floorRows: activeFloorRows.map((r, i) => ({
          no: String(i + 1),
          namaBarang: r.namaBarang,
          jumlah: r.jumlah,
          unit: r.unit,
          keterangan: r.keterangan,
        })),
        fileNameBase: 'FORM_ORDER_BARANG',
        format: fmt,
      });
      await recordOrderExport(fmt.toUpperCase());
      onNotify(`Gambar Form Order Barang (${fmt.toUpperCase()}) siap dikirim ke WhatsApp.`, 'success');
    } catch {
      onNotify(`Gagal membuat gambar Form Order (${fmt.toUpperCase()}).`, 'error');
    }
  }

  async function handleExportTxt() {
    if (totalActiveCount === 0) return;
    try {
      await downloadTextFile(buildPlainTextReport(), 'FORM_ORDER_BARANG');
      await recordOrderExport('TXT');
      onNotify('File Form Order Barang (.txt) berhasil diunduh.', 'success');
    } catch {
      onNotify('Gagal mengunduh file .TXT.', 'error');
    }
  }

  async function handleCopyWhatsApp() {
    if (totalActiveCount === 0) return;
    const ok = await copyTextSafely(buildWhatsAppMessage());
    if (ok) {
      setCopiedWa(true);
      window.setTimeout(() => setCopiedWa(false), 2500);
      onNotify('Format pesan Order WhatsApp disalin ke clipboard!', 'success');
    } else {
      onNotify('Gagal menyalin otomatis. Silakan salin dari kotak pratinjau WA.', 'error');
    }
    await recordOrderExport('WHATSAPP');
  }

  function handleOpenWhatsAppLink() {
    if (totalActiveCount === 0) return;
    const msg = buildWhatsAppMessage();
    void openWhatsAppSafely(msg, (notice, tone) =>
      onNotify(notice, tone === 'error' ? 'error' : 'success')
    );
    void recordOrderExport('WHATSAPP');
  }

  function renderSectionRows(section: OrderSection, sectionRows: OrderFormLine[]) {
    return (
      <>
        <tr>
          <td
            colSpan={7}
            className="border border-slate-400 dark:border-slate-600 bg-slate-100 dark:bg-slate-800 py-1.5 text-center font-display font-bold text-xs sm:text-sm tracking-wider text-slate-900 dark:text-white"
          >
            {section}
          </td>
        </tr>
        {sectionRows.length === 0 ? (
          <tr>
            <td
              colSpan={7}
              className="border border-slate-300 dark:border-slate-700 py-4 text-center text-xs text-slate-500 dark:text-slate-400"
            >
              Belum ada item pada bagian {section}. Tambahkan item melalui form di atas.
            </td>
          </tr>
        ) : (
          sectionRows.map((row, idx) => {
            const matchedMaster = findMasterForRow(row);
            const masterSisa = matchedMaster ? computeSisaStok(matchedMaster) : null;
            const ketUpper = row.keterangan.trim().toUpperCase();
            const isMarkedX = ketUpper === 'X';
            const isMarkedV = ketUpper === 'V';

            return (
              <tr
                key={row.id}
                className={`${
                  isMarkedX
                    ? 'bg-rose-50/70 dark:bg-rose-950/30'
                    : idx % 2 === 1
                    ? 'bg-slate-50/50 dark:bg-slate-800/30'
                    : 'bg-white dark:bg-slate-900'
                } ${!row.selected ? 'opacity-45' : ''}`}
              >
                <td className="border border-slate-300 dark:border-slate-700 px-2 py-1.5 text-center">
                  <input
                    type="checkbox"
                    checked={row.selected}
                    aria-label={`Pilih ${row.namaBarang}`}
                    onChange={(e) => updateRow(row.id, { selected: e.target.checked })}
                  />
                </td>
                <td className="border border-slate-300 dark:border-slate-700 px-2 py-1.5 text-center font-mono-num font-semibold text-slate-700 dark:text-slate-300">
                  {idx + 1}
                </td>
                <td className="border border-slate-300 dark:border-slate-700 px-2 py-1">
                  <input
                    type="text"
                    value={row.namaBarang}
                    onChange={(e) => updateRow(row.id, { namaBarang: e.target.value })}
                    className="w-full px-1.5 py-1 rounded border border-transparent hover:border-slate-300 focus:border-[#1B365D] dark:hover:border-slate-600 bg-transparent text-slate-900 dark:text-white font-semibold text-xs sm:text-[13px] outline-none"
                  />
                  {Boolean(
                    normalizeItemName(row.namaBarang) &&
                      form.rows.some(
                        (other) =>
                          other.id !== row.id &&
                          normalizeItemName(other.namaBarang) === normalizeItemName(row.namaBarang)
                      )
                  ) && (
                    <div className="px-1.5 text-[10px] font-semibold text-rose-600 dark:text-rose-400">
                      Item &ldquo;{row.namaBarang}&rdquo; duplikat di daftar order!
                    </div>
                  )}
                  {matchedMaster && masterSisa !== null && (
                    <div className="px-1.5 text-[10px] text-slate-500 dark:text-slate-400">
                      Master Stok: {formatQty(masterSisa)} sat (
                      {formatQty(masterSisa * matchedMaster.isiPerSat)} {matchedMaster.satHitung})
                    </div>
                  )}
                </td>
                <td className="border border-slate-300 dark:border-slate-700 px-1.5 py-1 text-center">
                  <input
                    type="text"
                    value={row.jumlah}
                    onChange={(e) => updateRow(row.id, { jumlah: e.target.value })}
                    className="w-20 px-1.5 py-1 rounded border border-transparent hover:border-slate-300 focus:border-[#1B365D] dark:hover:border-slate-600 bg-transparent text-center font-mono-num font-bold text-slate-900 dark:text-white text-xs sm:text-[13px] outline-none"
                  />
                </td>
                <td className="border border-slate-300 dark:border-slate-700 px-1.5 py-1 text-center">
                  <input
                    type="text"
                    value={row.unit}
                    onChange={(e) => updateRow(row.id, { unit: e.target.value })}
                    className="w-28 px-1.5 py-1 rounded border border-transparent hover:border-slate-300 focus:border-[#1B365D] dark:hover:border-slate-600 bg-transparent text-center text-slate-800 dark:text-slate-200 text-xs sm:text-[13px] outline-none"
                  />
                </td>
                <td className="border border-slate-300 dark:border-slate-700 px-1.5 py-1">
                  <div className="flex items-center gap-1">
                    <input
                      type="text"
                      value={row.keterangan}
                      onChange={(e) => updateRow(row.id, { keterangan: e.target.value })}
                      className={`w-full min-w-[90px] px-1.5 py-1 rounded border border-transparent hover:border-slate-300 focus:border-[#1B365D] dark:hover:border-slate-600 bg-transparent text-center font-semibold text-xs sm:text-[13px] outline-none ${
                        isMarkedX
                          ? 'text-rose-700 dark:text-rose-300'
                          : isMarkedV
                          ? 'text-emerald-700 dark:text-emerald-300'
                          : 'text-slate-900 dark:text-slate-100'
                      }`}
                    />
                    <div className="hidden md:flex items-center gap-0.5 shrink-0">
                      {KET_QUICK_OPTIONS.map((opt) => (
                        <button
                          key={opt}
                          type="button"
                          onClick={() => updateRow(row.id, { keterangan: opt })}
                          className={`px-1.5 py-0.5 rounded text-[10px] font-bold border transition-colors ${
                            row.keterangan.trim() === opt
                              ? opt === 'X'
                                ? 'bg-rose-600 text-white border-rose-600'
                                : opt === 'V'
                                ? 'bg-emerald-600 text-white border-emerald-600'
                                : 'bg-[#1B365D] text-white border-[#1B365D]'
                              : 'border-slate-200 dark:border-slate-700 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800'
                          }`}
                        >
                          {opt}
                        </button>
                      ))}
                    </div>
                  </div>
                </td>
                <td className="border border-slate-300 dark:border-slate-700 px-1.5 py-1 text-center">
                  <div className="inline-flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() =>
                        updateRow(row.id, {
                          section: row.section === 'KITCHEN' ? 'FLOOR' : 'KITCHEN',
                        })
                      }
                      title={`Pindah ke ${row.section === 'KITCHEN' ? 'FLOOR' : 'KITCHEN'}`}
                      className="px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700 text-[10px] font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
                    >
                      {row.section === 'KITCHEN' ? '→Floor' : '→Kitchen'}
                    </button>
                    <button
                      type="button"
                      onClick={() => removeRow(row.id)}
                      aria-label={`Hapus ${row.namaBarang}`}
                      className="p-1 text-slate-400 hover:text-rose-600"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </td>
              </tr>
            );
          })
        )}
      </>
    );
  }

  return (
    <div className="max-w-5xl mx-auto space-y-5">
      {/* Control Header & Export Bar */}
      <div className="p-4 sm:p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-start gap-3.5">
            <div className="w-10 h-10 rounded-lg bg-[#1B365D] text-white flex items-center justify-center shrink-0">
              <ShoppingCart className="w-5 h-5" />
            </div>
            <div>
              <h1 className="font-display text-lg sm:text-xl font-bold text-slate-900 dark:text-white">
                Form Order Barang (KITCHEN &amp; FLOOR)
              </h1>
              <p className="text-xs sm:text-sm text-slate-500 dark:text-slate-400">
                Daftar barang stok menipis/habis otomatis dikumpulkan per bagian (KITCHEN &amp;
                FLOOR). Edit langsung di tabel, lalu ekspor ke WPS/XLS, Gambar PNG/JPG, TXT, atau
                WhatsApp.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleAppendLowStockFromMaster}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/50 hover:bg-amber-100 text-xs font-semibold text-amber-900 dark:text-amber-200 whitespace-nowrap"
            >
              <AlertTriangle className="w-3.5 h-3.5" />
              <span>Tambah Stok Menipis</span>
            </button>

            <button
              type="button"
              onClick={handleResetToTemplate}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:bg-slate-100 dark:hover:bg-slate-700 text-xs font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Muat Ulang dari Stok Menipis</span>
            </button>

            <button
              type="button"
              disabled={saving}
              onClick={handleSaveToServer}
              className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs font-semibold text-white whitespace-nowrap transition-colors ${
                hasUnsavedChanges
                  ? 'bg-emerald-600 hover:bg-emerald-700'
                  : 'bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600'
              }`}
            >
              <Save className="w-3.5 h-3.5" />
              <span>
                {saving
                  ? 'Menyimpan...'
                  : hasUnsavedChanges
                  ? 'Simpan Perubahan*'
                  : 'Tersimpan'}
              </span>
            </button>
          </div>
        </div>

        {/* Add Item Controls (Manual OR Pick from Master Stok) */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 pt-3 border-t border-slate-100 dark:border-slate-800 items-end">
          <div className="lg:col-span-2">
            <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
              Bagian / Section
            </label>
            <select
              value={targetSection}
              onChange={(e) => setTargetSection(e.target.value as OrderSection)}
              className="w-full min-h-[40px] px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs font-bold"
            >
              <option value="KITCHEN">KITCHEN</option>
              <option value="FLOOR">FLOOR</option>
            </select>
          </div>

          <div className="lg:col-span-4">
            <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
              Pilih Cepat dari Master Stok
            </label>
            <SearchableItemSelect
              items={items}
              selectedId={addMasterId}
              onSelect={handleAddFromMaster}
              placeholder={`Tambah dari Master ke ${targetSection}...`}
            />
          </div>

          <form
            onSubmit={handleAddCustomRow}
            className="lg:col-span-6 grid grid-cols-12 gap-2 items-end"
          >
            <div className="col-span-4">
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Atau Ketik Item Bebas
              </label>
              <input
                type="text"
                value={newNama}
                onChange={(e) => setNewNama(e.target.value)}
                placeholder="Nama barang..."
                className="w-full min-h-[40px] px-2.5 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs"
              />
            </div>
            <div className="col-span-2">
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Jumlah
              </label>
              <input
                type="text"
                value={newJumlah}
                onChange={(e) => setNewJumlah(e.target.value)}
                placeholder="5"
                className="w-full min-h-[40px] px-2 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs text-center font-mono-num"
              />
            </div>
            <div className="col-span-2">
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Unit
              </label>
              <input
                type="text"
                value={newUnit}
                onChange={(e) => setNewUnit(e.target.value)}
                placeholder="Pack"
                className="w-full min-h-[40px] px-2 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs"
              />
            </div>
            <div className="col-span-2">
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Ket.
              </label>
              <input
                type="text"
                value={newKet}
                onChange={(e) => setNewKet(e.target.value)}
                placeholder="V"
                className="w-full min-h-[40px] px-2 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs text-center"
              />
            </div>
            <div className="col-span-2">
              <button
                type="submit"
                disabled={Boolean(duplicateCustomOrderItem)}
                className="w-full min-h-[40px] inline-flex items-center justify-center gap-1 px-2.5 py-1.5 rounded-lg bg-[#1B365D] hover:bg-[#142947] dark:bg-sky-600 text-white text-xs font-semibold whitespace-nowrap disabled:opacity-40"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Tambah</span>
              </button>
            </div>
            {duplicateCustomOrderItem && (
              <div className="col-span-12 text-xs font-semibold text-rose-600 dark:text-rose-400">
                Item &ldquo;{duplicateCustomOrderItem.namaBarang}&rdquo; sudah ada di daftar Order
                ({duplicateCustomOrderItem.section}) — tidak bisa ditambahkan lagi.
              </div>
            )}
          </form>
        </div>

        <div className="pt-3 border-t border-slate-100 dark:border-slate-800">
          <ExportToolbar
            label="Save PC & Download Order:"
            disabled={totalActiveCount === 0}
            wpsLinkedName={wpsSync.wpsLinkedName}
            wpsAutoSync={wpsSync.wpsAutoSync}
            wpsBusy={wpsSync.wpsBusy}
            inIframe={wpsSync.inIframe}
            canShareApk={wpsSync.canShareApk}
            onSaveSameWps={async () => {
              await wpsSync.handleSaveSameWps(false);
              await recordOrderExport('WPS');
            }}
            onChangeWpsFile={() => wpsSync.handleSaveSameWps(true)}
            onToggleWpsAutoSync={wpsSync.handleToggleWpsAutoSync}
            onShareWpsApk={wpsSync.handleShareWpsApk}
            onExportDocx={handleExportWord}
            onExportXlsx={() => handleExportExcel('xlsx')}
            onExportXls={() => handleExportExcel('xls')}
            onExportPng={() => handleExportImage('png')}
            onExportJpg={() => handleExportImage('jpg')}
            onExportTxt={handleExportTxt}
            onSendWhatsApp={handleOpenWhatsAppLink}
          />
        </div>
      </div>

      {/* Paper-Style FORM ORDER BARANG Sheet (Matching Attached Image) */}
      <div className="p-5 sm:p-8 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 shadow-sm space-y-5">
        {/* Form Document Header */}
        <div className="space-y-4">
          <div className="text-center">
            <input
              type="text"
              value={form.title}
              onChange={(e) => updateForm((prev) => ({ ...prev, title: e.target.value }))}
              aria-label="Judul Form Order Barang"
              className="w-full max-w-md mx-auto text-center font-display text-xl sm:text-2xl font-extrabold tracking-wide text-slate-900 dark:text-white bg-transparent border-b border-transparent hover:border-slate-300 focus:border-[#1B365D] outline-none"
            />
          </div>

          <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 px-1">
            {/* Tanggal Order */}
            <div className="flex flex-wrap items-center gap-2 sm:gap-4 text-sm">
              <span className="font-semibold text-slate-700 dark:text-slate-300 whitespace-nowrap">
                Tanggal Order
              </span>
              <input
                type="text"
                value={form.tanggalOrder}
                onChange={(e) => updateForm((prev) => ({ ...prev, tanggalOrder: e.target.value }))}
                aria-label="Tanggal Order"
                className="px-2.5 py-1 rounded border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-semibold text-slate-900 dark:text-white text-sm min-w-[175px]"
              />
              <button
                type="button"
                onClick={setTodayTanggalOrder}
                className="px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                Hari Ini
              </button>
            </div>

            {/* AMAH kopitown Brand Badge */}
            <div className="flex items-start gap-2 self-end sm:self-auto">
              <div className="text-center leading-none">
                <div className="text-[11px] text-[#993D28] dark:text-amber-400 font-semibold">
                  阿嬤
                </div>
                <div className="font-display text-xl sm:text-2xl font-black tracking-tight text-[#993D28] dark:text-amber-400">
                  {form.brandName}
                </div>
                <div className="text-xs italic font-semibold text-[#993D28] dark:text-amber-300 -mt-0.5">
                  {form.brandSub}
                </div>
              </div>
              <span className="text-xs font-mono-num font-bold text-slate-600 dark:text-slate-300 mt-1">
                {form.brandCode}
              </span>
            </div>
          </div>
        </div>

        {/* Main Order Spreadsheet Table */}
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-xs sm:text-[13px]">
            <thead>
              <tr className="bg-slate-100 dark:bg-slate-800 text-slate-900 dark:text-white">
                <th className="border border-slate-400 dark:border-slate-600 px-2 py-2 text-center w-9">
                  <input
                    type="checkbox"
                    aria-label="Pilih semua baris"
                    checked={form.rows.length > 0 && form.rows.every((r) => r.selected)}
                    onChange={(e) =>
                      updateForm((prev) => ({
                        ...prev,
                        rows: prev.rows.map((r) => ({ ...r, selected: e.target.checked })),
                      }))
                    }
                  />
                </th>
                <th className="border border-slate-400 dark:border-slate-600 px-2 py-2 text-center w-11">
                  No
                </th>
                <th className="border border-slate-400 dark:border-slate-600 px-3 py-2 text-center min-w-[190px]">
                  Nama Barang
                </th>
                <th className="border border-slate-400 dark:border-slate-600 px-2 py-2 text-center w-24">
                  Jumlah
                </th>
                <th className="border border-slate-400 dark:border-slate-600 px-2 py-2 text-center w-32">
                  Unit
                </th>
                <th className="border border-slate-400 dark:border-slate-600 px-3 py-2 text-center min-w-[160px]">
                  Keterangan
                </th>
                <th className="border border-slate-400 dark:border-slate-600 px-2 py-2 text-center w-24">
                  Aksi
                </th>
              </tr>
            </thead>
            <tbody>
              {renderSectionRows('KITCHEN', kitchenRows)}
              <tr>
                <td
                  colSpan={7}
                  className="border border-slate-300 dark:border-slate-700 h-5 bg-white dark:bg-slate-900"
                />
              </tr>
              {renderSectionRows('FLOOR', floorRows)}
            </tbody>
          </table>
        </div>

        {/* Sign-off Footer */}
        <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 pt-3">
          <div className="text-xs text-slate-500 dark:text-slate-400">
            Total dipilih: <strong className="text-slate-800 dark:text-slate-200">{totalActiveCount} item</strong>{' '}
            ({activeKitchenRows.length} Kitchen · {activeFloorRows.length} Floor)
          </div>

          <div className="text-center space-y-3 sm:mr-8">
            <div className="text-xs sm:text-sm text-slate-700 dark:text-slate-300">
              Dipesan Oleh,
            </div>
            <div className="flex items-center justify-center gap-1.5">
              <input
                type="text"
                value={form.dipesanOleh}
                onChange={(e) =>
                  updateForm((prev) => ({ ...prev, dipesanOleh: e.target.value }))
                }
                aria-label="Nama pemesan"
                className="w-40 text-center font-display font-bold text-sm text-slate-900 dark:text-white border-b border-slate-300 dark:border-slate-700 bg-transparent py-1 outline-none focus:border-[#1B365D]"
              />
              <button
                type="button"
                onClick={() => updateForm((prev) => ({ ...prev, dipesanOleh: userId.toUpperCase() }))}
                title={`Isi dengan ${userId}`}
                className="px-2 py-0.5 rounded border border-slate-200 dark:border-slate-700 text-[10px] font-semibold text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                User Saya
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* WhatsApp Preview Card */}
      {totalActiveCount > 0 && (
        <div className="p-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h2 className="font-display text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
              <MessageCircle className="w-4 h-4 text-emerald-600" />
              <span>Pratinjau Pesan Order WhatsApp ({totalActiveCount} item)</span>
            </h2>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleCopyWhatsApp}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 dark:border-slate-700 text-xs font-semibold hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
              >
                {copiedWa ? (
                  <Check className="w-3.5 h-3.5 text-emerald-600" />
                ) : (
                  <Copy className="w-3.5 h-3.5" />
                )}
                <span>{copiedWa ? 'Tersalin!' : 'Salin Teks WA'}</span>
              </button>
              <button
                type="button"
                onClick={handleOpenWhatsAppLink}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold whitespace-nowrap"
              >
                <MessageCircle className="w-3.5 h-3.5" />
                <span>Kirim via WhatsApp</span>
              </button>
            </div>
          </div>
          <pre className="p-3.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-xs font-mono-num whitespace-pre-wrap max-h-56 overflow-y-auto sheet-scroll text-slate-800 dark:text-slate-200">
            {buildWhatsAppMessage()}
          </pre>
        </div>
      )}
    </div>
  );
};
