export type KategoriBarang =
  | 'Prep & Frozen'
  | 'Mie & Kwetiaw'
  | 'Bahan Dry'
  | 'Liquid'
  | 'Lain-lain'
  | 'Item Baru / Tambahan';

export const KATEGORI_LIST: KategoriBarang[] = [
  'Prep & Frozen',
  'Mie & Kwetiaw',
  'Bahan Dry',
  'Liquid',
  'Lain-lain',
  'Item Baru / Tambahan',
];

export const SAT_HITUNG_OPTIONS = [
  'porsi',
  'kg',
  'pcs',
  'Pcs',
  'pack',
  'karton',
  'can',
  'btl',
  'dus',
  'derigen',
  'L',
  'liter',
  'loaf',
] as const;

export const DEFAULT_PREP_UNITS = [
  'pack',
  'pcs',
  'botol',
  'carton',
  'derigen',
  'liter',
  'kg',
  'gram',
  'porsi',
] as const;

export const DEFAULT_MIN_STOK = 5;

export interface MasterItem {
  id: string;
  no: number;
  kategori: KategoriBarang | string;
  namaBarang: string;
  isiPerSat: number;
  satHitung: string;
  satKemasan?: string;
  stokAwal: number;
  masuk: number;
  keluar: number;
  minStok?: number;
  keterangan?: string;
  updatedAt?: string;
}

export type TransactionType =
  | 'MASUK'
  | 'KELUAR'
  | 'PREP'
  | 'EDIT_MASTER'
  | 'TAMBAH_ITEM'
  | 'HAPUS_ITEM'
  | 'SYNC_EXCEL'
  | 'SCAN_OCR'
  | 'ORDER_BARANG'
  | 'LOGIN'
  | 'REGISTER';

export interface ActivityLog {
  id: string;
  timestamp: string;
  userId: string;
  type: TransactionType;
  itemId?: string;
  namaBarang: string;
  kategori?: string;
  packUtuh?: number;
  packKurangCount?: number;
  packKurangIsi?: number;
  totalPackDelta?: number;
  totalGramasiDelta?: number;
  satHitung?: string;
  prepSatuan?: string;
  gramasiTersedia?: number;
  gramasiBelumTersedia?: number;
  keterangan: string;
  viaOcr?: boolean;
}

export interface OnlineUser {
  userId: string;
  role: string;
  connectedAt: string;
  sessions: number;
}

export interface UrgentAlert {
  id: string;
  timestamp: string;
  itemId: string;
  namaBarang: string;
  sisaStok: number;
  satHitung: string;
  totalGramasi: number;
  triggeredBy: string;
  severity: 'empty' | 'negative' | 'low';
  message: string;
}

export type OrderSection = 'KITCHEN' | 'FLOOR';

export interface OrderFormLine {
  id: string;
  section: OrderSection;
  namaBarang: string;
  jumlah: string;
  unit: string;
  keterangan: string;
  selected: boolean;
  masterItemId?: string;
}

export interface OrderFormState {
  title: string;
  brandName: string;
  brandSub: string;
  brandCode: string;
  tanggalOrder: string;
  dipesanOleh: string;
  rows: OrderFormLine[];
  updatedAt?: string;
}

export function createOrderFormFromLowStock(
  items: MasterItem[],
  orderedBy = 'Staff Gudang'
): OrderFormState {
  const todayLabel = new Date().toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric',
  });

  const lowRows: OrderFormLine[] = items
    .filter((item) => computeSisaStok(item) <= getItemMinStok(item))
    .map((item, idx) => {
      const sisa = computeSisaStok(item);
      const minStok = getItemMinStok(item);
      const health = getStockHealthStatus(item);
      const suggested = Math.max(1, Math.ceil(minStok * 2 - sisa));
      const section: OrderSection = item.kategori === 'Lain-lain' ? 'FLOOR' : 'KITCHEN';
      const kem = item.satKemasan || 'pack';

      return {
        id: `ord-low-${item.id}-${idx}`,
        section,
        namaBarang: item.namaBarang,
        jumlah: String(suggested),
        unit: kem,
        keterangan:
          health === 'MINUS'
            ? `Minus (${formatQty(sisa)} ${kem})`
            : health === 'HABIS'
            ? `Habis (0 ${kem})`
            : `Menipis (${formatQty(sisa)} ${kem})`,
        selected: true,
        masterItemId: item.id,
      };
    });

  return {
    title: 'FORM ORDER BARANG',
    brandName: 'MASTER STOK',
    brandSub: 'Gudang Central',
    brandCode: '',
    tanggalOrder: todayLabel,
    dipesanOleh: orderedBy,
    rows: lowRows,
  };
}

export interface UserStockDraftItem {
  localId: string;
  itemId: string;
  fullPacks: number;
  partialPackCount: number;
  partialContent: number;
  totalPackDelta: number;
  totalGramasiDelta: number;
  keterangan: string;
  isPackMismatch?: boolean;
}

export interface UserPrepDraftItem {
  localId: string;
  itemId: string;
  prepSatuan: string;
  gramasiTersedia: number;
  gramasiBelumTersedia: number;
  packDeduction: number;
  keterangan: string;
}

export interface UserPrepWorkspaceDraft {
  divisi?: string;
  tanggalForm?: string;
  namaMenu?: string;
  namaPetugas?: string;
  totalHasilOverride?: string;
  totalPackOverride?: string;
  gramasiPerPackOverride?: string;
  noteForm?: string;
  queue?: UserPrepDraftItem[];
}

export interface UserWorkspaceDraft {
  prep?: UserPrepWorkspaceDraft;
  masukQueue?: UserStockDraftItem[];
  keluarQueue?: UserStockDraftItem[];
  updatedAt?: string;
}

export interface WarehouseState {
  items: MasterItem[];
  history: ActivityLog[];
  prepUnits: string[];
  orderForm?: OrderFormState;
  userDrafts?: Record<string, UserWorkspaceDraft>;
  lastSavedAt: string;
}

export interface AuthUser {
  userId: string;
  role: string;
}

export interface PrepSheetRow {
  namaBahan: string;
  qty: string;
  unit: string;
}

export interface PrepSheetData {
  divisi: string;
  tanggal: string;
  namaMenu: string;
  nama: string;
  rows: PrepSheetRow[];
  totalHasilAkhir: string;
  totalPack: string;
  gramasiPerPack: string;
  note: string;
}

export interface OcrMatchedItem {
  masterItemId: string;
  namaBarang: string;
  detectedText: string;
  rawItemName?: string;
  confidence: 'high' | 'medium' | 'low';
  similarity?: number;
  matchStatus?: 'auto_synced' | 'matched' | 'needs_review';
  autoSynced?: boolean;
  fullPacks: number;
  partialPackCount: number;
  partialContent: number;
  rawPackCount?: number;
  rawTotalContent?: number;
  rawUnit?: string;
  isPackMismatch?: boolean;
  isUnitConverted?: boolean;
  prepAmount: number;
  prepUnit: string;
  keterangan: string;
  suggestedAlternatives?: Array<{
    id: string;
    namaBarang: string;
    similarity: number;
  }>;
}

export type StockHealthStatus = 'MINUS' | 'HABIS' | 'MENIPIS' | 'AMAN';

export function normalizeItemName(name: string): string {
  return name.trim().replace(/\s+/g, ' ').toLowerCase();
}

export function normalizeUserId(raw: string): string {
  return raw.trim().replace(/\s+/g, ' ');
}

export function findDuplicateMasterItem<T extends Pick<MasterItem, 'id' | 'namaBarang'>>(
  items: T[],
  candidateName: string,
  excludeId?: string
): T | undefined {
  const key = normalizeItemName(candidateName);
  if (!key) return undefined;
  return items.find(
    (item) => item.id !== excludeId && normalizeItemName(item.namaBarang) === key
  );
}

export function roundQty(val: number): number {
  return Math.round((val + Number.EPSILON) * 10000) / 10000;
}

export function formatQty(val: number): string {
  const rounded = roundQty(val);
  if (Object.is(rounded, -0)) return '0';
  return Number.isInteger(rounded)
    ? rounded.toLocaleString('id-ID')
    : rounded.toLocaleString('id-ID', { maximumFractionDigits: 4 });
}

export function computeSisaStok(item: Pick<MasterItem, 'stokAwal' | 'masuk' | 'keluar'>): number {
  return roundQty(item.stokAwal + item.masuk - item.keluar);
}

export function computeTotalGramasi(
  item: Pick<MasterItem, 'stokAwal' | 'masuk' | 'keluar' | 'isiPerSat'>
): number {
  return roundQty(computeSisaStok(item) * item.isiPerSat);
}

export function getItemMinStok(item: Pick<MasterItem, 'minStok'>): number {
  return typeof item.minStok === 'number' && Number.isFinite(item.minStok)
    ? item.minStok
    : DEFAULT_MIN_STOK;
}

export function getStockHealthStatus(
  item: Pick<MasterItem, 'stokAwal' | 'masuk' | 'keluar' | 'minStok'>
): StockHealthStatus {
  const sisa = computeSisaStok(item);
  const minStok = getItemMinStok(item);
  if (sisa < 0) return 'MINUS';
  if (sisa === 0) return 'HABIS';
  if (sisa <= minStok) return 'MENIPIS';
  return 'AMAN';
}

export function getStockStatusNote(item: MasterItem): string {
  const status = getStockHealthStatus(item);
  const sisa = computeSisaStok(item);
  const minStok = getItemMinStok(item);
  const autoNote =
    status === 'MINUS'
      ? `Stok Minus (${formatQty(sisa)}) — Segera Order!`
      : status === 'HABIS'
      ? 'Stok Habis (0) — Urgent Order!'
      : status === 'MENIPIS'
      ? `Stok Menipis (≤ ${formatQty(minStok)}) — Perlu Reorder`
      : 'Stok Aman';

  return item.keterangan && item.keterangan.trim()
    ? `${autoNote} · ${item.keterangan.trim()}`
    : autoNote;
}
