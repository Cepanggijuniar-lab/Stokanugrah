import { createInitialMasterItems } from '../data/initialItems';
import {
  ActivityLog,
  AuthUser,
  DEFAULT_PREP_UNITS,
  MasterItem,
  OcrMatchedItem,
  OnlineUser,
  OrderFormLine,
  OrderFormState,
  UrgentAlert,
  UserWorkspaceDraft,
  WarehouseState,
  computeSisaStok,
  computeTotalGramasi,
  createOrderFormFromLowStock,
  findDuplicateMasterItem,
  getItemMinStok,
  normalizeItemName,
  normalizeUserId,
  roundQty,
} from '../types/inventory';
import {
  findBestMasterMatch,
  normalizeQuantityForMasterItem,
  parseTextLinesDeterministic,
} from './stockNormalization';

const LOCAL_ENGINE_DB_KEY = 'msgc_local_engine_db_v1';

interface LocalStoredUser {
  userId: string;
  role: string;
  salt: string;
  passwordHash: string;
  createdAt: string;
}

interface LocalPersistedDatabase {
  users: LocalStoredUser[];
  warehouse: WarehouseState;
}

export interface LocalApiResponse {
  ok: boolean;
  status: number;
  data: Record<string, unknown>;
}

let inMemoryFallbackDb: LocalPersistedDatabase | null = null;

function randomHex(byteLen = 16): string {
  const bytes = new Uint8Array(byteLen);
  if (typeof crypto !== 'undefined' && typeof crypto.getRandomValues === 'function') {
    crypto.getRandomValues(bytes);
  } else {
    for (let i = 0; i < byteLen; i++) {
      bytes[i] = Math.floor(Math.random() * 256);
    }
  }
  return Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
}

function generateId(prefix = 'id'): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return `${prefix}-${crypto.randomUUID()}`;
  }
  return `${prefix}-${Date.now().toString(36)}-${randomHex(6)}`;
}

// Pure-TS salted multi-round digest so password hashing works in every WebView context (including file://)
function computeSaltedDigest(password: string, salt: string): string {
  const input = `${salt}::${password}::msgc_v1`;
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b9;
  let h3 = 0x85ebca6b;
  let h4 = 0xc2b2ae35;
  for (let round = 0; round < 2048; round++) {
    const str = round === 0 ? input : `${h1}:${h2}:${h3}:${h4}:${round}`;
    for (let i = 0; i < str.length; i++) {
      const c = str.charCodeAt(i);
      h1 = Math.imul(h1 ^ c, 0x01000193) >>> 0;
      h2 = Math.imul(h2 ^ ((c << 5) | (c >>> 3)), 0x85ebca6b) >>> 0;
      h3 = Math.imul(h3 + c + round, 0xc2b2ae35) >>> 0;
      h4 = Math.imul(h4 ^ (h1 + h2), 0x27d4eb2f) >>> 0;
    }
  }
  return [h1, h2, h3, h4].map((n) => n.toString(16).padStart(8, '0')).join('');
}

function hashLocalPassword(password: string, salt?: string): { salt: string; passwordHash: string } {
  const usedSalt = salt || randomHex(12);
  return {
    salt: usedSalt,
    passwordHash: computeSaltedDigest(password, usedSalt),
  };
}

function verifyLocalPassword(password: string, user: LocalStoredUser): boolean {
  const candidate = computeSaltedDigest(password, user.salt);
  if (candidate.length !== user.passwordHash.length) return false;
  let diff = 0;
  for (let i = 0; i < candidate.length; i++) {
    diff |= candidate.charCodeAt(i) ^ user.passwordHash.charCodeAt(i);
  }
  return diff === 0;
}

function createInitialLocalDb(): LocalPersistedDatabase {
  const now = new Date().toISOString();
  const demoAccounts: Array<{ userId: string; role: string; password: string }> = [
    { userId: 'admin', role: 'Admin Gudang', password: '1234' },
    { userId: 'staff_gudang', role: 'Staff Gudang', password: '1234' },
    { userId: 'dapur_prep', role: 'Dapur Prep', password: '1234' },
  ];

  const users: LocalStoredUser[] = demoAccounts.map((acc) => {
    const { salt, passwordHash } = hashLocalPassword(acc.password);
    return {
      userId: acc.userId,
      role: acc.role,
      salt,
      passwordHash,
      createdAt: now,
    };
  });

  const initialItems = createInitialMasterItems();
  return {
    users,
    warehouse: {
      items: initialItems,
      history: [],
      prepUnits: [...DEFAULT_PREP_UNITS],
      orderForm: createOrderFormFromLowStock(initialItems, 'admin'),
      userDrafts: {},
      lastSavedAt: now,
    },
  };
}

function loadLocalDb(): LocalPersistedDatabase {
  if (inMemoryFallbackDb) return inMemoryFallbackDb;
  try {
    const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(LOCAL_ENGINE_DB_KEY) : null;
    if (raw) {
      const parsed = JSON.parse(raw) as LocalPersistedDatabase;
      if (parsed && Array.isArray(parsed.users) && Array.isArray(parsed.warehouse?.items)) {
        if (!Array.isArray(parsed.warehouse.prepUnits) || parsed.warehouse.prepUnits.length === 0) {
          parsed.warehouse.prepUnits = [...DEFAULT_PREP_UNITS];
        }
        if (!Array.isArray(parsed.warehouse.history)) {
          parsed.warehouse.history = [];
        }
        if (!parsed.warehouse.orderForm || !Array.isArray(parsed.warehouse.orderForm.rows)) {
          parsed.warehouse.orderForm = createOrderFormFromLowStock(parsed.warehouse.items, 'admin');
        }
        if (!parsed.warehouse.userDrafts || typeof parsed.warehouse.userDrafts !== 'object') {
          parsed.warehouse.userDrafts = {};
        }
        inMemoryFallbackDb = parsed;
        return parsed;
      }
    }
  } catch {
    // ignore storage errors
  }

  const fresh = createInitialLocalDb();
  persistLocalDb(fresh);
  return fresh;
}

function persistLocalDb(db: LocalPersistedDatabase) {
  db.warehouse.lastSavedAt = new Date().toISOString();
  inMemoryFallbackDb = db;
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(LOCAL_ENGINE_DB_KEY, JSON.stringify(db));
    }
  } catch {
    // ignore quota errors
  }
}

const DEFAULT_OPERATOR: AuthUser = {
  userId: 'Gudang Central',
  role: 'Operator Gudang',
};

function renumberItems(items: MasterItem[]): MasterItem[] {
  return items.map((item, idx) => ({ ...item, no: idx + 1 }));
}

function checkUrgentAlertsForItems(items: MasterItem[], triggeredBy: string): UrgentAlert[] {
  const alerts: UrgentAlert[] = [];
  const now = new Date().toISOString();
  for (const item of items) {
    const sisa = computeSisaStok(item);
    const minStok = getItemMinStok(item);
    if (sisa <= minStok) {
      const totalGram = computeTotalGramasi(item);
      const severity: UrgentAlert['severity'] =
        sisa < 0 ? 'negative' : sisa === 0 ? 'empty' : 'low';
      alerts.push({
        id: generateId('alert'),
        timestamp: now,
        itemId: item.id,
        namaBarang: item.namaBarang,
        sisaStok: sisa,
        satHitung: item.satHitung,
        totalGramasi: totalGram,
        triggeredBy,
        severity,
        message:
          sisa < 0
            ? `STOK MINUS (${sisa} / ${totalGram} ${item.satHitung}): ${item.namaBarang}`
            : sisa === 0
            ? `STOK HABIS (0 ${item.satHitung}): ${item.namaBarang}`
            : `STOK MENIPIS (${sisa} sat / ${totalGram} ${item.satHitung}): ${item.namaBarang}`,
      });
    }
  }
  return alerts;
}

function resolveTransactionTimestamp(rawDate?: unknown): string {
  if (typeof rawDate === 'string' && rawDate.trim()) {
    const parsedMs = Date.parse(rawDate.trim());
    if (Number.isFinite(parsedMs)) {
      return new Date(parsedMs).toISOString();
    }
  }
  return new Date().toISOString();
}

interface StockEntryPayload {
  itemId: string;
  fullPacks: number;
  partialPackCount: number;
  partialContent: number;
  keterangan?: string;
  viaOcr?: boolean;
  isPackMismatch?: boolean;
}

interface PrepEntryPayload {
  itemId: string;
  prepSatuan: string;
  gramasiTersedia: number;
  gramasiBelumTersedia?: number;
  packDeduction?: number;
  keterangan?: string;
  viaOcr?: boolean;
}

function applyLocalStockEntries(
  db: LocalPersistedDatabase,
  user: AuthUser,
  direction: 'MASUK' | 'KELUAR',
  entries: StockEntryPayload[],
  transactionDate?: unknown
): { touchedItems: MasterItem[]; newLogs: ActivityLog[]; urgentAlerts: UrgentAlert[] } {
  const touchedItems: MasterItem[] = [];
  const newLogs: ActivityLog[] = [];
  const now = resolveTransactionTimestamp(transactionDate);

  for (const entry of entries) {
    const itemId = String(entry?.itemId || '');
    const fullPacks = Number(entry?.fullPacks || 0);
    const partialPackCount = Number(entry?.partialPackCount || 0);
    const partialContent = Number(entry?.partialContent || 0);
    const keterangan = String(entry?.keterangan || '').trim();
    const viaOcr = Boolean(entry?.viaOcr);
    const isPackMismatch = Boolean(entry?.isPackMismatch);

    if (!itemId) throw new Error('Barang wajib dipilih.');
    if (
      !Number.isFinite(fullPacks) ||
      !Number.isFinite(partialPackCount) ||
      !Number.isFinite(partialContent) ||
      fullPacks < 0 ||
      partialPackCount < 0 ||
      partialContent < 0
    ) {
      throw new Error('Angka jumlah pack / isi tidak boleh negatif.');
    }

    const item = db.warehouse.items.find((i) => i.id === itemId);
    if (!item) throw new Error(`Barang dengan ID ${itemId} tidak ditemukan.`);

    const fullGramasi = fullPacks * item.isiPerSat;
    const totalGramasiDelta = roundQty(fullGramasi + partialContent);
    const packFromPartial = item.isiPerSat > 0 ? partialContent / item.isiPerSat : 0;
    const totalPackDelta = roundQty(fullPacks + packFromPartial);

    if (totalPackDelta <= 0) {
      throw new Error(`Jumlah transaksi untuk ${item.namaBarang} harus lebih dari 0.`);
    }

    if (direction === 'MASUK') {
      item.masuk = roundQty(item.masuk + totalPackDelta);
    } else {
      item.keluar = roundQty(item.keluar + totalPackDelta);
    }

    if (isPackMismatch && partialPackCount > 0) {
      const tag = `[Selisih ${direction === 'MASUK' ? 'Masuk' : 'Keluar'}: ${roundQty(
        fullPacks
      )} pack utuh + ${roundQty(partialPackCount)} pack kurang isi ${roundQty(partialContent)} ${
        item.satHitung
      }]`;
      const cleanedExisting = (item.keterangan || '')
        .replace(/\[Selisih (?:Masuk|Keluar):[^\]]*\]\s*·?\s*/g, '')
        .trim();
      item.keterangan = cleanedExisting ? `${tag} · ${cleanedExisting}` : tag;
    }

    item.updatedAt = now;
    touchedItems.push(item);

    const autoParts: string[] = [];
    if (fullPacks > 0) {
      autoParts.push(`${roundQty(fullPacks)} pack utuh (${roundQty(fullGramasi)} ${item.satHitung})`);
    }
    if (partialPackCount > 0 || partialContent > 0) {
      autoParts.push(
        `${roundQty(partialPackCount || 1)} pack eceran isi ${roundQty(partialContent)} ${
          item.satHitung
        }`
      );
    }
    const composedNote =
      keterangan && keterangan.includes('pack')
        ? keterangan
        : [autoParts.join(' + '), keterangan].filter(Boolean).join(' — ');

    newLogs.push({
      id: generateId('log'),
      timestamp: now,
      userId: user.userId,
      type: direction,
      itemId: item.id,
      namaBarang: item.namaBarang,
      kategori: item.kategori,
      packUtuh: roundQty(fullPacks),
      packKurangCount: roundQty(partialPackCount),
      packKurangIsi: roundQty(partialContent),
      totalPackDelta,
      totalGramasiDelta,
      satHitung: item.satHitung,
      keterangan:
        composedNote || (direction === 'MASUK' ? 'Barang masuk gudang' : 'Barang keluar gudang'),
      viaOcr,
    });
  }

  db.warehouse.history = [...newLogs, ...db.warehouse.history].slice(0, 2000);
  persistLocalDb(db);
  const urgentAlerts = checkUrgentAlertsForItems(touchedItems, user.userId);
  return { touchedItems, newLogs, urgentAlerts };
}

function applyLocalPrepEntries(
  db: LocalPersistedDatabase,
  user: AuthUser,
  entries: PrepEntryPayload[]
): { touchedItems: MasterItem[]; newLogs: ActivityLog[]; urgentAlerts: UrgentAlert[] } {
  const touchedItems: MasterItem[] = [];
  const newLogs: ActivityLog[] = [];
  const now = new Date().toISOString();

  for (const entry of entries) {
    const itemId = String(entry?.itemId || '');
    const prepSatuan = String(entry?.prepSatuan || 'gram').trim();
    const gramasiTersedia = Number(entry?.gramasiTersedia || 0);
    const gramasiBelumTersedia = Number(entry?.gramasiBelumTersedia || 0);
    const packDeductionOverride =
      entry?.packDeduction !== undefined && entry?.packDeduction !== null
        ? Number(entry.packDeduction)
        : null;
    const keterangan = String(entry?.keterangan || '').trim();
    const viaOcr = Boolean(entry?.viaOcr);

    if (!itemId) throw new Error('Nama Barang wajib dipilih.');
    if (!Number.isFinite(gramasiTersedia) || gramasiTersedia <= 0) {
      throw new Error('Gramasi Tersedia harus lebih besar dari 0.');
    }
    if (!Number.isFinite(gramasiBelumTersedia) || gramasiBelumTersedia < 0) {
      throw new Error('Gramasi Belum Tersedia tidak boleh negatif.');
    }

    const item = db.warehouse.items.find((i) => i.id === itemId);
    if (!item) throw new Error(`Barang dengan ID ${itemId} tidak ditemukan.`);

    let packDeduction = 0;
    if (
      packDeductionOverride !== null &&
      Number.isFinite(packDeductionOverride) &&
      packDeductionOverride > 0
    ) {
      packDeduction = roundQty(packDeductionOverride);
    } else {
      const u = prepSatuan.toLowerCase();
      const itemUnit = item.satHitung.toLowerCase();
      if (u === 'pack' || u === 'carton' || u === 'karton' || u === 'dus') {
        packDeduction = roundQty(gramasiTersedia);
      } else if (u === 'gram' && itemUnit === 'kg') {
        packDeduction = roundQty(gramasiTersedia / 1000 / (item.isiPerSat || 1));
      } else {
        packDeduction = roundQty(gramasiTersedia / (item.isiPerSat || 1));
      }
    }

    const gramasiDelta = roundQty(packDeduction * item.isiPerSat);
    item.keluar = roundQty(item.keluar + packDeduction);
    item.updatedAt = now;
    touchedItems.push(item);

    if (prepSatuan && !db.warehouse.prepUnits.includes(prepSatuan)) {
      db.warehouse.prepUnits.push(prepSatuan);
    }

    const detailParts = [
      `[PREP] Tersedia: ${gramasiTersedia} ${prepSatuan}`,
      gramasiBelumTersedia > 0 ? `Belum Tersedia: ${gramasiBelumTersedia} ${prepSatuan}` : '',
      keterangan,
    ].filter(Boolean);

    newLogs.push({
      id: generateId('log'),
      timestamp: now,
      userId: user.userId,
      type: 'PREP',
      itemId: item.id,
      namaBarang: item.namaBarang,
      kategori: item.kategori,
      totalPackDelta: packDeduction,
      totalGramasiDelta: gramasiDelta,
      satHitung: item.satHitung,
      prepSatuan,
      gramasiTersedia,
      gramasiBelumTersedia,
      keterangan: detailParts.join(' · '),
      viaOcr,
    });
  }

  db.warehouse.history = [...newLogs, ...db.warehouse.history].slice(0, 2000);
  persistLocalDb(db);
  const urgentAlerts = checkUrgentAlertsForItems(touchedItems, user.userId);
  return { touchedItems, newLogs, urgentAlerts };
}

export async function handleLocalApiRequest(
  rawPath: string,
  method: string,
  rawBody?: unknown,
  operatorId?: string
): Promise<LocalApiResponse> {
  const db = loadLocalDb();
  const cleanPath = rawPath.split('?')[0];
  const body = (rawBody && typeof rawBody === 'object' ? rawBody : {}) as Record<string, unknown>;
  const upperMethod = method.toUpperCase();
  const cleanOp = normalizeUserId(operatorId || '').slice(0, 40);
  const user: AuthUser = cleanOp
    ? { userId: cleanOp, role: 'Operator Gudang' }
    : DEFAULT_OPERATOR;

  if (cleanPath === '/api/health' && upperMethod === 'GET') {
    return {
      ok: true,
      status: 200,
      data: { ok: true, localMode: true, time: new Date().toISOString() },
    };
  }

  if (cleanPath === '/api/state' && upperMethod === 'GET') {
    const onlineUsers: OnlineUser[] = [
      {
        userId: user.userId,
        role: user.role,
        connectedAt: new Date().toISOString(),
        sessions: 1,
      },
    ];
    return {
      ok: true,
      status: 200,
      data: {
        warehouse: db.warehouse,
        onlineUsers,
        registeredUsers: db.users.map((u) => ({ userId: u.userId, role: u.role })),
      },
    };
  }

  if (cleanPath === '/api/drafts' && upperMethod === 'PUT') {
    if (!db.warehouse.userDrafts || typeof db.warehouse.userDrafts !== 'object') {
      db.warehouse.userDrafts = {};
    }
    const prevDraft: UserWorkspaceDraft = db.warehouse.userDrafts[user.userId] || {};
    const nextDraft: UserWorkspaceDraft = {
      ...prevDraft,
      updatedAt: new Date().toISOString(),
    };
    if (body.prep !== undefined && typeof body.prep === 'object' && body.prep !== null) {
      nextDraft.prep = body.prep as UserWorkspaceDraft['prep'];
    }
    if (Array.isArray(body.masukQueue)) {
      nextDraft.masukQueue = body.masukQueue as UserWorkspaceDraft['masukQueue'];
    }
    if (Array.isArray(body.keluarQueue)) {
      nextDraft.keluarQueue = body.keluarQueue as UserWorkspaceDraft['keluarQueue'];
    }
    db.warehouse.userDrafts[user.userId] = nextDraft;
    persistLocalDb(db);
    return {
      ok: true,
      status: 200,
      data: { ok: true, lastSavedAt: db.warehouse.lastSavedAt, draft: nextDraft },
    };
  }

  if (cleanPath === '/api/warehouse/restore-snapshot' && upperMethod === 'POST') {
    if (db.warehouse.history.length > 0) {
      return {
        ok: false,
        status: 409,
        data: { error: 'Data transaksi sudah terisi sehingga tidak perlu pemulihan snapshot.' },
      };
    }
    const snap = body.warehouse as Partial<WarehouseState> | undefined;
    if (!snap || !Array.isArray(snap.items) || snap.items.length === 0) {
      return { ok: false, status: 400, data: { error: 'Snapshot data tidak valid.' } };
    }
    db.warehouse.items = renumberItems(snap.items.slice(0, 2000) as MasterItem[]);
    if (Array.isArray(snap.history)) db.warehouse.history = snap.history.slice(0, 2000);
    if (Array.isArray(snap.prepUnits) && snap.prepUnits.length > 0) {
      db.warehouse.prepUnits = snap.prepUnits.slice(0, 40);
    }
    if (snap.orderForm && Array.isArray(snap.orderForm.rows)) {
      db.warehouse.orderForm = snap.orderForm;
    }
    persistLocalDb(db);
    return { ok: true, status: 200, data: { warehouse: db.warehouse } };
  }

  if (cleanPath === '/api/wps/sync-file' && upperMethod === 'POST') {
    const docKey = String(body.docKey || '').trim().toLowerCase();
    const format = body.format === 'xlsx' ? 'xlsx' : 'xls';
    return {
      ok: true,
      status: 200,
      data: {
        ok: true,
        localMode: true,
        docKey,
        fileName: `${docKey.toUpperCase()}_WPS.${format}`,
        updatedAt: new Date().toISOString(),
      },
    };
  }

  if (cleanPath === '/api/transactions/stock' && upperMethod === 'POST') {
    const direction = body.direction === 'KELUAR' ? 'KELUAR' : 'MASUK';
    const entries = (Array.isArray(body.entries) ? body.entries : [body]) as StockEntryPayload[];
    if (entries.length === 0) {
      return { ok: false, status: 400, data: { error: 'Tidak ada data transaksi yang dikirim.' } };
    }
    try {
      const { newLogs, urgentAlerts } = applyLocalStockEntries(
        db,
        user,
        direction,
        entries,
        body.transactionDate
      );
      return { ok: true, status: 200, data: { warehouse: db.warehouse, logs: newLogs, urgentAlerts } };
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal menyimpan transaksi stok.';
      return { ok: false, status: 400, data: { error: msg } };
    }
  }

  if (cleanPath === '/api/transactions/prep' && upperMethod === 'POST') {
    const entries = (Array.isArray(body.entries) ? body.entries : [body]) as PrepEntryPayload[];
    if (entries.length === 0) {
      return { ok: false, status: 400, data: { error: 'Tidak ada data prep yang dikirim.' } };
    }
    try {
      const { newLogs, urgentAlerts } = applyLocalPrepEntries(db, user, entries);
      return { ok: true, status: 200, data: { warehouse: db.warehouse, logs: newLogs, urgentAlerts } };
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal menyimpan data prep.';
      return { ok: false, status: 400, data: { error: msg } };
    }
  }

  if (cleanPath === '/api/prep-units' && upperMethod === 'POST') {
    const unit = String(body.unit || '').trim();
    if (!unit || unit.length > 24) {
      return { ok: false, status: 400, data: { error: 'Nama satuan harus 1-24 karakter.' } };
    }
    if (!db.warehouse.prepUnits.some((u) => u.toLowerCase() === unit.toLowerCase())) {
      db.warehouse.prepUnits.push(unit);
      persistLocalDb(db);
    }
    return { ok: true, status: 200, data: { prepUnits: db.warehouse.prepUnits } };
  }

  if (cleanPath === '/api/master/items' && upperMethod === 'POST') {
    const kategori = String(body.kategori || 'Item Baru / Tambahan').trim();
    const namaBarang = String(body.namaBarang || '').trim();
    const isiPerSat = Number(body.isiPerSat || 1);
    const satHitung = String(body.satHitung || 'pack').trim();
    const stokAwal = Number(body.stokAwal || 0);
    const minStok =
      body.minStok !== undefined && Number.isFinite(Number(body.minStok))
        ? Math.max(0, roundQty(Number(body.minStok)))
        : 5;
    const keterangan = String(body.keterangan || '').trim();

    if (!namaBarang) {
      return { ok: false, status: 400, data: { error: 'Nama barang wajib diisi.' } };
    }
    const existingDup = findDuplicateMasterItem(db.warehouse.items, namaBarang);
    if (existingDup) {
      return {
        ok: false,
        status: 409,
        data: {
          error: `Item "${existingDup.namaBarang}" sudah ada di Master Stok (Baris #${existingDup.no}). Tidak dapat menambahkan item dengan nama yang sama.`,
        },
      };
    }
    if (!Number.isFinite(isiPerSat) || isiPerSat <= 0) {
      return { ok: false, status: 400, data: { error: 'ISI / SAT harus angka lebih dari 0.' } };
    }
    if (!Number.isFinite(stokAwal) || stokAwal < 0) {
      return { ok: false, status: 400, data: { error: 'Stok awal tidak boleh negatif.' } };
    }

    const now = new Date().toISOString();
    const newItem: MasterItem = {
      id: generateId('item'),
      no: db.warehouse.items.length + 1,
      kategori,
      namaBarang,
      isiPerSat: roundQty(isiPerSat),
      satHitung,
      stokAwal: roundQty(stokAwal),
      masuk: 0,
      keluar: 0,
      minStok,
      keterangan,
      updatedAt: now,
    };
    db.warehouse.items.push(newItem);
    db.warehouse.items = renumberItems(db.warehouse.items);

    const log: ActivityLog = {
      id: generateId('log'),
      timestamp: now,
      userId: user.userId,
      type: 'TAMBAH_ITEM',
      itemId: newItem.id,
      namaBarang: newItem.namaBarang,
      kategori: newItem.kategori,
      satHitung: newItem.satHitung,
      keterangan: `Tambah master barang baru (${newItem.isiPerSat} ${newItem.satHitung}, stok awal ${newItem.stokAwal})`,
    };
    db.warehouse.history = [log, ...db.warehouse.history].slice(0, 2000);
    persistLocalDb(db);

    const urgentAlerts = checkUrgentAlertsForItems([newItem], user.userId);
    return {
      ok: true,
      status: 201,
      data: { warehouse: db.warehouse, item: newItem, urgentAlerts },
    };
  }

  if (cleanPath.startsWith('/api/master/items/')) {
    const itemId = decodeURIComponent(cleanPath.slice('/api/master/items/'.length));
    if (upperMethod === 'PATCH') {
      const item = db.warehouse.items.find((i) => i.id === itemId);
      if (!item) {
        return { ok: false, status: 404, data: { error: 'Barang tidak ditemukan.' } };
      }
      const changes: string[] = [];
      if (body.kategori !== undefined && body.kategori !== item.kategori) {
        changes.push(`Kategori: ${item.kategori} → ${String(body.kategori)}`);
        item.kategori = String(body.kategori).trim();
      }
      if (body.namaBarang !== undefined) {
        const nextName = String(body.namaBarang).trim();
        if (!nextName) return { ok: false, status: 400, data: { error: 'Nama barang wajib diisi.' } };
        const dup = findDuplicateMasterItem(db.warehouse.items, nextName, item.id);
        if (dup) {
          return {
            ok: false,
            status: 409,
            data: {
              error: `Item "${dup.namaBarang}" sudah ada di Master Stok (Baris #${dup.no}). Gunakan nama yang berbeda.`,
            },
          };
        }
        if (nextName !== item.namaBarang) {
          changes.push(`Nama: ${item.namaBarang} → ${nextName}`);
          item.namaBarang = nextName;
        }
      }
      if (body.isiPerSat !== undefined) {
        const val = Number(body.isiPerSat);
        if (!Number.isFinite(val) || val <= 0) {
          return { ok: false, status: 400, data: { error: 'ISI / SAT harus lebih dari 0.' } };
        }
        if (val !== item.isiPerSat) {
          changes.push(`ISI/SAT: ${item.isiPerSat} → ${val}`);
          item.isiPerSat = roundQty(val);
        }
      }
      if (body.satHitung !== undefined && String(body.satHitung).trim() !== item.satHitung) {
        changes.push(`Satuan: ${item.satHitung} → ${String(body.satHitung)}`);
        item.satHitung = String(body.satHitung).trim();
      }
      if (body.stokAwal !== undefined) {
        const val = Number(body.stokAwal);
        if (!Number.isFinite(val)) return { ok: false, status: 400, data: { error: 'Stok Awal tidak valid.' } };
        if (val !== item.stokAwal) {
          changes.push(`Stok Awal: ${item.stokAwal} → ${val}`);
          item.stokAwal = roundQty(val);
        }
      }
      if (body.masuk !== undefined) {
        const val = Number(body.masuk);
        if (!Number.isFinite(val) || val < 0) return { ok: false, status: 400, data: { error: 'Masuk tidak valid.' } };
        if (val !== item.masuk) {
          changes.push(`Masuk: ${item.masuk} → ${val}`);
          item.masuk = roundQty(val);
        }
      }
      if (body.keluar !== undefined) {
        const val = Number(body.keluar);
        if (!Number.isFinite(val) || val < 0) return { ok: false, status: 400, data: { error: 'Keluar tidak valid.' } };
        if (val !== item.keluar) {
          changes.push(`Keluar: ${item.keluar} → ${val}`);
          item.keluar = roundQty(val);
        }
      }
      if (body.minStok !== undefined) {
        const val = Number(body.minStok);
        if (!Number.isFinite(val) || val < 0) {
          return { ok: false, status: 400, data: { error: 'Batas minimal stok tidak valid.' } };
        }
        if (val !== getItemMinStok(item)) {
          changes.push(`Min Stok: ${getItemMinStok(item)} → ${val}`);
          item.minStok = roundQty(val);
        }
      }
      if (body.keterangan !== undefined) {
        const text = String(body.keterangan).trim();
        if (text !== (item.keterangan || '')) {
          changes.push('Keterangan diperbarui');
          item.keterangan = text;
        }
      }

      const now = new Date().toISOString();
      item.updatedAt = now;
      if (changes.length > 0) {
        const editLog: ActivityLog = {
          id: generateId('log'),
          timestamp: now,
          userId: user.userId,
          type: 'EDIT_MASTER',
          itemId: item.id,
          namaBarang: item.namaBarang,
          kategori: item.kategori,
          satHitung: item.satHitung,
          keterangan: `Edit Master: ${changes.join(', ')}`,
        };
        db.warehouse.history = [editLog, ...db.warehouse.history].slice(0, 2000);
      }
      persistLocalDb(db);
      const urgentAlerts = checkUrgentAlertsForItems([item], user.userId);
      return { ok: true, status: 200, data: { warehouse: db.warehouse, item, urgentAlerts } };
    }

    if (upperMethod === 'DELETE') {
      const idx = db.warehouse.items.findIndex((i) => i.id === itemId);
      if (idx === -1) return { ok: false, status: 404, data: { error: 'Barang tidak ditemukan.' } };
      const [removed] = db.warehouse.items.splice(idx, 1);
      db.warehouse.items = renumberItems(db.warehouse.items);
      const deleteLog: ActivityLog = {
        id: generateId('log'),
        timestamp: new Date().toISOString(),
        userId: user.userId,
        type: 'HAPUS_ITEM',
        itemId: removed.id,
        namaBarang: removed.namaBarang,
        kategori: removed.kategori,
        keterangan: 'Menghapus barang dari Master Stok',
      };
      db.warehouse.history = [deleteLog, ...db.warehouse.history].slice(0, 2000);
      persistLocalDb(db);
      return { ok: true, status: 200, data: { warehouse: db.warehouse } };
    }
  }

  if (cleanPath === '/api/master/sync-excel' && upperMethod === 'POST') {
    const rows = Array.isArray(body.rows) ? (body.rows as Array<Record<string, unknown>>) : [];
    const fileName = String(body.fileName || 'master-stok.xlsx');
    if (rows.length === 0) {
      return {
        ok: false,
        status: 400,
        data: { error: 'Tidak ada baris valid yang ditemukan pada file Excel/WPS.' },
      };
    }

    const now = new Date().toISOString();
    let updatedCount = 0;
    let addedCount = 0;

    for (const row of rows) {
      const namaBarang = String(row?.namaBarang || '').trim();
      if (!namaBarang || namaBarang.toUpperCase().includes('TOTAL KESELURUHAN')) continue;

      const kategori = String(row?.kategori || 'Item Baru / Tambahan').trim();
      const isiPerSat = Number(row?.isiPerSat) > 0 ? roundQty(Number(row.isiPerSat)) : 1;
      const satHitung = String(row?.satHitung || 'pack').trim();
      const stokAwal = Number.isFinite(Number(row?.stokAwal)) ? roundQty(Number(row.stokAwal)) : 0;
      const masuk = Number.isFinite(Number(row?.masuk)) ? roundQty(Number(row.masuk)) : 0;
      const keluar = Number.isFinite(Number(row?.keluar)) ? roundQty(Number(row.keluar)) : 0;
      const minStok =
        row?.minStok !== undefined && Number.isFinite(Number(row.minStok))
          ? Math.max(0, roundQty(Number(row.minStok)))
          : undefined;
      const keterangan =
        row?.keterangan !== undefined ? String(row.keterangan || '').trim() : undefined;
      const no = Number(row?.no);

      const normName = normalizeItemName(namaBarang);
      let existing = Number.isFinite(no)
        ? db.warehouse.items.find((i) => i.no === no && normalizeItemName(i.namaBarang) === normName)
        : undefined;
      if (!existing) {
        existing = db.warehouse.items.find(
          (i) =>
            normalizeItemName(i.namaBarang) === normName &&
            i.satHitung.toLowerCase() === satHitung.toLowerCase()
        );
      }
      if (!existing) {
        existing = db.warehouse.items.find((i) => normalizeItemName(i.namaBarang) === normName);
      }

      if (existing) {
        existing.kategori = kategori;
        existing.isiPerSat = isiPerSat;
        existing.satHitung = satHitung;
        existing.stokAwal = stokAwal;
        existing.masuk = masuk;
        existing.keluar = keluar;
        if (minStok !== undefined) existing.minStok = minStok;
        if (keterangan !== undefined) existing.keterangan = keterangan;
        existing.updatedAt = now;
        updatedCount += 1;
      } else {
        db.warehouse.items.push({
          id: generateId('item'),
          no: db.warehouse.items.length + 1,
          kategori,
          namaBarang,
          isiPerSat,
          satHitung,
          stokAwal,
          masuk,
          keluar,
          minStok: minStok ?? 5,
          keterangan: keterangan ?? '',
          updatedAt: now,
        });
        addedCount += 1;
      }
    }

    db.warehouse.items = renumberItems(db.warehouse.items);
    const syncLog: ActivityLog = {
      id: generateId('log'),
      timestamp: now,
      userId: user.userId,
      type: 'SYNC_EXCEL',
      namaBarang: fileName,
      keterangan: `Sinkronisasi WPS/Excel (${fileName}): ${updatedCount} diperbarui, ${addedCount} ditambahkan`,
    };
    db.warehouse.history = [syncLog, ...db.warehouse.history].slice(0, 2000);
    persistLocalDb(db);
    const urgentAlerts = checkUrgentAlertsForItems(db.warehouse.items, user.userId);
    return {
      ok: true,
      status: 200,
      data: { warehouse: db.warehouse, updatedCount, addedCount, urgentAlerts },
    };
  }

  if (cleanPath === '/api/orders/form' && upperMethod === 'PUT') {
    const rawRows = Array.isArray(body.rows) ? (body.rows as Array<Record<string, unknown>>) : [];
    const sanitizedRows: OrderFormLine[] = rawRows.slice(0, 500).map((r, idx) => ({
      id: String(r?.id || `ord-${Date.now()}-${idx}`).slice(0, 80),
      section: r?.section === 'FLOOR' ? 'FLOOR' : 'KITCHEN',
      namaBarang: String(r?.namaBarang || '').slice(0, 120),
      jumlah: String(r?.jumlah ?? '').slice(0, 40),
      unit: String(r?.unit ?? '').slice(0, 40),
      keterangan: String(r?.keterangan ?? '').slice(0, 120),
      selected: r?.selected !== false,
      masterItemId: r?.masterItemId ? String(r.masterItemId).slice(0, 80) : undefined,
    }));

    const nextForm: OrderFormState = {
      title: String(body.title || 'FORM ORDER BARANG').trim().slice(0, 80) || 'FORM ORDER BARANG',
      brandName: String(body.brandName ?? 'AMAH').trim().slice(0, 40),
      brandSub: String(body.brandSub ?? 'kopitown').trim().slice(0, 40),
      brandCode: String(body.brandCode ?? '26').trim().slice(0, 20),
      tanggalOrder: String(body.tanggalOrder ?? '').trim().slice(0, 60),
      dipesanOleh: String(body.dipesanOleh ?? '').trim().slice(0, 60),
      rows: sanitizedRows,
      updatedAt: new Date().toISOString(),
    };
    db.warehouse.orderForm = nextForm;
    persistLocalDb(db);
    return { ok: true, status: 200, data: { warehouse: db.warehouse, orderForm: nextForm } };
  }

  if (cleanPath === '/api/orders/log' && upperMethod === 'POST') {
    const poNumber = String(body.poNumber || 'PO').trim();
    const format = String(body.format || 'PO').trim();
    const itemCount = Number(body.itemCount || 0);
    const summary = String(body.summary || '').trim();
    const log: ActivityLog = {
      id: generateId('log'),
      timestamp: new Date().toISOString(),
      userId: user.userId,
      type: 'ORDER_BARANG',
      namaBarang: `${poNumber} (${itemCount} item)`,
      keterangan: summary || `Membuat / Ekspor Order Barang (${format})`,
    };
    db.warehouse.history = [log, ...db.warehouse.history].slice(0, 2000);
    persistLocalDb(db);
    return { ok: true, status: 200, data: { warehouse: db.warehouse, log } };
  }

  if (cleanPath === '/api/ocr/scan' && upperMethod === 'POST') {
    const imageBase64 = String(body.imageBase64 || '');
    const textInput = String(body.textInput || '').trim();
    const rawMode = String(body.targetMode || 'MASUK').toUpperCase();
    const targetMode: 'MASUK' | 'KELUAR' | 'PREP' =
      rawMode === 'KELUAR' ? 'KELUAR' : rawMode === 'PREP' ? 'PREP' : 'MASUK';
    const autoSync = body.autoSync !== false;

    if (!imageBase64 && !textInput) {
      return {
        ok: false,
        status: 400,
        data: { error: 'Gambar nota/catatan atau salinan teks wajib diisi.' },
      };
    }

    if (imageBase64 && !textInput) {
      return {
        ok: false,
        status: 503,
        data: {
          error:
            'Scan foto otomatis memerlukan koneksi ke server AI. Gunakan tab "Salin Teks / Catatan WA" saat berjalan di mode lokal offline.',
        },
      };
    }

    const extractedLines = parseTextLinesDeterministic(textInput);
    const matchedItems: OcrMatchedItem[] = [];
    const stockAutoQueue: StockEntryPayload[] = [];
    const prepAutoQueue: PrepEntryPayload[] = [];

    for (const line of extractedLines) {
      const rawItemName = String(line.rawItemName || line.detectedText || '').trim();
      if (!rawItemName) continue;

      const matchResult = findBestMasterMatch(rawItemName, db.warehouse.items);
      const best = matchResult.bestItem;
      const similarity = matchResult.similarity;
      const isMatch70Plus = Boolean(best && similarity >= 70);

      const rawPackCount = Math.max(0, Number(line.rawPackCount) || 0);
      const rawTotalContent = Math.max(0, Number(line.rawTotalContent) || 0);
      const rawUnit = String(line.rawUnit || '').trim();
      const extraNote = String(line.keterangan || '').trim();

      if (best && isMatch70Plus) {
        const norm = normalizeQuantityForMasterItem({
          item: best,
          packCount: rawPackCount,
          totalContent: rawTotalContent,
          inputUnit: rawUnit,
        });
        const confidence: 'high' | 'medium' = similarity >= 85 ? 'high' : 'medium';
        const composedNote = [norm.autoNote, extraNote].filter(Boolean).join(' · ');
        const canAutoSyncStock =
          autoSync && (targetMode === 'MASUK' || targetMode === 'KELUAR') && norm.totalPackDelta > 0;
        const canAutoSyncPrep =
          autoSync && targetMode === 'PREP' && (norm.totalGramasiDelta || rawPackCount) > 0;

        if (canAutoSyncStock) {
          stockAutoQueue.push({
            itemId: best.id,
            fullPacks: norm.fullPacks,
            partialPackCount: norm.partialPackCount,
            partialContent: norm.partialContent,
            keterangan: composedNote || `Salinan Teks: ${line.detectedText}`,
            viaOcr: true,
            isPackMismatch: norm.isPackMismatch,
          });
        } else if (canAutoSyncPrep) {
          prepAutoQueue.push({
            itemId: best.id,
            prepSatuan: rawUnit || best.satHitung || 'pack',
            gramasiTersedia: norm.totalGramasiDelta || norm.fullPacks || 1,
            gramasiBelumTersedia: 0,
            keterangan: composedNote || `Salinan Teks: ${line.detectedText}`,
            viaOcr: true,
          });
        }

        matchedItems.push({
          masterItemId: best.id,
          namaBarang: best.namaBarang,
          detectedText: line.detectedText || rawItemName,
          rawItemName,
          confidence,
          similarity,
          matchStatus: canAutoSyncStock || canAutoSyncPrep ? 'auto_synced' : 'matched',
          autoSynced: canAutoSyncStock || canAutoSyncPrep,
          fullPacks: norm.fullPacks,
          partialPackCount: norm.partialPackCount,
          partialContent: norm.partialContent,
          rawPackCount,
          rawTotalContent,
          rawUnit: rawUnit || best.satHitung,
          isPackMismatch: norm.isPackMismatch,
          isUnitConverted: norm.isUnitConverted,
          prepAmount: Math.max(0, norm.totalGramasiDelta || norm.fullPacks || 0),
          prepUnit: rawUnit || best.satHitung || 'pack',
          keterangan: composedNote || `Cocok ${similarity}% (${line.detectedText})`,
          suggestedAlternatives: matchResult.topAlternatives,
        });
      } else {
        const fallbackMaster = best || db.warehouse.items[0];
        const norm = fallbackMaster
          ? normalizeQuantityForMasterItem({
              item: fallbackMaster,
              packCount: rawPackCount,
              totalContent: rawTotalContent,
              inputUnit: rawUnit,
            })
          : {
              fullPacks: rawPackCount,
              partialPackCount: 0,
              partialContent: rawTotalContent,
              totalPackDelta: rawPackCount,
              totalGramasiDelta: rawTotalContent,
              isPackMismatch: false,
              isUnitConverted: false,
              autoNote: '',
            };
        const closestInfo = best ? `${best.namaBarang} (${similarity}%)` : 'tidak ada';
        const diffNote = `Nama "${rawItemName}" berbeda dengan Master (${similarity}% · terdekat: ${closestInfo}). Silakan ubah nama, pilih item Master, atau tambah item baru.`;

        matchedItems.push({
          masterItemId: fallbackMaster ? fallbackMaster.id : '',
          namaBarang: fallbackMaster ? fallbackMaster.namaBarang : rawItemName,
          detectedText: line.detectedText || rawItemName,
          rawItemName,
          confidence: 'low',
          similarity,
          matchStatus: 'needs_review',
          autoSynced: false,
          fullPacks: norm.fullPacks,
          partialPackCount: norm.partialPackCount,
          partialContent: norm.partialContent,
          rawPackCount,
          rawTotalContent,
          rawUnit,
          isPackMismatch: norm.isPackMismatch,
          isUnitConverted: norm.isUnitConverted,
          prepAmount: Math.max(0, rawTotalContent || rawPackCount || 0),
          prepUnit: rawUnit || fallbackMaster?.satHitung || 'pack',
          keterangan: [diffNote, extraNote].filter(Boolean).join(' · '),
          suggestedAlternatives: matchResult.topAlternatives,
        });
      }
    }

    let urgentAlerts: UrgentAlert[] = [];
    if (stockAutoQueue.length > 0 && (targetMode === 'MASUK' || targetMode === 'KELUAR')) {
      urgentAlerts = applyLocalStockEntries(db, user, targetMode, stockAutoQueue).urgentAlerts;
    } else if (prepAutoQueue.length > 0 && targetMode === 'PREP') {
      urgentAlerts = applyLocalPrepEntries(db, user, prepAutoQueue).urgentAlerts;
    }

    const autoSyncedCount = matchedItems.filter((m) => m.autoSynced).length;
    const reviewCount = matchedItems.filter((m) => m.matchStatus === 'needs_review').length;

    const scanLog: ActivityLog = {
      id: generateId('log'),
      timestamp: new Date().toISOString(),
      userId: user.userId,
      type: 'SCAN_OCR',
      namaBarang: `${matchedItems.length} item (${autoSyncedCount} auto-sinkron, ${reviewCount} review)`,
      keterangan: `Salinan Teks (${targetMode}): ${
        matchedItems.map((v) => `${v.rawItemName || v.namaBarang} [${v.similarity ?? 0}%]`).join(', ') ||
        'Tidak ada item terdeteksi'
      }`,
      viaOcr: true,
    };
    db.warehouse.history = [scanLog, ...db.warehouse.history].slice(0, 2000);
    persistLocalDb(db);

    return {
      ok: true,
      status: 200,
      data: {
        rawText: textInput,
        matchedItems,
        autoSyncedCount,
        reviewCount,
        urgentAlerts,
        warehouse: db.warehouse,
      },
    };
  }

  return { ok: false, status: 404, data: { error: 'Endpoint tidak ditemukan.' } };
}
