import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { GoogleGenAI, Type } from '@google/genai';
import dotenv from 'dotenv';
import express, { NextFunction, Request, Response } from 'express';
import { createServer as createViteServer } from 'vite';
import { WebSocket, WebSocketServer } from 'ws';
import { createInitialMasterItems } from './src/data/initialItems';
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
} from './src/types/inventory';
import {
  findBestMasterMatch,
  normalizeQuantityForMasterItem,
  parseTextLinesDeterministic,
} from './src/utils/stockNormalization';

dotenv.config();

const PORT = Number(process.env.PORT || 3000);
const DATA_DIR = path.resolve(process.cwd(), 'data');
const WPS_DIR = path.resolve(DATA_DIR, 'wps');
const DB_FILE = path.join(DATA_DIR, 'warehouse-db.json');

interface StoredUser {
  userId: string;
  role: string;
  salt: string;
  passwordHash: string;
  createdAt: string;
}

interface PersistedDatabase {
  users: StoredUser[];
  warehouse: WarehouseState;
}

function hashPassword(password: string, salt?: string): { salt: string; passwordHash: string } {
  const usedSalt = salt || crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(password, usedSalt, 64).toString('hex');
  return { salt: usedSalt, passwordHash: derived };
}

function verifyPassword(password: string, user: StoredUser): boolean {
  const derived = crypto.scryptSync(password, user.salt, 64);
  const storedBuf = Buffer.from(user.passwordHash, 'hex');
  if (derived.length !== storedBuf.length) return false;
  return crypto.timingSafeEqual(derived, storedBuf);
}

function createInitialDatabase(): PersistedDatabase {
  const now = new Date().toISOString();
  const demoAccounts: Array<{ userId: string; role: string; password: string }> = [
    { userId: 'admin', role: 'Admin Gudang', password: '1234' },
    { userId: 'staff_gudang', role: 'Staff Gudang', password: '1234' },
    { userId: 'dapur_prep', role: 'Dapur Prep', password: '1234' },
  ];

  const users: StoredUser[] = demoAccounts.map((acc) => {
    const { salt, passwordHash } = hashPassword(acc.password);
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

function loadDatabase(): PersistedDatabase {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  if (!fs.existsSync(DB_FILE)) {
    const fresh = createInitialDatabase();
    fs.writeFileSync(DB_FILE, JSON.stringify(fresh, null, 2), 'utf8');
    return fresh;
  }
  try {
    const raw = fs.readFileSync(DB_FILE, 'utf8');
    const parsed = JSON.parse(raw) as PersistedDatabase;
    if (!parsed.users || !Array.isArray(parsed.users) || !parsed.warehouse?.items) {
      throw new Error('Invalid DB structure');
    }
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
    return parsed;
  } catch {
    const fresh = createInitialDatabase();
    fs.writeFileSync(DB_FILE, JSON.stringify(fresh, null, 2), 'utf8');
    return fresh;
  }
}

let db: PersistedDatabase = loadDatabase();

function persistDatabase() {
  db.warehouse.lastSavedAt = new Date().toISOString();
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  const tmpFile = `${DB_FILE}.tmp`;
  fs.writeFileSync(tmpFile, JSON.stringify(db, null, 2), 'utf8');
  fs.renameSync(tmpFile, DB_FILE);
}

interface AuthedRequest extends Request {
  authUser?: AuthUser;
}

function isAllowedCorsOrigin(req: Request, origin: string): boolean {
  if (!origin) return false;
  if (origin === 'null') return true;
  const host = String(req.headers['x-forwarded-host'] || req.headers.host || '')
    .split(',')[0]
    .trim()
    .toLowerCase();

  try {
    const parsed = new URL(origin);
    const originHost = parsed.host.toLowerCase();
    const originHostname = parsed.hostname.toLowerCase();

    if (host && originHost === host) return true;
    if (originHostname === 'localhost' || originHostname === '127.0.0.1' || originHostname === '10.0.2.2') {
      return true;
    }
    if (originHostname === 'appassets.androidplatform.net') return true;
    if (
      parsed.protocol === 'capacitor:' ||
      parsed.protocol === 'ionic:' ||
      parsed.protocol === 'file:' ||
      parsed.protocol === 'android-app:'
    ) {
      return true;
    }
    if (originHostname.endsWith('.run.app') || originHostname.endsWith('.aistudio.google.com')) {
      return true;
    }
    return false;
  } catch {
    return false;
  }
}

function attachOperator(req: AuthedRequest, _res: Response, next: NextFunction) {
  const rawOperator = String(req.headers['x-operator-id'] || '').trim();
  const safeOperator = normalizeUserId(rawOperator).slice(0, 40) || 'Gudang Central';
  req.authUser = {
    userId: safeOperator,
    role: 'Operator Gudang',
  };
  next();
}

interface ClientMeta {
  ws: WebSocket;
  user: AuthUser;
  connectedAt: string;
}

const activeClients = new Set<ClientMeta>();

function getOnlineUsers(): OnlineUser[] {
  const map = new Map<string, OnlineUser>();
  for (const client of activeClients) {
    const existing = map.get(client.user.userId);
    if (existing) {
      existing.sessions += 1;
    } else {
      map.set(client.user.userId, {
        userId: client.user.userId,
        role: client.user.role,
        connectedAt: client.connectedAt,
        sessions: 1,
      });
    }
  }
  return Array.from(map.values());
}

function broadcastEvent(type: string, payload: unknown) {
  const msg = JSON.stringify({ type, payload });
  for (const client of activeClients) {
    if (client.ws.readyState === WebSocket.OPEN) {
      client.ws.send(msg);
    }
  }
}

function broadcastStateAndPresence(
  urgentAlerts: UrgentAlert[] = [],
  activityNotice?: { userId: string; summary: string }
) {
  broadcastEvent('state:sync', {
    warehouse: db.warehouse,
    onlineUsers: getOnlineUsers(),
    registeredUsers: db.users.map((u) => ({ userId: u.userId, role: u.role })),
    urgentAlerts,
    activityNotice,
  });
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
        id: `alert-${crypto.randomUUID()}`,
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

function renumberItems(items: MasterItem[]): MasterItem[] {
  return items.map((item, idx) => ({ ...item, no: idx + 1 }));
}

function getGeminiClient(): GoogleGenAI | null {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey || apiKey === 'MY_GEMINI_API_KEY') return null;
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '15mb' }));

  app.use('/api', (req: Request, res: Response, next: NextFunction) => {
    const origin = String(req.headers.origin || '').trim();
    if (origin && isAllowedCorsOrigin(req, origin)) {
      res.setHeader('Access-Control-Allow-Origin', origin);
      if (origin !== 'null') {
        res.setHeader('Access-Control-Allow-Credentials', 'true');
      }
    }
    res.setHeader('Vary', 'Origin');
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, PATCH, DELETE, OPTIONS');
    res.setHeader(
      'Access-Control-Allow-Headers',
      'Content-Type, Authorization, X-Requested-With, X-Operator-Id, Accept'
    );
    res.setHeader('Access-Control-Max-Age', '86400');

    if (req.method === 'OPTIONS') {
      res.status(204).end();
      return;
    }
    next();
  });

  app.get('/api/health', (_req: Request, res: Response) => {
    res.json({
      ok: true,
      service: 'master-stok-gudang-central',
      time: new Date().toISOString(),
    });
  });

  app.get('/api/state', attachOperator, (_req: AuthedRequest, res: Response) => {
    res.json({
      warehouse: db.warehouse,
      onlineUsers: getOnlineUsers(),
      registeredUsers: db.users.map((u) => ({ userId: u.userId, role: u.role })),
    });
  });

  app.put('/api/drafts', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    if (!db.warehouse.userDrafts || typeof db.warehouse.userDrafts !== 'object') {
      db.warehouse.userDrafts = {};
    }
    const prevDraft: UserWorkspaceDraft = db.warehouse.userDrafts[user.userId] || {};
    const nextDraft: UserWorkspaceDraft = {
      ...prevDraft,
      updatedAt: new Date().toISOString(),
    };

    if (req.body?.prep !== undefined && typeof req.body.prep === 'object') {
      const p = req.body.prep as Record<string, unknown>;
      const rawQueue = Array.isArray(p.queue) ? p.queue.slice(0, 150) : [];
      nextDraft.prep = {
        divisi: String(p.divisi ?? 'Kitchen / Prep').slice(0, 60),
        tanggalForm: String(p.tanggalForm ?? '').slice(0, 60),
        namaMenu: String(p.namaMenu ?? '').slice(0, 120),
        namaPetugas: String(p.namaPetugas ?? user.userId).slice(0, 60),
        totalHasilOverride: String(p.totalHasilOverride ?? '').slice(0, 60),
        totalPackOverride: String(p.totalPackOverride ?? '').slice(0, 60),
        gramasiPerPackOverride: String(p.gramasiPerPackOverride ?? '').slice(0, 60),
        noteForm: String(p.noteForm ?? '').slice(0, 200),
        queue: rawQueue.map((q: Record<string, unknown>) => ({
          localId: String(q?.localId || '').slice(0, 60),
          itemId: String(q?.itemId || '').slice(0, 60),
          prepSatuan: String(q?.prepSatuan || 'gram').slice(0, 30),
          gramasiTersedia: Number(q?.gramasiTersedia) || 0,
          gramasiBelumTersedia: Number(q?.gramasiBelumTersedia) || 0,
          packDeduction: Number(q?.packDeduction) || 0,
          keterangan: String(q?.keterangan || '').slice(0, 160),
        })),
      };
    }

    if (Array.isArray(req.body?.masukQueue)) {
      nextDraft.masukQueue = req.body.masukQueue.slice(0, 150).map((q: Record<string, unknown>) => ({
        localId: String(q?.localId || '').slice(0, 60),
        itemId: String(q?.itemId || '').slice(0, 60),
        fullPacks: Number(q?.fullPacks) || 0,
        partialPackCount: Number(q?.partialPackCount) || 0,
        partialContent: Number(q?.partialContent) || 0,
        totalPackDelta: Number(q?.totalPackDelta) || 0,
        totalGramasiDelta: Number(q?.totalGramasiDelta) || 0,
        keterangan: String(q?.keterangan || '').slice(0, 160),
        isPackMismatch: Boolean(q?.isPackMismatch),
      }));
    }

    if (Array.isArray(req.body?.keluarQueue)) {
      nextDraft.keluarQueue = req.body.keluarQueue.slice(0, 150).map((q: Record<string, unknown>) => ({
        localId: String(q?.localId || '').slice(0, 60),
        itemId: String(q?.itemId || '').slice(0, 60),
        fullPacks: Number(q?.fullPacks) || 0,
        partialPackCount: Number(q?.partialPackCount) || 0,
        partialContent: Number(q?.partialContent) || 0,
        totalPackDelta: Number(q?.totalPackDelta) || 0,
        totalGramasiDelta: Number(q?.totalGramasiDelta) || 0,
        keterangan: String(q?.keterangan || '').slice(0, 160),
        isPackMismatch: Boolean(q?.isPackMismatch),
      }));
    }

    db.warehouse.userDrafts[user.userId] = nextDraft;
    persistDatabase();
    res.json({ ok: true, lastSavedAt: db.warehouse.lastSavedAt, draft: nextDraft });
  });

  app.post('/api/warehouse/restore-snapshot', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    if (db.warehouse.history.length > 0) {
      res.status(409).json({
        error: 'Server sudah memiliki data transaksi terbaru sehingga tidak perlu pemulihan snapshot.',
      });
      return;
    }
    const snap = req.body?.warehouse as Partial<WarehouseState> | undefined;
    if (!snap || !Array.isArray(snap.items) || snap.items.length === 0) {
      res.status(400).json({ error: 'Snapshot data tidak valid.' });
      return;
    }

    db.warehouse.items = renumberItems(
      snap.items.slice(0, 2000).map((it, idx) => ({
        id: String(it.id || `item-${idx + 1}`).slice(0, 60),
        no: idx + 1,
        kategori: String(it.kategori || 'Item Baru / Tambahan').slice(0, 60),
        namaBarang: String(it.namaBarang || `Item ${idx + 1}`).slice(0, 120),
        isiPerSat: Number(it.isiPerSat) > 0 ? roundQty(Number(it.isiPerSat)) : 1,
        satHitung: String(it.satHitung || 'pack').slice(0, 30),
        satKemasan: it.satKemasan ? String(it.satKemasan).slice(0, 30) : undefined,
        stokAwal: Number.isFinite(Number(it.stokAwal)) ? roundQty(Number(it.stokAwal)) : 0,
        masuk: Number.isFinite(Number(it.masuk)) ? roundQty(Number(it.masuk)) : 0,
        keluar: Number.isFinite(Number(it.keluar)) ? roundQty(Number(it.keluar)) : 0,
        minStok: Number.isFinite(Number(it.minStok)) ? Math.max(0, roundQty(Number(it.minStok))) : 5,
        keterangan: String(it.keterangan || '').slice(0, 240),
        updatedAt: String(it.updatedAt || new Date().toISOString()),
      }))
    );
    if (Array.isArray(snap.history)) {
      db.warehouse.history = snap.history.slice(0, 2000);
    }
    if (Array.isArray(snap.prepUnits) && snap.prepUnits.length > 0) {
      db.warehouse.prepUnits = snap.prepUnits.slice(0, 40).map((u) => String(u).slice(0, 30));
    }
    if (snap.orderForm && Array.isArray(snap.orderForm.rows)) {
      db.warehouse.orderForm = snap.orderForm;
    }
    persistDatabase();
    broadcastStateAndPresence([], {
      userId: user.userId,
      summary: `${user.userId} memulihkan snapshot data tersimpan`,
    });
    res.json({ warehouse: db.warehouse });
  });

  const WPS_FILE_ALLOWLIST: Record<string, string> = {
    master: 'MASTER_STOK_WPS',
    order: 'FORM_ORDER_WPS',
    prep: 'PREPAREAN_DAPUR_WPS',
    masuk: 'BARANG_MASUK_WPS',
    keluar: 'BARANG_KELUAR_WPS',
    riwayat: 'RIWAYAT_AKTIVITAS_WPS',
    ocr: 'HASIL_SCAN_OCR_WPS',
  };

  app.post('/api/wps/sync-file', attachOperator, (req: AuthedRequest, res: Response) => {
    const docKey = String(req.body?.docKey || '').trim().toLowerCase();
    const format = req.body?.format === 'xlsx' ? 'xlsx' : 'xls';
    const base64Data = String(req.body?.base64Data || '');

    const baseName = WPS_FILE_ALLOWLIST[docKey];
    if (!baseName) {
      res.status(400).json({ error: 'Jenis dokumen WPS tidak valid.' });
      return;
    }
    if (!base64Data || base64Data.length > 15_000_000) {
      res.status(400).json({ error: 'Isi file WPS kosong atau terlalu besar.' });
      return;
    }

    if (!fs.existsSync(WPS_DIR)) {
      fs.mkdirSync(WPS_DIR, { recursive: true });
    }
    const fileName = `${baseName}.${format}`;
    const targetPath = path.resolve(WPS_DIR, fileName);
    if (!targetPath.startsWith(WPS_DIR + path.sep)) {
      res.status(400).json({ error: 'Path file tidak diizinkan.' });
      return;
    }

    const buf = Buffer.from(base64Data, 'base64');
    fs.writeFileSync(targetPath, buf);
    res.json({
      ok: true,
      docKey,
      fileName,
      updatedAt: new Date().toISOString(),
    });
  });

  app.get('/api/wps/latest/:docKey', attachOperator, (req: AuthedRequest, res: Response) => {
    const docKey = String(req.params.docKey || '').trim().toLowerCase();
    const format = req.query.format === 'xlsx' ? 'xlsx' : 'xls';
    const asDownload = req.query.download === '1' || req.query.download === 'true';
    const baseName = WPS_FILE_ALLOWLIST[docKey];
    if (!baseName) {
      res.status(404).json({ error: 'Dokumen WPS tidak ditemukan.' });
      return;
    }
    const fileName = `${baseName}.${format}`;
    const targetPath = path.resolve(WPS_DIR, fileName);
    if (!targetPath.startsWith(WPS_DIR + path.sep) || !fs.existsSync(targetPath)) {
      res.status(404).json({ error: 'File WPS belum pernah disimpan di server.' });
      return;
    }
    res.setHeader(
      'Content-Type',
      format === 'xlsx'
        ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        : 'application/vnd.ms-excel'
    );
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Cache-Control', 'no-store, max-age=0');
    res.setHeader(
      'Content-Disposition',
      `${asDownload ? 'attachment' : 'inline'}; filename="${fileName}"`
    );
    res.sendFile(targetPath);
  });

  const EXPORT_MIME_ALLOWLIST: Record<string, string> = {
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.xls': 'application/vnd.ms-excel',
    '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.txt': 'text/plain;charset=utf-8',
  };

  interface PreparedExportEntry {
    filename: string;
    mimeType: string;
    buffer: Buffer;
    expiresAt: number;
  }

  const preparedExports = new Map<string, PreparedExportEntry>();

  function cleanupExpiredExports() {
    const now = Date.now();
    for (const [key, entry] of preparedExports.entries()) {
      if (entry.expiresAt <= now) {
        preparedExports.delete(key);
      }
    }
    while (preparedExports.size >= 40) {
      const oldestKey = preparedExports.keys().next().value;
      if (!oldestKey) break;
      preparedExports.delete(oldestKey);
    }
  }

  app.post('/api/exports/prepare', attachOperator, (req: AuthedRequest, res: Response) => {
    const rawName = String(req.body?.filename || '').trim();
    const baseNameOnly = path.basename(rawName).replace(/[^a-zA-Z0-9._-]/g, '_').slice(0, 120);
    const ext = path.extname(baseNameOnly).toLowerCase();
    const safeMime = EXPORT_MIME_ALLOWLIST[ext];

    if (!baseNameOnly || !safeMime) {
      res.status(400).json({ error: 'Format atau nama file ekspor tidak valid.' });
      return;
    }

    const base64Data = String(req.body?.base64Data || '');
    if (!base64Data || base64Data.length > 16_000_000) {
      res.status(400).json({ error: 'Ukuran file ekspor kosong atau melebihi batas.' });
      return;
    }

    const buf = Buffer.from(base64Data, 'base64');
    if (buf.length === 0 || buf.length > 12_000_000) {
      res.status(400).json({ error: 'Data biner file ekspor tidak valid.' });
      return;
    }

    cleanupExpiredExports();
    const id = crypto.randomUUID();
    preparedExports.set(id, {
      filename: baseNameOnly,
      mimeType: safeMime,
      buffer: buf,
      expiresAt: Date.now() + 10 * 60 * 1000,
    });

    res.json({
      ok: true,
      id,
      filename: baseNameOnly,
      downloadPath: `/api/exports/download/${encodeURIComponent(id)}/${encodeURIComponent(baseNameOnly)}`,
    });
  });

  app.get('/api/exports/download/:id/:filename', (req: Request, res: Response) => {
    cleanupExpiredExports();
    const id = String(req.params.id || '').trim();
    const entry = preparedExports.get(id);
    if (!entry || entry.expiresAt <= Date.now()) {
      preparedExports.delete(id);
      res.status(404).send('Link unduhan sudah kedaluwarsa. Silakan klik tombol download ulang.');
      return;
    }

    res.setHeader('Content-Type', entry.mimeType);
    res.setHeader('Content-Length', String(entry.buffer.length));
    res.setHeader('Content-Disposition', `attachment; filename="${entry.filename}"`);
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Cache-Control', 'no-store, max-age=0');
    res.send(entry.buffer);
  });

  interface StockEntryPayload {
    itemId: string;
    fullPacks: number;
    partialPackCount: number;
    partialContent: number;
    keterangan?: string;
    viaOcr?: boolean;
    isPackMismatch?: boolean;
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

  function applyStockEntries(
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

      if (!itemId) {
        throw new Error('Barang wajib dipilih.');
      }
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
      if (!item) {
        throw new Error(`Barang dengan ID ${itemId} tidak ditemukan.`);
      }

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
        id: `log-${crypto.randomUUID()}`,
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
    persistDatabase();

    const urgentAlerts = checkUrgentAlertsForItems(touchedItems, user.userId);
    const summaryText =
      newLogs.length === 1
        ? `${user.userId} mencatat ${direction === 'MASUK' ? 'Stok Masuk' : 'Stok Keluar'}: ${
            newLogs[0].namaBarang
          } (${newLogs[0].totalPackDelta} sat)`
        : `${user.userId} mencatat ${newLogs.length} item ${
            direction === 'MASUK' ? 'Stok Masuk' : 'Stok Keluar'
          }`;

    broadcastStateAndPresence(urgentAlerts, { userId: user.userId, summary: summaryText });
    return { touchedItems, newLogs, urgentAlerts };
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

  function applyPrepEntries(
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

      if (!itemId) {
        throw new Error('Nama Barang wajib dipilih.');
      }
      if (!Number.isFinite(gramasiTersedia) || gramasiTersedia <= 0) {
        throw new Error('Gramasi Tersedia harus lebih besar dari 0.');
      }
      if (!Number.isFinite(gramasiBelumTersedia) || gramasiBelumTersedia < 0) {
        throw new Error('Gramasi Belum Tersedia tidak boleh negatif.');
      }

      const item = db.warehouse.items.find((i) => i.id === itemId);
      if (!item) {
        throw new Error(`Barang dengan ID ${itemId} tidak ditemukan.`);
      }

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
          packDeduction = roundQty((gramasiTersedia / 1000) / (item.isiPerSat || 1));
        } else if (u === 'kg' && itemUnit === 'kg') {
          packDeduction = roundQty(gramasiTersedia / (item.isiPerSat || 1));
        } else if ((u === 'liter' || u === 'l') && (itemUnit === 'l' || itemUnit === 'liter')) {
          packDeduction = roundQty(gramasiTersedia / (item.isiPerSat || 1));
        } else if ((u === 'botol' || u === 'btl') && itemUnit === 'btl') {
          packDeduction = roundQty(gramasiTersedia / (item.isiPerSat || 1));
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
        id: `log-${crypto.randomUUID()}`,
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
    persistDatabase();

    const urgentAlerts = checkUrgentAlertsForItems(touchedItems, user.userId);
    const summaryText =
      newLogs.length === 1
        ? `${user.userId} input [PREP]: ${newLogs[0].namaBarang} (-${newLogs[0].totalPackDelta} sat)`
        : `${user.userId} input ${newLogs.length} item [PREP] Dapur`;

    broadcastStateAndPresence(urgentAlerts, { userId: user.userId, summary: summaryText });
    return { touchedItems, newLogs, urgentAlerts };
  }

  app.post('/api/transactions/stock', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const direction = req.body?.direction === 'KELUAR' ? 'KELUAR' : 'MASUK';
    const entries = Array.isArray(req.body?.entries) ? req.body.entries : [req.body];
    const transactionDate = req.body?.transactionDate;

    if (entries.length === 0) {
      res.status(400).json({ error: 'Tidak ada data transaksi yang dikirim.' });
      return;
    }

    try {
      const { newLogs, urgentAlerts } = applyStockEntries(user, direction, entries, transactionDate);
      res.json({ warehouse: db.warehouse, logs: newLogs, urgentAlerts });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal menyimpan transaksi stok.';
      res.status(400).json({ error: msg });
    }
  });

  app.post('/api/transactions/prep', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const entries = Array.isArray(req.body?.entries) ? req.body.entries : [req.body];

    if (entries.length === 0) {
      res.status(400).json({ error: 'Tidak ada data prep yang dikirim.' });
      return;
    }

    try {
      const { newLogs, urgentAlerts } = applyPrepEntries(user, entries);
      res.json({ warehouse: db.warehouse, logs: newLogs, urgentAlerts });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal menyimpan data prep.';
      res.status(400).json({ error: msg });
    }
  });

  app.post('/api/prep-units', attachOperator, (req: AuthedRequest, res: Response) => {
    const unit = String(req.body?.unit || '').trim();
    if (!unit || unit.length > 24) {
      res.status(400).json({ error: 'Nama satuan harus 1-24 karakter.' });
      return;
    }
    const exists = db.warehouse.prepUnits.some((u) => u.toLowerCase() === unit.toLowerCase());
    if (!exists) {
      db.warehouse.prepUnits.push(unit);
      persistDatabase();
      broadcastStateAndPresence();
    }
    res.json({ prepUnits: db.warehouse.prepUnits });
  });

  app.post('/api/master/items', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const kategori = String(req.body?.kategori || 'Item Baru / Tambahan').trim();
    const namaBarang = String(req.body?.namaBarang || '').trim();
    const isiPerSat = Number(req.body?.isiPerSat || 1);
    const satHitung = String(req.body?.satHitung || 'pack').trim();
    const stokAwal = Number(req.body?.stokAwal || 0);
    const minStok =
      req.body?.minStok !== undefined && Number.isFinite(Number(req.body.minStok))
        ? Math.max(0, roundQty(Number(req.body.minStok)))
        : 5;
    const keterangan = String(req.body?.keterangan || '').trim();

    if (!namaBarang) {
      res.status(400).json({ error: 'Nama barang wajib diisi.' });
      return;
    }
    const existingDup = findDuplicateMasterItem(db.warehouse.items, namaBarang);
    if (existingDup) {
      res.status(409).json({
        error: `Item "${existingDup.namaBarang}" sudah ada di Master Stok (Baris #${existingDup.no}). Tidak dapat menambahkan item dengan nama yang sama.`,
      });
      return;
    }
    if (!Number.isFinite(isiPerSat) || isiPerSat <= 0) {
      res.status(400).json({ error: 'ISI / SAT harus angka lebih dari 0.' });
      return;
    }
    if (!Number.isFinite(stokAwal) || stokAwal < 0) {
      res.status(400).json({ error: 'Stok awal tidak boleh negatif.' });
      return;
    }

    const now = new Date().toISOString();
    const newItem: MasterItem = {
      id: `item-${crypto.randomUUID().slice(0, 8)}`,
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
      id: `log-${crypto.randomUUID()}`,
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
    persistDatabase();

    const urgentAlerts = checkUrgentAlertsForItems([newItem], user.userId);
    broadcastStateAndPresence(urgentAlerts, {
      userId: user.userId,
      summary: `${user.userId} menambah master item: ${newItem.namaBarang}`,
    });

    res.status(201).json({ warehouse: db.warehouse, item: newItem, urgentAlerts });
  });

  app.patch('/api/master/items/:id', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const item = db.warehouse.items.find((i) => i.id === req.params.id);
    if (!item) {
      res.status(404).json({ error: 'Barang tidak ditemukan.' });
      return;
    }

    const changes: string[] = [];
    if (req.body?.kategori !== undefined && req.body.kategori !== item.kategori) {
      changes.push(`Kategori: ${item.kategori} → ${req.body.kategori}`);
      item.kategori = String(req.body.kategori).trim();
    }
    if (req.body?.namaBarang !== undefined) {
      const nextName = String(req.body.namaBarang).trim();
      if (!nextName) {
        res.status(400).json({ error: 'Nama barang wajib diisi.' });
        return;
      }
      const existingDup = findDuplicateMasterItem(db.warehouse.items, nextName, item.id);
      if (existingDup) {
        res.status(409).json({
          error: `Item "${existingDup.namaBarang}" sudah ada di Master Stok (Baris #${existingDup.no}). Gunakan nama yang berbeda.`,
        });
        return;
      }
      if (nextName !== item.namaBarang) {
        changes.push(`Nama: ${item.namaBarang} → ${nextName}`);
        item.namaBarang = nextName;
      }
    }
    if (req.body?.isiPerSat !== undefined) {
      const val = Number(req.body.isiPerSat);
      if (!Number.isFinite(val) || val <= 0) {
        res.status(400).json({ error: 'ISI / SAT harus lebih dari 0.' });
        return;
      }
      if (val !== item.isiPerSat) {
        changes.push(`ISI/SAT: ${item.isiPerSat} → ${val}`);
        item.isiPerSat = roundQty(val);
      }
    }
    if (req.body?.satHitung !== undefined && String(req.body.satHitung).trim() !== item.satHitung) {
      changes.push(`Satuan: ${item.satHitung} → ${req.body.satHitung}`);
      item.satHitung = String(req.body.satHitung).trim();
    }
    if (req.body?.stokAwal !== undefined) {
      const val = Number(req.body.stokAwal);
      if (!Number.isFinite(val)) {
        res.status(400).json({ error: 'Stok Awal tidak valid.' });
        return;
      }
      if (val !== item.stokAwal) {
        changes.push(`Stok Awal: ${item.stokAwal} → ${val}`);
        item.stokAwal = roundQty(val);
      }
    }
    if (req.body?.masuk !== undefined) {
      const val = Number(req.body.masuk);
      if (!Number.isFinite(val) || val < 0) {
        res.status(400).json({ error: 'Masuk tidak valid.' });
        return;
      }
      if (val !== item.masuk) {
        changes.push(`Masuk: ${item.masuk} → ${val}`);
        item.masuk = roundQty(val);
      }
    }
    if (req.body?.keluar !== undefined) {
      const val = Number(req.body.keluar);
      if (!Number.isFinite(val) || val < 0) {
        res.status(400).json({ error: 'Keluar tidak valid.' });
        return;
      }
      if (val !== item.keluar) {
        changes.push(`Keluar: ${item.keluar} → ${val}`);
        item.keluar = roundQty(val);
      }
    }
    if (req.body?.minStok !== undefined) {
      const val = Number(req.body.minStok);
      if (!Number.isFinite(val) || val < 0) {
        res.status(400).json({ error: 'Batas minimal stok tidak valid.' });
        return;
      }
      if (val !== getItemMinStok(item)) {
        changes.push(`Min Stok: ${getItemMinStok(item)} → ${val}`);
        item.minStok = roundQty(val);
      }
    }
    if (req.body?.keterangan !== undefined) {
      const text = String(req.body.keterangan).trim();
      if (text !== (item.keterangan || '')) {
        changes.push(`Keterangan diperbarui`);
        item.keterangan = text;
      }
    }

    const now = new Date().toISOString();
    item.updatedAt = now;

    if (changes.length > 0) {
      const log: ActivityLog = {
        id: `log-${crypto.randomUUID()}`,
        timestamp: now,
        userId: user.userId,
        type: 'EDIT_MASTER',
        itemId: item.id,
        namaBarang: item.namaBarang,
        kategori: item.kategori,
        satHitung: item.satHitung,
        keterangan: `Edit Master: ${changes.join(', ')}`,
      };
      db.warehouse.history = [log, ...db.warehouse.history].slice(0, 2000);
    }

    persistDatabase();
    const urgentAlerts = checkUrgentAlertsForItems([item], user.userId);
    broadcastStateAndPresence(urgentAlerts, {
      userId: user.userId,
      summary: `${user.userId} mengubah master data: ${item.namaBarang}`,
    });

    res.json({ warehouse: db.warehouse, item, urgentAlerts });
  });

  app.delete('/api/master/items/:id', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const idx = db.warehouse.items.findIndex((i) => i.id === req.params.id);
    if (idx === -1) {
      res.status(404).json({ error: 'Barang tidak ditemukan.' });
      return;
    }

    const [removed] = db.warehouse.items.splice(idx, 1);
    db.warehouse.items = renumberItems(db.warehouse.items);

    const now = new Date().toISOString();
    const log: ActivityLog = {
      id: `log-${crypto.randomUUID()}`,
      timestamp: now,
      userId: user.userId,
      type: 'HAPUS_ITEM',
      itemId: removed.id,
      namaBarang: removed.namaBarang,
      kategori: removed.kategori,
      keterangan: `Menghapus barang dari Master Stok`,
    };
    db.warehouse.history = [log, ...db.warehouse.history].slice(0, 2000);
    persistDatabase();
    broadcastStateAndPresence([], {
      userId: user.userId,
      summary: `${user.userId} menghapus item: ${removed.namaBarang}`,
    });

    res.json({ warehouse: db.warehouse });
  });

  app.post('/api/master/sync-excel', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const rows = Array.isArray(req.body?.rows) ? req.body.rows : [];
    const fileName = String(req.body?.fileName || 'master-stok.xlsx');

    if (rows.length === 0) {
      res.status(400).json({ error: 'Tidak ada baris valid yang ditemukan pada file Excel/WPS.' });
      return;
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
        ? db.warehouse.items.find(
            (i) => i.no === no && normalizeItemName(i.namaBarang) === normName
          )
        : undefined;

      if (!existing) {
        existing = db.warehouse.items.find(
          (i) =>
            normalizeItemName(i.namaBarang) === normName &&
            i.satHitung.toLowerCase() === satHitung.toLowerCase()
        );
      }
      if (!existing) {
        existing = db.warehouse.items.find(
          (i) => normalizeItemName(i.namaBarang) === normName
        );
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
          id: `item-${crypto.randomUUID().slice(0, 8)}`,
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
    const log: ActivityLog = {
      id: `log-${crypto.randomUUID()}`,
      timestamp: now,
      userId: user.userId,
      type: 'SYNC_EXCEL',
      namaBarang: fileName,
      keterangan: `Sinkronisasi WPS/Excel (${fileName}): ${updatedCount} diperbarui, ${addedCount} ditambahkan`,
    };
    db.warehouse.history = [log, ...db.warehouse.history].slice(0, 2000);
    persistDatabase();

    const urgentAlerts = checkUrgentAlertsForItems(db.warehouse.items, user.userId);
    broadcastStateAndPresence(urgentAlerts, {
      userId: user.userId,
      summary: `${user.userId} sinkronisasi file Excel/WPS (${updatedCount} update, ${addedCount} baru)`,
    });

    res.json({ warehouse: db.warehouse, updatedCount, addedCount, urgentAlerts });
  });

  app.put('/api/orders/form', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const body = req.body || {};
    const rawRows = Array.isArray(body.rows) ? body.rows : [];

    const sanitizedRows: OrderFormLine[] = rawRows
      .slice(0, 500)
      .map((r: Record<string, unknown>, idx: number) => ({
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

    const silent = Boolean(body.silent);
    db.warehouse.orderForm = nextForm;
    persistDatabase();
    broadcastStateAndPresence(
      [],
      silent
        ? undefined
        : {
            userId: user.userId,
            summary: `${user.userId} memperbarui Form Order Barang (${sanitizedRows.length} baris)`,
          }
    );

    res.json({ warehouse: db.warehouse, orderForm: nextForm });
  });

  app.post('/api/orders/log', attachOperator, (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const poNumber = String(req.body?.poNumber || 'PO').trim();
    const format = String(req.body?.format || 'PO').trim();
    const itemCount = Number(req.body?.itemCount || 0);
    const summary = String(req.body?.summary || '').trim();

    const now = new Date().toISOString();
    const log: ActivityLog = {
      id: `log-${crypto.randomUUID()}`,
      timestamp: now,
      userId: user.userId,
      type: 'ORDER_BARANG',
      namaBarang: `${poNumber} (${itemCount} item)`,
      keterangan: summary || `Membuat / Ekspor Order Barang (${format})`,
    };

    db.warehouse.history = [log, ...db.warehouse.history].slice(0, 2000);
    persistDatabase();
    broadcastStateAndPresence([], {
      userId: user.userId,
      summary: `${user.userId} membuat Order Barang ${poNumber} (${format})`,
    });

    res.json({ warehouse: db.warehouse, log });
  });

  interface ExtractedOcrLine {
    candidateMasterId?: string;
    detectedText: string;
    rawItemName: string;
    rawPackCount?: number;
    rawTotalContent?: number;
    rawUnit?: string;
    prepAmount?: number;
    prepUnit?: string;
    keterangan?: string;
  }

  async function processSmartImport(params: {
    user: AuthUser;
    targetMode: 'MASUK' | 'KELUAR' | 'PREP';
    autoSync: boolean;
    rawText: string;
    extractedLines: ExtractedOcrLine[];
    sourceLabel: string;
  }) {
    const { user, targetMode, autoSync, rawText, extractedLines, sourceLabel } = params;
    const matchedItems: OcrMatchedItem[] = [];
    const stockAutoQueue: StockEntryPayload[] = [];
    const prepAutoQueue: PrepEntryPayload[] = [];

    for (const line of extractedLines) {
      const rawItemName = String(line.rawItemName || line.detectedText || '').trim();
      if (!rawItemName) continue;

      const matchResult = findBestMasterMatch(
        rawItemName,
        db.warehouse.items,
        line.candidateMasterId
      );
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

        const confidence: 'high' | 'medium' | 'low' =
          similarity >= 85 ? 'high' : 'medium';

        const composedNote = [norm.autoNote, extraNote].filter(Boolean).join(' · ');
        const canAutoSyncStock =
          autoSync && (targetMode === 'MASUK' || targetMode === 'KELUAR') && norm.totalPackDelta > 0;
        const canAutoSyncPrep =
          autoSync &&
          targetMode === 'PREP' &&
          (Math.max(0, Number(line.prepAmount) || norm.totalGramasiDelta || rawPackCount) > 0);

        if (canAutoSyncStock) {
          stockAutoQueue.push({
            itemId: best.id,
            fullPacks: norm.fullPacks,
            partialPackCount: norm.partialPackCount,
            partialContent: norm.partialContent,
            keterangan: composedNote || `${sourceLabel}: ${line.detectedText}`,
            viaOcr: true,
            isPackMismatch: norm.isPackMismatch,
          });
        } else if (canAutoSyncPrep) {
          prepAutoQueue.push({
            itemId: best.id,
            prepSatuan: line.prepUnit || rawUnit || best.satHitung || 'pack',
            gramasiTersedia:
              Number(line.prepAmount) || norm.totalGramasiDelta || norm.fullPacks || 1,
            gramasiBelumTersedia: 0,
            keterangan: composedNote || `${sourceLabel}: ${line.detectedText}`,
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
          prepAmount: Math.max(
            0,
            Number(line.prepAmount) || norm.totalGramasiDelta || norm.fullPacks || 0
          ),
          prepUnit: line.prepUnit || rawUnit || best.satHitung || 'pack',
          keterangan: composedNote || `Cocok ${similarity}% (${line.detectedText})`,
          suggestedAlternatives: matchResult.topAlternatives,
        });
      } else {
        // Truly different name (<70% similarity) -> flag clearly so user can rename/select or add new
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
          fullPacks: rawPackCount > 0 ? norm.fullPacks : norm.fullPacks,
          partialPackCount: norm.partialPackCount,
          partialContent: norm.partialContent,
          rawPackCount,
          rawTotalContent,
          rawUnit,
          isPackMismatch: norm.isPackMismatch,
          isUnitConverted: norm.isUnitConverted,
          prepAmount: Math.max(
            0,
            Number(line.prepAmount) || rawTotalContent || rawPackCount || 0
          ),
          prepUnit: line.prepUnit || rawUnit || fallbackMaster?.satHitung || 'pack',
          keterangan: [diffNote, extraNote].filter(Boolean).join(' · '),
          suggestedAlternatives: matchResult.topAlternatives,
        });
      }
    }

    let urgentAlerts: UrgentAlert[] = [];
    if (stockAutoQueue.length > 0 && (targetMode === 'MASUK' || targetMode === 'KELUAR')) {
      const committed = applyStockEntries(user, targetMode, stockAutoQueue);
      urgentAlerts = committed.urgentAlerts;
    } else if (prepAutoQueue.length > 0 && targetMode === 'PREP') {
      const committed = applyPrepEntries(user, prepAutoQueue);
      urgentAlerts = committed.urgentAlerts;
    }

    const autoSyncedCount = matchedItems.filter((m) => m.autoSynced).length;
    const reviewCount = matchedItems.filter((m) => m.matchStatus === 'needs_review').length;

    const now = new Date().toISOString();
    const scanLog: ActivityLog = {
      id: `log-${crypto.randomUUID()}`,
      timestamp: now,
      userId: user.userId,
      type: 'SCAN_OCR',
      namaBarang: `${matchedItems.length} item (${autoSyncedCount} auto-sinkron, ${reviewCount} review)`,
      keterangan: `${sourceLabel} (${targetMode}): ${
        matchedItems.map((v) => `${v.rawItemName || v.namaBarang} [${v.similarity ?? 0}%]`).join(', ') ||
        'Tidak ada item terdeteksi'
      }`,
      viaOcr: true,
    };
    db.warehouse.history = [scanLog, ...db.warehouse.history].slice(0, 2000);
    persistDatabase();
    broadcastStateAndPresence(urgentAlerts);

    return {
      rawText,
      matchedItems,
      autoSyncedCount,
      reviewCount,
      urgentAlerts,
      warehouse: db.warehouse,
    };
  }

  app.post('/api/ocr/scan', attachOperator, async (req: AuthedRequest, res: Response) => {
    const user = req.authUser!;
    const imageBase64 = String(req.body?.imageBase64 || '');
    const textInput = String(req.body?.textInput || '').trim();
    const mimeType = String(req.body?.mimeType || 'image/jpeg');
    const rawMode = String(req.body?.targetMode || 'MASUK').toUpperCase();
    const targetMode: 'MASUK' | 'KELUAR' | 'PREP' =
      rawMode === 'KELUAR' ? 'KELUAR' : rawMode === 'PREP' ? 'PREP' : 'MASUK';
    const autoSync = req.body?.autoSync !== false;

    if (!imageBase64 && !textInput) {
      res.status(400).json({ error: 'Gambar nota/catatan atau salinan teks wajib diisi.' });
      return;
    }

    const ai = getGeminiClient();
    const catalogList = db.warehouse.items
      .map(
        (i) =>
          `${i.id} | ${i.namaBarang} | Kategori: ${i.kategori} | Standar: ${i.isiPerSat} ${i.satHitung}/pack`
      )
      .join('\n');

    // If textInput is provided without image and AI is unavailable, use deterministic parser immediately
    if (textInput && !imageBase64 && !ai) {
      const parsedLines = parseTextLinesDeterministic(textInput);
      const result = await processSmartImport({
        user,
        targetMode,
        autoSync,
        rawText: textInput,
        extractedLines: parsedLines,
        sourceLabel: 'Salinan Teks',
      });
      res.json(result);
      return;
    }

    if (!ai) {
      res.status(503).json({
        error:
          'GEMINI_API_KEY belum terkonfigurasi di server. Gunakan mode Salinan Teks atau periksa Settings > Secrets.',
      });
      return;
    }

    const promptText = `Anda adalah asisten OCR dan parser inventaris gudang & dapur restoran profesional.
${
  imageBase64
    ? 'Baca foto nota supplier, surat jalan, struk, atau catatan tulis tangan ini dengan sangat teliti.'
    : `Baca dan ekstrak daftar barang dari salinan teks berikut:\n"""\n${textInput}\n"""`
}
Mode target saat ini: ${targetMode} (MASUK / KELUAR / PREP).

Daftar Master Barang Gudang (format: ID | NAMA BARANG | Kategori | Standar Isi/Satuan):
${catalogList}

Aturan Ekstraksi PENTING:
1. Ekstrak seluruh teks asli ke "rawText".
2. Ekstrak SETIAP baris barang ke "extractedLines" tanpa melewatkan satu pun (termasuk item yang namanya berbeda atau belum ada di Master).
3. Untuk setiap baris isi:
   - "detectedText": teks asli baris tersebut.
   - "rawItemName": nama barang sebagaimana tertulis di nota/teks (JANGAN diubah ke nama master, pertahankan kata aslinya agar sistem dapat mengukur persentase kemiripan 70-80%+ vs beda).
   - "candidateMasterId": isi ID dari Daftar Master JIKA nama barang cukup mirip atau merujuk ke item tersebut; jika benar-benar berbeda / barang baru yang tidak ada di master, isi string kosong "".
   - "rawPackCount": angka jumlah pack/dus/karton/bal/btl/can/loaf/derigen JIKA tertulis secara eksplisit (misal "5 pack 48 porsi" -> rawPackCount: 5; jika HANYA tertulis "20 porsi" tanpa menyebut pack -> rawPackCount: 0).
   - "rawTotalContent": angka total porsi/kg/gram/liter/pcs/isi JIKA tertulis (misal "soy cold 20 porsi" -> rawPackCount: 0, rawTotalContent: 20, rawUnit: "porsi"; "soy cold 5 pack 48 porsi" -> rawPackCount: 5, rawTotalContent: 48, rawUnit: "porsi"; "kwetiaw 10 kg" -> rawPackCount: 0, rawTotalContent: 10, rawUnit: "kg").
   - "rawUnit": satuan yang tertulis di nota ("porsi", "kg", "gram", "liter", "pcs", "pack", "btl", "can", "dus", "derigen", "loaf", dll).
   - "prepAmount" & "prepUnit": khusus mode PREP.
   - "keterangan": catatan tambahan bila ada pada baris tersebut.`;

    try {
      const cleanBase64 = imageBase64.includes(',') ? imageBase64.split(',')[1] : imageBase64;
      const parts = imageBase64
        ? [
            {
              inlineData: {
                mimeType: mimeType || 'image/jpeg',
                data: cleanBase64,
              },
            },
            { text: promptText },
          ]
        : [{ text: promptText }];

      const response = await ai.models.generateContent({
        model: 'gemini-4-hydrogen',
        contents: { parts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              rawText: {
                type: Type.STRING,
                description: 'Transkripsi lengkap teks yang terbaca.',
              },
              extractedLines: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    candidateMasterId: { type: Type.STRING },
                    detectedText: { type: Type.STRING },
                    rawItemName: { type: Type.STRING },
                    rawPackCount: { type: Type.NUMBER },
                    rawTotalContent: { type: Type.NUMBER },
                    rawUnit: { type: Type.STRING },
                    prepAmount: { type: Type.NUMBER },
                    prepUnit: { type: Type.STRING },
                    keterangan: { type: Type.STRING },
                  },
                  required: ['detectedText', 'rawItemName'],
                },
              },
            },
            required: ['rawText', 'extractedLines'],
          },
        },
      });

      const parsed = JSON.parse((response.text || '{}').trim()) as {
        rawText?: string;
        extractedLines?: ExtractedOcrLine[];
      };

      const lines =
        Array.isArray(parsed.extractedLines) && parsed.extractedLines.length > 0
          ? parsed.extractedLines
          : textInput
          ? parseTextLinesDeterministic(textInput)
          : [];

      const result = await processSmartImport({
        user,
        targetMode,
        autoSync,
        rawText: parsed.rawText || textInput || '',
        extractedLines: lines,
        sourceLabel: imageBase64 ? 'Scan Foto OCR' : 'Salinan Teks',
      });

      res.json(result);
    } catch (err) {
      console.error('OCR Gemini error:', err);
      if (textInput && !imageBase64) {
        // Fallback smoothly to deterministic text parsing if Gemini errors on pasted text
        const fallbackLines = parseTextLinesDeterministic(textInput);
        const result = await processSmartImport({
          user,
          targetMode,
          autoSync,
          rawText: textInput,
          extractedLines: fallbackLines,
          sourceLabel: 'Salinan Teks',
        });
        res.json(result);
        return;
      }
      const message = err instanceof Error ? err.message : 'Gagal memproses gambar dengan AI OCR.';
      res.status(500).json({ error: `Gagal memproses AI OCR: ${message}` });
    }
  });

  app.use('/api', (_req: Request, res: Response) => {
    res.status(404).json({ error: 'Endpoint API tidak ditemukan.' });
  });

  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  const server = http.createServer(app);
  const wss = new WebSocketServer({ noServer: true });

  server.on('upgrade', (request, socket, head) => {
    const url = new URL(request.url || '/', `http://${request.headers.host || 'localhost'}`);
    if (url.pathname !== '/ws') {
      return;
    }

    const rawOp = normalizeUserId(url.searchParams.get('operator') || '').slice(0, 40);
    const user: AuthUser = {
      userId: rawOp || 'Gudang Central',
      role: 'Operator Gudang',
    };

    wss.handleUpgrade(request, socket, head, (ws) => {
      const meta: ClientMeta = {
        ws,
        user,
        connectedAt: new Date().toISOString(),
      };
      activeClients.add(meta);

      ws.send(
        JSON.stringify({
          type: 'state:sync',
          payload: {
            warehouse: db.warehouse,
            onlineUsers: getOnlineUsers(),
            urgentAlerts: [],
          },
        })
      );
      broadcastEvent('presence:update', { onlineUsers: getOnlineUsers() });

      ws.on('close', () => {
        activeClients.delete(meta);
        broadcastEvent('presence:update', { onlineUsers: getOnlineUsers() });
      });

      ws.on('error', () => {
        activeClients.delete(meta);
      });
    });
  });

  server.listen(PORT, '0.0.0.0', () => {
    console.log(`Master Stok Gudang Central server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
