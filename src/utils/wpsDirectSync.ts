import { apiFetch, getResolvedServerOrigin } from './apiClient';
import { GeneratedWorkbookBinary } from './excelSync';
import {
  triggerDirectHttpsUrlDownload,
  triggerUniversalDownload,
  uint8ToBase64,
} from './mobileDownload';

export type WpsDocKey = 'master' | 'order' | 'prep' | 'masuk' | 'keluar' | 'riwayat' | 'ocr';

export interface WpsLinkMeta {
  fileName: string;
  format: 'xls' | 'xlsx';
  autoSync: boolean;
  lastSyncedAt: string;
}

interface FileSystemWritableStreamLike {
  write: (data: Uint8Array | Blob | string) => Promise<void>;
  close: () => Promise<void>;
}

interface FileSystemFileHandleLike {
  name: string;
  queryPermission?: (descriptor: { mode: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (descriptor: { mode: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  createWritable: () => Promise<FileSystemWritableStreamLike>;
}

interface WindowWithSavePicker extends Window {
  showSaveFilePicker?: (options?: {
    suggestedName?: string;
    types?: Array<{
      description?: string;
      accept: Record<string, string[]>;
    }>;
  }) => Promise<FileSystemFileHandleLike>;
}

const IDB_NAME = 'msgc_wps_handles_v1';
const IDB_STORE = 'handles';
const META_STORAGE_KEY = 'msgc_wps_meta_v1';

export const WPS_SUGGESTED_NAMES: Record<WpsDocKey, string> = {
  master: 'MASTER_STOK_WPS',
  order: 'FORM_ORDER_WPS',
  prep: 'PREPAREAN_DAPUR_WPS',
  masuk: 'BARANG_MASUK_WPS',
  keluar: 'BARANG_KELUAR_WPS',
  riwayat: 'RIWAYAT_AKTIVITAS_WPS',
  ocr: 'HASIL_SCAN_OCR_WPS',
};

export function isMobileOrWebView(): boolean {
  if (typeof navigator === 'undefined' || typeof window === 'undefined') return false;
  const ua = (navigator.userAgent || '').toLowerCase();
  return (
    ua.includes('android') ||
    ua.includes('; wv)') ||
    ua.includes('websitetoapp') ||
    ua.includes('webintoapp') ||
    window.location.protocol === 'file:' ||
    window.location.hostname === 'appassets.androidplatform.net'
  );
}

export function isRunningInIframe(): boolean {
  if (isMobileOrWebView()) return false;
  try {
    return window.self !== window.top;
  } catch {
    return true;
  }
}

export function supportsSaveFilePicker(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof (window as WindowWithSavePicker).showSaveFilePicker === 'function'
  );
}

export function supportsFileShareApi(): boolean {
  if (typeof navigator === 'undefined') return false;
  return typeof navigator.share === 'function' && typeof navigator.canShare === 'function';
}

function openHandleDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB tidak tersedia'));
      return;
    }
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Gagal membuka penyimpanan file WPS'));
  });
}

async function getStoredHandle(docKey: WpsDocKey): Promise<FileSystemFileHandleLike | null> {
  try {
    const db = await openHandleDb();
    return await new Promise((resolve) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const store = tx.objectStore(IDB_STORE);
      const req = store.get(docKey);
      req.onsuccess = () => resolve((req.result as FileSystemFileHandleLike) || null);
      req.onerror = () => resolve(null);
    });
  } catch {
    return null;
  }
}

async function putStoredHandle(docKey: WpsDocKey, handle: FileSystemFileHandleLike): Promise<void> {
  try {
    const db = await openHandleDb();
    await new Promise<void>((resolve) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      store.put(handle, docKey);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    });
  } catch {
    // ignore storage errors
  }
}

function readAllMeta(): Record<string, WpsLinkMeta> {
  try {
    const raw = localStorage.getItem(META_STORAGE_KEY);
    return raw ? (JSON.parse(raw) as Record<string, WpsLinkMeta>) : {};
  } catch {
    return {};
  }
}

function writeAllMeta(meta: Record<string, WpsLinkMeta>): void {
  try {
    localStorage.setItem(META_STORAGE_KEY, JSON.stringify(meta));
  } catch {
    // ignore storage errors
  }
}

export function getWpsLinkMeta(docKey: WpsDocKey): WpsLinkMeta | null {
  const all = readAllMeta();
  return all[docKey] || null;
}

export function setWpsAutoSyncPreference(docKey: WpsDocKey, autoSync: boolean): WpsLinkMeta | null {
  const all = readAllMeta();
  const cur = all[docKey];
  if (!cur) return null;
  const next = { ...cur, autoSync };
  all[docKey] = next;
  writeAllMeta(all);
  return next;
}

// Reusing uint8ToBase64 from ./mobileDownload

async function syncCanonicalFileToServer(
  docKey: WpsDocKey,
  binary: GeneratedWorkbookBinary,
  token?: string
): Promise<boolean> {
  try {
    const res = await apiFetch('/api/wps/sync-file', {
      method: 'POST',
      token,
      body: {
        docKey,
        format: binary.extension,
        base64Data: uint8ToBase64(binary.bytes),
      },
    });
    return res.ok;
  } catch {
    return false;
  }
}

async function verifyWritePermission(
  handle: FileSystemFileHandleLike,
  allowPrompt: boolean
): Promise<boolean> {
  if (!handle.queryPermission) return true;
  const current = await handle.queryPermission({ mode: 'readwrite' });
  if (current === 'granted') return true;
  if (!allowPrompt || !handle.requestPermission) return false;
  const requested = await handle.requestPermission({ mode: 'readwrite' });
  return requested === 'granted';
}

async function writeBinaryToHandle(
  handle: FileSystemFileHandleLike,
  binary: GeneratedWorkbookBinary
): Promise<void> {
  const writable = await handle.createWritable();
  const copy = new Uint8Array(binary.bytes.byteLength);
  copy.set(binary.bytes);
  await writable.write(new Blob([copy], { type: binary.mimeType }));
  await writable.close();
}

export type SaveSameWpsResult =
  | { status: 'saved_in_place'; fileName: string; format: 'xls' | 'xlsx' }
  | { status: 'linked_and_saved'; fileName: string; format: 'xls' | 'xlsx' }
  | { status: 'shared_to_apk'; fileName: string; format: 'xls' | 'xlsx' }
  | { status: 'downloaded_for_wps'; fileName: string; format: 'xls' | 'xlsx' }
  | { status: 'needs_full_tab'; fileName: string; serverSynced: boolean }
  | { status: 'file_locked'; fileName: string; message: string }
  | { status: 'cancelled' };

export async function saveToSameWpsFile(params: {
  docKey: WpsDocKey;
  buildBinary: (format: 'xls' | 'xlsx') => Promise<GeneratedWorkbookBinary>;
  token?: string;
  forcePickNew?: boolean;
  preferredFormat?: 'xls' | 'xlsx';
}): Promise<SaveSameWpsResult> {
  const { docKey, buildBinary, token, forcePickNew = false, preferredFormat = 'xlsx' } = params;
  const baseName = WPS_SUGGESTED_NAMES[docKey];

  let handle = forcePickNew ? null : await getStoredHandle(docKey);

  // 1. If we already have a linked PC FileHandle, overwrite it directly in-place (NO download!)
  if (handle) {
    const granted = await verifyWritePermission(handle, true);
    if (granted) {
      const fmt: 'xls' | 'xlsx' = handle.name.toLowerCase().endsWith('.xls') ? 'xls' : 'xlsx';
      const binary = await buildBinary(fmt);
      try {
        await writeBinaryToHandle(handle, binary);
      } catch {
        return {
          status: 'file_locked',
          fileName: handle.name,
          message: `File "${handle.name}" sedang terkunci oleh aplikasi WPS Office. Tutup file di WPS sebentar atau klik Save lagi setelah siap.`,
        };
      }
      await syncCanonicalFileToServer(docKey, binary, token);
      const prevMeta = getWpsLinkMeta(docKey);
      const all = readAllMeta();
      all[docKey] = {
        fileName: handle.name,
        format: fmt,
        autoSync: prevMeta?.autoSync ?? true,
        lastSyncedAt: new Date().toISOString(),
      };
      writeAllMeta(all);
      return { status: 'saved_in_place', fileName: handle.name, format: fmt };
    }
    handle = null;
  }

  // 2. Try picking a single fixed PC file via File System Access API
  const picker = (window as WindowWithSavePicker).showSaveFilePicker;
  if (picker && !isRunningInIframe()) {
    try {
      const picked = await picker({
        suggestedName: `${baseName}.${preferredFormat}`,
        types: [
          {
            description: 'WPS / Excel Workbook (.xlsx — Format Tabel Penuh)',
            accept: {
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
            },
          },
          {
            description: 'WPS / Excel 97-2003 (.xls)',
            accept: { 'application/vnd.ms-excel': ['.xls'] },
          },
        ],
      });
      const fmt: 'xls' | 'xlsx' = picked.name.toLowerCase().endsWith('.xls') ? 'xls' : 'xlsx';
      const binary = await buildBinary(fmt);
      await writeBinaryToHandle(picked, binary);
      await putStoredHandle(docKey, picked);
      await syncCanonicalFileToServer(docKey, binary, token);
      const all = readAllMeta();
      all[docKey] = {
        fileName: picked.name,
        format: fmt,
        autoSync: true,
        lastSyncedAt: new Date().toISOString(),
      };
      writeAllMeta(all);
      return { status: 'linked_and_saved', fileName: picked.name, format: fmt };
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        return { status: 'cancelled' };
      }
      // SecurityError or unsupported falls through cleanly below
    }
  }

  // 3. Fallback: Build single canonical file, sync to server, and try native Share to WPS APK if on mobile
  const binary = await buildBinary(preferredFormat);
  const fixedFileName = `${baseName}.${binary.extension}`;
  const serverSynced = await syncCanonicalFileToServer(docKey, binary, token);

  if (supportsFileShareApi()) {
    const file = new File([new Uint8Array(binary.bytes)], fixedFileName, {
      type: binary.mimeType,
    });
    try {
      if (navigator.canShare({ files: [file] })) {
        await navigator.share({
          files: [file],
          title: fixedFileName,
          text: 'Buka & simpan di WPS Office',
        });
        return { status: 'shared_to_apk', fileName: fixedFileName, format: binary.extension };
      }
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        return { status: 'cancelled' };
      }
    }
  }

  // 4. WebsiteToApp / Mobile WebView reliable fallback: trigger direct HTTPS attachment of the single canonical file
  if (serverSynced) {
    const origin = getResolvedServerOrigin();
    const downloadUrl = `${origin}/api/wps/latest/${encodeURIComponent(docKey)}?format=${binary.extension}&download=1`;
    await triggerDirectHttpsUrlDownload(downloadUrl, fixedFileName);
    return { status: 'downloaded_for_wps', fileName: fixedFileName, format: binary.extension };
  }

  await triggerUniversalDownload({
    bytes: binary.bytes,
    filename: fixedFileName,
    mimeType: binary.mimeType,
  });
  return { status: 'downloaded_for_wps', fileName: fixedFileName, format: binary.extension };
}

export async function shareDirectlyToWpsApk(params: {
  docKey: WpsDocKey;
  buildBinary: (format: 'xls' | 'xlsx') => Promise<GeneratedWorkbookBinary>;
  token?: string;
  format?: 'xls' | 'xlsx';
}): Promise<'shared' | 'downloaded' | 'unsupported' | 'cancelled'> {
  const { docKey, buildBinary, token, format = 'xlsx' } = params;
  const binary = await buildBinary(format);
  const fixedFileName = `${WPS_SUGGESTED_NAMES[docKey]}.${binary.extension}`;
  const serverSynced = await syncCanonicalFileToServer(docKey, binary, token);

  if (supportsFileShareApi()) {
    const file = new File([new Uint8Array(binary.bytes)], fixedFileName, {
      type: binary.mimeType,
    });
    try {
      if (navigator.canShare({ files: [file] })) {
        await navigator.share({
          files: [file],
          title: fixedFileName,
          text: 'Buka langsung di aplikasi WPS Office',
        });
        return 'shared';
      }
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        return 'cancelled';
      }
    }
  }

  if (serverSynced) {
    const origin = getResolvedServerOrigin();
    const downloadUrl = `${origin}/api/wps/latest/${encodeURIComponent(docKey)}?format=${binary.extension}&download=1`;
    await triggerDirectHttpsUrlDownload(downloadUrl, fixedFileName);
    return 'downloaded';
  }

  if (isMobileOrWebView()) {
    await triggerUniversalDownload({
      bytes: binary.bytes,
      filename: fixedFileName,
      mimeType: binary.mimeType,
    });
    return 'downloaded';
  }

  return 'unsupported';
}

export async function silentAutoSyncLinkedWpsFile(params: {
  docKey: WpsDocKey;
  buildBinary: (format: 'xls' | 'xlsx') => Promise<GeneratedWorkbookBinary>;
  token?: string;
}): Promise<{ synced: boolean; fileName?: string }> {
  const meta = getWpsLinkMeta(params.docKey);
  if (!meta || !meta.autoSync) return { synced: false };

  const handle = await getStoredHandle(params.docKey);
  if (!handle) return { synced: false };

  const granted = await verifyWritePermission(handle, false);
  if (!granted) return { synced: false };

  const fmt: 'xls' | 'xlsx' = handle.name.toLowerCase().endsWith('.xls') ? 'xls' : 'xlsx';
  const binary = await params.buildBinary(fmt);
  try {
    await writeBinaryToHandle(handle, binary);
    await syncCanonicalFileToServer(params.docKey, binary, params.token);
    const all = readAllMeta();
    all[params.docKey] = {
      ...meta,
      fileName: handle.name,
      format: fmt,
      lastSyncedAt: new Date().toISOString(),
    };
    writeAllMeta(all);
    return { synced: true, fileName: handle.name };
  } catch {
    return { synced: false };
  }
}
