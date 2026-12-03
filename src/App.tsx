import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Bell,
  CheckCircle2,
  Moon,
  RotateCcw,
  ShoppingCart,
  Sun,
  Users,
  Warehouse,
  X,
} from 'lucide-react';
import { ActivityHistoryView } from './components/ActivityHistoryView';
import { MasterStokTable } from './components/MasterStokTable';
import { OcrScanPanel, OcrTargetMode } from './components/OcrScanPanel';
import { OrderBarangView } from './components/OrderBarangView';
import { PrepForm } from './components/PrepForm';
import { StockTransactionForm } from './components/StockTransactionForm';
import {
  AuthUser,
  MasterItem,
  OnlineUser,
  OrderFormState,
  UrgentAlert,
  UserWorkspaceDraft,
  WarehouseState,
  computeSisaStok,
  computeTotalGramasi,
  formatQty,
  getItemMinStok,
} from './types/inventory';
import { apiFetch, resolveWsUrl } from './utils/apiClient';

type ActiveTab = 'master' | 'masuk' | 'keluar' | 'prep' | 'order' | 'ocr' | 'riwayat';

interface ToastMessage {
  id: string;
  text: string;
  tone: 'success' | 'error' | 'warning';
}

const WAREHOUSE_BACKUP_KEY = 'msgc_warehouse_backup_v1';

function readWarehouseBackup(): { warehouse: WarehouseState; savedAt: string } | null {
  try {
    const raw = localStorage.getItem(WAREHOUSE_BACKUP_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as { warehouse?: WarehouseState; savedAt?: string };
    if (parsed?.warehouse && Array.isArray(parsed.warehouse.items) && parsed.warehouse.items.length > 0) {
      return { warehouse: parsed.warehouse, savedAt: parsed.savedAt || '' };
    }
  } catch {
    // ignore storage errors
  }
  return null;
}

export default function App() {
  const [darkMode, setDarkMode] = useState<boolean>(() => {
    try {
      return localStorage.getItem('msgc_theme') === 'dark';
    } catch {
      return false;
    }
  });

  const [loadingInitialState, setLoadingInitialState] = useState<boolean>(true);
  const token = 'open-workspace';
  const user: AuthUser = useMemo(
    () => ({ userId: 'Gudang Central', role: 'Operator Gudang' }),
    []
  );

  const [warehouse, setWarehouse] = useState<WarehouseState>({
    items: [],
    history: [],
    prepUnits: [],
    lastSavedAt: '',
  });
  const [onlineUsers, setOnlineUsers] = useState<OnlineUser[]>([]);
  const [registeredUsers, setRegisteredUsers] = useState<Array<{ userId: string; role: string }>>(
    []
  );
  const [restorableBackup, setRestorableBackup] = useState<{
    warehouse: WarehouseState;
    savedAt: string;
  } | null>(null);
  const [restoringSnapshot, setRestoringSnapshot] = useState(false);

  const [activeTab, setActiveTab] = useState<ActiveTab>('master');
  const [ocrInitialMode, setOcrInitialMode] = useState<OcrTargetMode>('MASUK');
  const [saveState, setSaveState] = useState<'saved' | 'saving'>('saved');

  const [toasts, setToasts] = useState<ToastMessage[]>([]);
  const [showAlertsPanel, setShowAlertsPanel] = useState(false);
  const [showOnlinePopover, setShowOnlinePopover] = useState(false);

  const wsRef = useRef<WebSocket | null>(null);
  const reconnectTimerRef = useRef<number | null>(null);
  const wsFailCountRef = useRef<number>(0);

  useEffect(() => {
    const root = document.documentElement;
    if (darkMode) {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
    try {
      localStorage.setItem('msgc_theme', darkMode ? 'dark' : 'light');
    } catch {
      // ignore storage errors
    }
  }, [darkMode]);

  const pushToast = useCallback((text: string, tone: ToastMessage['tone'] = 'success') => {
    const id = `${Date.now()}-${Math.random()}`;
    setToasts((prev) => [...prev.slice(-3), { id, text, tone }]);
    window.setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 5000);
  }, []);

  // Derive live urgent & low stock alerts from current Master Stok items
  const liveUrgentAlerts = useMemo<UrgentAlert[]>(() => {
    return warehouse.items
      .filter((item) => computeSisaStok(item) <= getItemMinStok(item))
      .map((item) => {
        const sisa = computeSisaStok(item);
        const minStok = getItemMinStok(item);
        const totalGram = computeTotalGramasi(item);
        const severity: UrgentAlert['severity'] =
          sisa < 0 ? 'negative' : sisa === 0 ? 'empty' : 'low';
        return {
          id: `live-${item.id}`,
          timestamp: item.updatedAt || warehouse.lastSavedAt || new Date().toISOString(),
          itemId: item.id,
          namaBarang: item.namaBarang,
          sisaStok: sisa,
          satHitung: item.satHitung,
          totalGramasi: totalGram,
          triggeredBy: 'Master Stok',
          severity,
          message:
            sisa < 0
              ? `MINUS (${formatQty(sisa)} sat / ${formatQty(totalGram)} ${item.satHitung})`
              : sisa === 0
              ? `HABIS (0 ${item.satHitung})`
              : `MENIPIS (${formatQty(sisa)} ≤ ${formatQty(minStok)})`,
        };
      });
  }, [warehouse.items, warehouse.lastSavedAt]);

  // Persist non-secret warehouse snapshot backup & check if server restarted clean
  useEffect(() => {
    if (warehouse.items.length === 0) return;
    if (warehouse.history.length > 0) {
      setRestorableBackup(null);
      try {
        localStorage.setItem(
          WAREHOUSE_BACKUP_KEY,
          JSON.stringify({
            warehouse,
            savedAt: new Date().toISOString(),
          })
        );
      } catch {
        // ignore quota errors
      }
    } else {
      const localSnap = readWarehouseBackup();
      if (localSnap && Array.isArray(localSnap.warehouse.history) && localSnap.warehouse.history.length > 0) {
        setRestorableBackup(localSnap);
      }
    }
  }, [warehouse]);

  const fetchInitialState = useCallback(async () => {
    try {
      const res = await apiFetch<{
        warehouse?: WarehouseState;
        onlineUsers?: OnlineUser[];
        registeredUsers?: Array<{ userId: string; role: string }>;
      }>('/api/state', { operatorId: user.userId });
      if (res.data.warehouse) setWarehouse(res.data.warehouse);
      if (res.data.onlineUsers && res.data.onlineUsers.length > 0) {
        setOnlineUsers(res.data.onlineUsers);
      } else {
        setOnlineUsers([
          {
            userId: user.userId,
            role: user.role,
            connectedAt: new Date().toISOString(),
            sessions: 1,
          },
        ]);
      }
      if (res.data.registeredUsers) setRegisteredUsers(res.data.registeredUsers);
    } catch {
      pushToast('Gagal memuat data awal.', 'error');
    } finally {
      setLoadingInitialState(false);
    }
  }, [user, pushToast]);

  useEffect(() => {
    let cancelled = false;
    const safetyTimer = window.setTimeout(() => {
      if (!cancelled) setLoadingInitialState(false);
    }, 5500);

    fetchInitialState();

    function connectWs() {
      if (cancelled) return;
      const wsUrl = resolveWsUrl(user.userId);
      if (!wsUrl) {
        setOnlineUsers([
          {
            userId: user.userId,
            role: user.role,
            connectedAt: new Date().toISOString(),
            sessions: 1,
          },
        ]);
        return;
      }
      let ws: WebSocket;
      try {
        ws = new WebSocket(wsUrl);
      } catch {
        return;
      }
      let opened = false;
      wsRef.current = ws;

      ws.onopen = () => {
        opened = true;
        wsFailCountRef.current = 0;
      };

      ws.onmessage = (event) => {
        try {
          const msg = JSON.parse(event.data) as {
            type: string;
            payload: {
              warehouse?: WarehouseState;
              onlineUsers?: OnlineUser[];
              registeredUsers?: Array<{ userId: string; role: string }>;
              urgentAlerts?: UrgentAlert[];
              activityNotice?: { userId: string; summary: string };
            };
          };

          if (msg.type === 'presence:update' && msg.payload.onlineUsers) {
            setOnlineUsers(msg.payload.onlineUsers);
          }

          if (msg.type === 'state:sync') {
            if (msg.payload.warehouse) {
              setWarehouse(msg.payload.warehouse);
              setSaveState('saved');
            }
            if (msg.payload.onlineUsers) {
              setOnlineUsers(msg.payload.onlineUsers);
            }
            if (msg.payload.registeredUsers) {
              setRegisteredUsers(msg.payload.registeredUsers);
            }
            if (
              msg.payload.activityNotice &&
              msg.payload.activityNotice.userId !== user?.userId
            ) {
              pushToast(msg.payload.activityNotice.summary, 'success');
            }
            if (msg.payload.urgentAlerts && msg.payload.urgentAlerts.length > 0) {
              const first = msg.payload.urgentAlerts[0];
              const extra =
                msg.payload.urgentAlerts.length > 1
                  ? ` (+${msg.payload.urgentAlerts.length - 1} item lainnya)`
                  : '';
              pushToast(`Peringatan Stok: ${first.message}${extra}`, 'warning');
            }
          }
        } catch {
          // ignore malformed frames
        }
      };

      ws.onclose = () => {
        if (cancelled) return;
        if (!opened) {
          wsFailCountRef.current += 1;
        }
        if (wsFailCountRef.current >= 4) {
          return;
        }
        const delay = Math.min(25000, 3000 * Math.pow(2, wsFailCountRef.current));
        reconnectTimerRef.current = window.setTimeout(connectWs, delay);
      };
    }

    connectWs();

    return () => {
      cancelled = true;
      window.clearTimeout(safetyTimer);
      if (reconnectTimerRef.current) window.clearTimeout(reconnectTimerRef.current);
      if (wsRef.current) {
        wsRef.current.close();
        wsRef.current = null;
      }
    };
  }, [user, fetchInitialState, pushToast]);

  const apiRequest = useCallback(
    async <T = unknown>(url: string, method: string, body?: unknown): Promise<T> => {
      setSaveState('saving');
      try {
        const res = await apiFetch<T & { error?: string; warehouse?: WarehouseState }>(url, {
          method,
          body,
          token,
          operatorId: user.userId,
        });
        if (!res.ok) {
          throw new Error(res.data.error || 'Permintaan gagal diproses.');
        }
        if (res.data.warehouse) {
          setWarehouse(res.data.warehouse);
        }
        setSaveState('saved');
        return res.data as T;
      } catch (err) {
        setSaveState('saved');
        const message = err instanceof Error ? err.message : 'Terjadi kesalahan server.';
        pushToast(message, 'error');
        throw err;
      }
    },
    [token, user, pushToast]
  );

  async function handleStockSubmit(
    direction: 'MASUK' | 'KELUAR',
    entries: Array<{
      itemId: string;
      fullPacks: number;
      partialPackCount: number;
      partialContent: number;
      keterangan: string;
      viaOcr?: boolean;
      isPackMismatch?: boolean;
    }>,
    transactionDate?: string
  ) {
    const res = await apiRequest<{ urgentAlerts?: UrgentAlert[] }>(
      '/api/transactions/stock',
      'POST',
      { direction, entries, transactionDate }
    );
    pushToast(
      `${entries.length} transaksi ${
        direction === 'MASUK' ? 'Barang Masuk' : 'Barang Keluar'
      } tersimpan otomatis.`,
      'success'
    );
    if (res.urgentAlerts && res.urgentAlerts.length > 0) {
      pushToast(
        `Stok perlu perhatian: ${res.urgentAlerts[0].namaBarang} (${formatQty(
          res.urgentAlerts[0].sisaStok
        )} sat)`,
        'warning'
      );
    }
  }

  async function handlePrepSubmit(
    entries: Array<{
      itemId: string;
      prepSatuan: string;
      gramasiTersedia: number;
      gramasiBelumTersedia: number;
      packDeduction?: number;
      keterangan: string;
      viaOcr?: boolean;
    }>
  ) {
    const res = await apiRequest<{ urgentAlerts?: UrgentAlert[] }>(
      '/api/transactions/prep',
      'POST',
      { entries }
    );
    pushToast(
      `${entries.length} data [PREP] dapur tersimpan & otomatis memotong Master Stok.`,
      'success'
    );
    if (res.urgentAlerts && res.urgentAlerts.length > 0) {
      pushToast(
        `Stok menipis/habis setelah prep: ${res.urgentAlerts[0].namaBarang}!`,
        'warning'
      );
    }
  }

  async function handleAddPrepUnit(unit: string) {
    const res = await apiRequest<{ prepUnits: string[] }>('/api/prep-units', 'POST', { unit });
    setWarehouse((prev) => ({ ...prev, prepUnits: res.prepUnits }));
    pushToast(`Satuan "${unit}" ditambahkan ke daftar prep.`, 'success');
  }

  async function handleUpdateItem(id: string, patch: Partial<MasterItem>) {
    await apiRequest(`/api/master/items/${id}`, 'PATCH', patch);
    pushToast('Perubahan Master Barang tersimpan otomatis.', 'success');
  }

  async function handleAddItem(payload: {
    kategori: string;
    namaBarang: string;
    isiPerSat: number;
    satHitung: string;
    stokAwal: number;
    minStok: number;
    keterangan: string;
  }): Promise<MasterItem> {
    const res = await apiRequest<{ item: MasterItem }>('/api/master/items', 'POST', payload);
    pushToast(
      `Baris #${res.item.no} (${res.item.namaBarang}) otomatis masuk ke Master Stok Gudang.`,
      'success'
    );
    return res.item;
  }

  async function handleDeleteItem(id: string) {
    await apiRequest(`/api/master/items/${id}`, 'DELETE');
    pushToast('Barang dihapus dari Master Stok.', 'success');
  }

  async function handleSyncExcelRows(rows: unknown[], fileName: string) {
    const res = await apiRequest<{ updatedCount: number; addedCount: number }>(
      '/api/master/sync-excel',
      'POST',
      { rows, fileName }
    );
    return res;
  }

  const handleSaveOrderForm = useCallback(
    async (form: OrderFormState, silent = false) => {
      await apiRequest('/api/orders/form', 'PUT', { ...form, silent });
    },
    [apiRequest]
  );

  const handleSaveDrafts = useCallback(
    async (draftPatch: Partial<UserWorkspaceDraft>) => {
      if (!token) return;
      setSaveState('saving');
      try {
        const res = await apiFetch<{
          draft?: UserWorkspaceDraft;
          lastSavedAt?: string;
        }>('/api/drafts', {
          method: 'PUT',
          token,
          operatorId: user.userId,
          body: draftPatch,
        });
        const savedDraft = res.data.draft;
        if (res.ok && savedDraft && user) {
          setWarehouse((prev) => ({
            ...prev,
            lastSavedAt: res.data.lastSavedAt || prev.lastSavedAt,
            userDrafts: {
              ...(prev.userDrafts || {}),
              [user.userId]: savedDraft,
            },
          }));
        }
      } catch {
        // non-blocking auto-save
      } finally {
        setSaveState('saved');
      }
    },
    [token, user]
  );

  async function handleRestoreSnapshot() {
    if (!restorableBackup) return;
    setRestoringSnapshot(true);
    try {
      await apiRequest('/api/warehouse/restore-snapshot', 'POST', {
        warehouse: restorableBackup.warehouse,
      });
      setRestorableBackup(null);
      pushToast('Data terakhir berhasil dipulihkan ke server!', 'success');
    } finally {
      setRestoringSnapshot(false);
    }
  }

  async function handleLogOrder(payload: {
    poNumber: string;
    format: string;
    itemCount: number;
    summary: string;
  }) {
    await apiRequest('/api/orders/log', 'POST', payload);
  }

  const masukLogs = useMemo(
    () => warehouse.history.filter((h) => h.type === 'MASUK'),
    [warehouse.history]
  );
  const keluarLogs = useMemo(
    () => warehouse.history.filter((h) => h.type === 'KELUAR'),
    [warehouse.history]
  );
  const prepLogs = useMemo(
    () => warehouse.history.filter((h) => h.type === 'PREP'),
    [warehouse.history]
  );

  if (loadingInitialState && warehouse.items.length === 0) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50 dark:bg-slate-950 text-slate-600 dark:text-slate-300 text-sm font-medium">
        Memuat data gudang...
      </div>
    );
  }

  const lastSavedText = warehouse.lastSavedAt
    ? new Date(warehouse.lastSavedAt).toLocaleTimeString('id-ID', {
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
      })
    : '—';

  const tabs: Array<{ id: ActiveTab; label: string }> = [
    { id: 'master', label: 'Master Stok Gudang' },
    { id: 'masuk', label: '+ Barang Masuk' },
    { id: 'keluar', label: '- Barang Keluar' },
    { id: 'prep', label: 'Form Prep Dapur' },
    {
      id: 'order',
      label:
        liveUrgentAlerts.length > 0
          ? `Order Barang (${liveUrgentAlerts.length})`
          : 'Order Barang',
    },
    { id: 'ocr', label: 'Scan Foto / Salin Teks' },
    { id: 'riwayat', label: 'Riwayat User' },
  ];

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 transition-colors">
      {/* Top Bar */}
      <header className="sticky top-0 z-30 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800">
        <div className="max-w-[1600px] mx-auto px-4 sm:px-6 py-3 flex items-center justify-between gap-4">
          {/* Brand */}
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-[#1B365D] text-white flex items-center justify-center shrink-0">
              <Warehouse className="w-4 h-4" />
            </div>
            <span className="font-display font-bold text-sm sm:text-base tracking-tight whitespace-nowrap truncate">
              MASTER STOK GUDANG CENTRAL
            </span>
          </div>

          {/* Real-Time Online Presence & Controls */}
          <div className="flex items-center gap-2 sm:gap-3 shrink-0">
            <div className="hidden xl:flex items-center gap-1.5 text-xs text-slate-500 dark:text-slate-400 whitespace-nowrap">
              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
              <span>
                {saveState === 'saving'
                  ? 'Menyimpan...'
                  : `Tersimpan otomatis (${lastSavedText})`}
              </span>
            </div>

            {/* Online Users Real-Time Presence */}
            <div className="relative">
              <button
                type="button"
                onClick={() => setShowOnlinePopover((v) => !v)}
                className="inline-flex items-center gap-2 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/80 hover:bg-slate-100 dark:hover:bg-slate-800 text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
              >
                <span className="w-2 h-2 rounded-full bg-emerald-500 shrink-0" />
                <Users className="w-3.5 h-3.5 text-slate-500 dark:text-slate-400" />
                <span className="font-mono-num">{onlineUsers.length} Online</span>
                <span className="hidden md:inline text-slate-500 dark:text-slate-400 font-normal truncate max-w-[200px]">
                  ({onlineUsers.map((u) => u.userId).join(', ') || user.userId})
                </span>
              </button>

              {showOnlinePopover && (
                <div className="absolute right-0 mt-2 w-72 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 shadow-lg p-3.5 z-50 space-y-2.5">
                  <div className="flex items-center justify-between border-b border-slate-100 dark:border-slate-800 pb-2">
                    <span className="text-xs font-bold text-slate-900 dark:text-white">
                      Pengguna Aktif Real-Time ({onlineUsers.length})
                    </span>
                    <button
                      type="button"
                      onClick={() => setShowOnlinePopover(false)}
                      className="text-slate-400 hover:text-slate-600"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                  <ul className="space-y-2 max-h-60 overflow-y-auto">
                    {onlineUsers.map((ou) => (
                      <li key={ou.userId} className="flex items-center justify-between text-xs py-1">
                        <div className="flex items-center gap-2">
                          <span className="w-2 h-2 rounded-full bg-emerald-500 shrink-0" />
                          <span className="font-mono-num font-bold text-slate-900 dark:text-white">
                            {ou.userId}
                          </span>
                        </div>
                        <span className="text-slate-500 dark:text-slate-400">
                          {ou.role} · Online
                        </span>
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </div>

            {/* Real-Time Urgent & Low Stock Bell */}
            <div className="relative">
              <button
                type="button"
                onClick={() => setShowAlertsPanel((v) => !v)}
                aria-label="Notifikasi Stok Menipis & Mendesak"
                className={`relative inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  liveUrgentAlerts.length > 0
                    ? 'border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/60 text-amber-900 dark:text-amber-200'
                    : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200'
                }`}
              >
                <Bell className="w-4 h-4" />
                {liveUrgentAlerts.length > 0 && (
                  <span className="font-mono-num">{liveUrgentAlerts.length}</span>
                )}
              </button>

              {showAlertsPanel && (
                <div className="absolute right-0 mt-2 w-80 sm:w-96 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 shadow-lg p-4 z-50 space-y-3">
                  <div className="flex items-center justify-between border-b border-slate-100 dark:border-slate-800 pb-2">
                    <span className="text-xs font-bold text-slate-900 dark:text-white flex items-center gap-1.5">
                      <AlertTriangle className="w-4 h-4 text-amber-600" />
                      <span>Stok Menipis &amp; Habis ({liveUrgentAlerts.length})</span>
                    </span>
                    <button
                      type="button"
                      onClick={() => setShowAlertsPanel(false)}
                      className="text-slate-400 hover:text-slate-600"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>
                  {liveUrgentAlerts.length === 0 ? (
                    <p className="text-xs text-slate-500 dark:text-slate-400 py-4 text-center">
                      Semua item stok aman di atas batas minimum.
                    </p>
                  ) : (
                    <>
                      <ul className="divide-y divide-slate-100 dark:divide-slate-800 max-h-64 overflow-y-auto">
                        {liveUrgentAlerts.map((alert) => (
                          <li
                            key={alert.id}
                            className="py-2 flex items-center justify-between gap-2 text-xs"
                          >
                            <span className="font-semibold text-slate-900 dark:text-slate-100">
                              {alert.namaBarang}
                            </span>
                            <span
                              className={`font-mono-num font-bold shrink-0 ${
                                alert.severity === 'negative'
                                  ? 'text-rose-600 dark:text-rose-400'
                                  : alert.severity === 'empty'
                                  ? 'text-amber-700 dark:text-amber-400'
                                  : 'text-orange-700 dark:text-orange-400'
                              }`}
                            >
                              {alert.message}
                            </span>
                          </li>
                        ))}
                      </ul>
                      <button
                        type="button"
                        onClick={() => {
                          setShowAlertsPanel(false);
                          setActiveTab('order');
                        }}
                        className="w-full inline-flex items-center justify-center gap-2 py-2 px-3 rounded-lg bg-[#1B365D] dark:bg-sky-600 text-white text-xs font-semibold hover:opacity-95"
                      >
                        <ShoppingCart className="w-3.5 h-3.5" />
                        <span>Buka Halaman Order Barang</span>
                      </button>
                    </>
                  )}
                </div>
              )}
            </div>

            {/* Dark Mode Toggle */}
            <button
              type="button"
              onClick={() => setDarkMode((d) => !d)}
              aria-label={darkMode ? 'Aktifkan mode terang' : 'Aktifkan mode gelap'}
              className="p-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-700 transition-colors shrink-0"
            >
              {darkMode ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
            </button>

            {/* Operator Badge */}
            <div className="hidden sm:flex items-center gap-2 pl-2 border-l border-slate-200 dark:border-slate-700">
              <div className="text-right">
                <div className="text-xs font-mono-num font-bold text-slate-900 dark:text-white leading-tight">
                  {user.userId}
                </div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400 leading-tight">
                  {user.role}
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Clean Top Navigation Tabs */}
        <nav
          aria-label="Navigasi Modul Gudang"
          className="max-w-[1600px] mx-auto px-4 sm:px-6 flex items-center gap-1 overflow-x-auto border-t border-slate-100 dark:border-slate-800/80 sheet-scroll"
        >
          {tabs.map((tab) => {
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setActiveTab(tab.id)}
                className={`px-3.5 py-2.5 text-xs sm:text-sm font-semibold border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                  active
                    ? 'border-[#1B365D] dark:border-sky-400 text-[#1B365D] dark:text-sky-300 bg-slate-50/80 dark:bg-slate-800/40'
                    : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white hover:bg-slate-50 dark:hover:bg-slate-800/20'
                }`}
              >
                {tab.label}
              </button>
            );
          })}
        </nav>
      </header>

      {/* Main Content */}
      <main className="flex-1 max-w-[1600px] w-full mx-auto px-4 sm:px-6 py-5 sm:py-6 space-y-4">
        {restorableBackup && (
          <div className="p-3.5 rounded-xl border border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/40 flex flex-wrap items-center justify-between gap-3">
            <div className="text-xs sm:text-sm text-amber-950 dark:text-amber-100">
              Ditemukan cadangan otomatis lokal ({restorableBackup.warehouse.history.length} catatan
              riwayat, terakhir disimpan{' '}
              {restorableBackup.savedAt
                ? new Date(restorableBackup.savedAt).toLocaleString('id-ID')
                : 'baru saja'}
              ).
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={restoringSnapshot}
                onClick={handleRestoreSnapshot}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-amber-700 hover:bg-amber-800 text-white text-xs font-semibold cursor-pointer disabled:opacity-50"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>
                  {restoringSnapshot ? 'Memulihkan...' : 'Pulihkan Data Terakhir Tersimpan'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => setRestorableBackup(null)}
                className="px-2.5 py-1.5 rounded-lg border border-amber-300 dark:border-amber-700 text-xs font-semibold text-amber-900 dark:text-amber-200 cursor-pointer"
              >
                Abaikan
              </button>
            </div>
          </div>
        )}

        {activeTab === 'master' && (
          <MasterStokTable
            items={warehouse.items}
            userId={user.userId}
            token={token}
            onUpdateItem={handleUpdateItem}
            onAddItem={handleAddItem}
            onDeleteItem={handleDeleteItem}
            onSyncExcelRows={handleSyncExcelRows}
            onGoToOrder={() => setActiveTab('order')}
            onNotify={(msg, tone = 'success') => pushToast(msg, tone)}
          />
        )}

        {activeTab === 'masuk' && (
          <StockTransactionForm
            key="masuk"
            direction="MASUK"
            items={warehouse.items}
            recentLogs={masukLogs}
            userId={user.userId}
            token={token}
            initialDraftQueue={warehouse.userDrafts?.[user.userId]?.masukQueue}
            onSaveQueueDraft={(q) => handleSaveDrafts({ masukQueue: q })}
            onSubmitEntries={(entries, transactionDate) =>
              handleStockSubmit('MASUK', entries, transactionDate)
            }
            onOpenOcr={(mode) => {
              setOcrInitialMode(mode);
              setActiveTab('ocr');
            }}
            onNotify={(msg, tone = 'success') => pushToast(msg, tone)}
          />
        )}

        {activeTab === 'keluar' && (
          <StockTransactionForm
            key="keluar"
            direction="KELUAR"
            items={warehouse.items}
            recentLogs={keluarLogs}
            userId={user.userId}
            token={token}
            initialDraftQueue={warehouse.userDrafts?.[user.userId]?.keluarQueue}
            onSaveQueueDraft={(q) => handleSaveDrafts({ keluarQueue: q })}
            onSubmitEntries={(entries, transactionDate) =>
              handleStockSubmit('KELUAR', entries, transactionDate)
            }
            onOpenOcr={(mode) => {
              setOcrInitialMode(mode);
              setActiveTab('ocr');
            }}
            onNotify={(msg, tone = 'success') => pushToast(msg, tone)}
          />
        )}

        {activeTab === 'prep' && (
          <PrepForm
            items={warehouse.items}
            prepUnits={warehouse.prepUnits}
            prepHistory={prepLogs}
            userId={user.userId}
            token={token}
            initialDraft={warehouse.userDrafts?.[user.userId]?.prep}
            onSavePrepDraft={(prepDraft) => handleSaveDrafts({ prep: prepDraft })}
            onAddPrepUnit={handleAddPrepUnit}
            onSubmitPrepBatch={handlePrepSubmit}
            onOpenOcr={() => {
              setOcrInitialMode('PREP');
              setActiveTab('ocr');
            }}
            onNotify={(msg, tone = 'success') => pushToast(msg, tone)}
          />
        )}

        {activeTab === 'order' && (
          <OrderBarangView
            items={warehouse.items}
            orderForm={warehouse.orderForm}
            userId={user.userId}
            token={token}
            onSaveOrderForm={handleSaveOrderForm}
            onLogOrder={handleLogOrder}
            onNotify={(msg, tone = 'success') => pushToast(msg, tone)}
          />
        )}

        {activeTab === 'ocr' && (
          <OcrScanPanel
            items={warehouse.items}
            prepUnits={warehouse.prepUnits}
            token={token}
            initialMode={ocrInitialMode}
            onWarehouseUpdated={(w) => setWarehouse(w)}
            onAddMasterItem={handleAddItem}
            onConfirmStock={handleStockSubmit}
            onConfirmPrep={handlePrepSubmit}
            onNotify={(msg, tone = 'success') => pushToast(msg, tone)}
          />
        )}

        {activeTab === 'riwayat' && (
          <ActivityHistoryView
            history={warehouse.history}
            registeredUsers={registeredUsers}
            currentUserId={user.userId}
            token={token}
            onNotify={(msg, tone = 'success') => pushToast(msg, tone)}
          />
        )}
      </main>

      {/* Real-Time Toast Notifications */}
      {toasts.length > 0 && (
        <div
          aria-live="polite"
          className="fixed bottom-4 right-4 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none px-4 sm:px-0"
        >
          {toasts.map((toast) => (
            <div
              key={toast.id}
              className={`pointer-events-auto p-3.5 rounded-xl border shadow-lg flex items-start justify-between gap-3 text-xs sm:text-sm font-medium ${
                toast.tone === 'error'
                  ? 'bg-rose-50 dark:bg-rose-950 border-rose-200 dark:border-rose-800 text-rose-900 dark:text-rose-100'
                  : toast.tone === 'warning'
                  ? 'bg-amber-50 dark:bg-amber-950 border-amber-300 dark:border-amber-700 text-amber-950 dark:text-amber-100'
                  : 'bg-white dark:bg-slate-900 border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100'
              }`}
            >
              <span>{toast.text}</span>
              <button
                type="button"
                onClick={() => setToasts((prev) => prev.filter((t) => t.id !== toast.id))}
                className="text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 shrink-0"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
