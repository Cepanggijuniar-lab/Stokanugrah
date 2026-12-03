import { useCallback, useEffect, useState } from 'react';
import { GeneratedWorkbookBinary } from '../utils/excelSync';
import {
  WpsDocKey,
  WpsLinkMeta,
  getWpsLinkMeta,
  isRunningInIframe,
  saveToSameWpsFile,
  setWpsAutoSyncPreference,
  shareDirectlyToWpsApk,
  silentAutoSyncLinkedWpsFile,
  supportsFileShareApi,
} from '../utils/wpsDirectSync';

export function useWpsDirectSync(params: {
  docKey: WpsDocKey;
  buildBinary: (format: 'xls' | 'xlsx') => Promise<GeneratedWorkbookBinary>;
  token?: string;
  onNotify: (msg: string, tone?: 'success' | 'error') => void;
}) {
  const { docKey, buildBinary, token, onNotify } = params;
  const [meta, setMeta] = useState<WpsLinkMeta | null>(() => getWpsLinkMeta(docKey));
  const [wpsBusy, setWpsBusy] = useState(false);

  const inIframe = isRunningInIframe();
  const canShareApk = supportsFileShareApi();

  useEffect(() => {
    setMeta(getWpsLinkMeta(docKey));
  }, [docKey]);

  const refreshMeta = useCallback(() => {
    setMeta(getWpsLinkMeta(docKey));
  }, [docKey]);

  const handleSaveSameWps = useCallback(
    async (forcePickNew = false) => {
      setWpsBusy(true);
      try {
        const res = await saveToSameWpsFile({
          docKey,
          buildBinary,
          token,
          forcePickNew,
        });
        refreshMeta();

        if (res.status === 'saved_in_place') {
          onNotify(
            `Berhasil simpan langsung ke file WPS yang sama (${res.fileName}) tanpa download baru.`,
            'success'
          );
        } else if (res.status === 'linked_and_saved') {
          onNotify(
            `File "${res.fileName}" ditautkan & tersimpan! Simpan berikutnya otomatis menimpa file yang sama.`,
            'success'
          );
        } else if (res.status === 'shared_to_apk') {
          onNotify(
            `File ${res.fileName} dikirim ke APK WPS Office tanpa download ganda.`,
            'success'
          );
        } else if (res.status === 'downloaded_for_wps') {
          onNotify(
            `File tetap "${res.fileName}" tersimpan ke folder Download HP — buka langsung di aplikasi WPS Office.`,
            'success'
          );
        } else if (res.status === 'file_locked') {
          onNotify(res.message, 'error');
        } else if (res.status === 'needs_full_tab') {
          onNotify(
            inIframe
              ? 'Tersinkron ke server. Buka lewat "Tab Penuh PC" atau "Buka di APK WPS" untuk simpan di file yang sama tanpa download.'
              : 'Gunakan "Buka di APK WPS" atau browser Chrome/Edge PC untuk simpan langsung ke file WPS yang sama.',
            'success'
          );
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Gagal menyimpan langsung ke file WPS.';
        onNotify(msg, 'error');
      } finally {
        setWpsBusy(false);
      }
    },
    [docKey, buildBinary, token, refreshMeta, onNotify, inIframe]
  );

  const handleToggleWpsAutoSync = useCallback(() => {
    const current = getWpsLinkMeta(docKey);
    if (!current) return;
    const next = setWpsAutoSyncPreference(docKey, !current.autoSync);
    setMeta(next);
    if (next?.autoSync) {
      onNotify(
        `Auto-Sync WPS aktif — setiap perubahan otomatis memperbarui "${next.fileName}".`,
        'success'
      );
    } else {
      onNotify('Auto-Sync WPS dimatikan sementara.', 'success');
    }
  }, [docKey, onNotify]);

  const handleShareWpsApk = useCallback(async () => {
    setWpsBusy(true);
    try {
      const status = await shareDirectlyToWpsApk({
        docKey,
        buildBinary,
        token,
      });
      if (status === 'shared') {
        onNotify('Dokumen dikirim ke aplikasi WPS Office.', 'success');
      } else if (status === 'downloaded') {
        onNotify(
          'File WPS diunduh ke folder Download HP — ketuk notifikasi download untuk membuka di WPS Office.',
          'success'
        );
      } else if (status === 'unsupported') {
        onNotify(
          'Browser ini belum mendukung kirim langsung ke APK WPS. Gunakan Chrome/Android atau Save WPS di tab penuh PC.',
          'error'
        );
      }
    } finally {
      setWpsBusy(false);
    }
  }, [docKey, buildBinary, token, onNotify]);

  const triggerAutoSync = useCallback(async () => {
    const res = await silentAutoSyncLinkedWpsFile({
      docKey,
      buildBinary,
      token,
    });
    if (res.synced) {
      refreshMeta();
    }
  }, [docKey, buildBinary, token, refreshMeta]);

  return {
    wpsLinkedName: meta?.fileName || null,
    wpsAutoSync: Boolean(meta?.autoSync),
    wpsBusy,
    inIframe,
    canShareApk,
    handleSaveSameWps,
    handleToggleWpsAutoSync,
    handleShareWpsApk,
    triggerAutoSync,
  };
}
