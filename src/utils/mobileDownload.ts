import { apiFetch, getResolvedServerOrigin } from './apiClient';

function isAndroidOrWebView(): boolean {
  if (typeof navigator === 'undefined' || typeof window === 'undefined') return false;
  const ua = (navigator.userAgent || '').toLowerCase();
  const isAndroid = ua.includes('android');
  const isWebView =
    ua.includes('; wv)') ||
    ua.includes('websitetoapp') ||
    ua.includes('webintoapp') ||
    (isAndroid && ua.includes('version/4.0'));
  const proto = window.location.protocol;
  const staticWebView =
    proto === 'file:' ||
    proto === 'capacitor:' ||
    proto === 'ionic:' ||
    proto === 'content:' ||
    window.location.hostname === 'appassets.androidplatform.net';
  return isAndroid || isWebView || staticWebView;
}

export function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

async function toBytesAndBlob(payload: {
  bytes?: Uint8Array;
  blob?: Blob;
  dataUrl?: string;
  text?: string;
  mimeType: string;
}): Promise<{ bytes: Uint8Array; blob: Blob }> {
  if (payload.bytes) {
    const copy = new Uint8Array(payload.bytes.byteLength);
    copy.set(payload.bytes);
    return {
      bytes: copy,
      blob: new Blob([copy.buffer], { type: payload.mimeType }),
    };
  }

  if (payload.blob) {
    const arr = await payload.blob.arrayBuffer();
    return {
      bytes: new Uint8Array(arr),
      blob: payload.blob,
    };
  }

  if (payload.dataUrl) {
    const commaIdx = payload.dataUrl.indexOf(',');
    if (commaIdx !== -1) {
      const b64 = payload.dataUrl.slice(commaIdx + 1);
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      return {
        bytes,
        blob: new Blob([bytes.buffer], { type: payload.mimeType }),
      };
    }
  }

  const encoder = new TextEncoder();
  const bytes = encoder.encode(payload.text || '');
  return {
    bytes,
    blob: new Blob([bytes.buffer], { type: payload.mimeType }),
  };
}

function triggerAnchorHref(href: string, filename?: string): void {
  const link = document.createElement('a');
  link.href = href;
  if (filename) {
    link.download = filename;
  }
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

/**
 * Reliable file downloader for BOTH desktop browsers AND Android WebsiteToApp WebViews.
 * On Android WebView / WebsiteToApp, `blob:` URLs cannot be handled by Android's DownloadManager,
 * so we stage the file briefly on `/api/exports/prepare` and trigger a real `https://` attachment URL.
 */
export async function triggerUniversalDownload(payload: {
  bytes?: Uint8Array;
  blob?: Blob;
  dataUrl?: string;
  text?: string;
  filename: string;
  mimeType: string;
}): Promise<'server_url' | 'shared' | 'blob'> {
  const { bytes, blob } = await toBytesAndBlob(payload);

  // 1. On Android / WebView / APK, use HTTPS download relay first so WebsiteToApp DownloadManager handles it cleanly
  if (isAndroidOrWebView() && bytes.byteLength <= 12_000_000) {
    try {
      const res = await apiFetch<{ downloadPath?: string }>('/api/exports/prepare', {
        method: 'POST',
        body: {
          filename: payload.filename,
          mimeType: payload.mimeType,
          base64Data: uint8ToBase64(bytes),
        },
        timeoutMs: 12000,
      });

      if (res.ok && res.source === 'server' && res.data?.downloadPath) {
        const base = getResolvedServerOrigin();
        const fullUrl = res.data.downloadPath.startsWith('http')
          ? res.data.downloadPath
          : `${base}${res.data.downloadPath}`;
        triggerAnchorHref(fullUrl, payload.filename);
        return 'server_url';
      }
    } catch {
      // fall through to Web Share / Blob fallbacks below
    }

    // 2. If offline on Android/mobile, try native Web Share Sheet with the actual file
    if (typeof navigator !== 'undefined' && typeof navigator.share === 'function') {
      try {
        const file = new File([new Uint8Array(bytes)], payload.filename, {
          type: payload.mimeType,
        });
        if (!navigator.canShare || navigator.canShare({ files: [file] })) {
          await navigator.share({
            files: [file],
            title: payload.filename,
          });
          return 'shared';
        }
      } catch {
        // fall through to delayed blob URL
      }
    }
  }

  // 3. Desktop or offline fallback: create Blob URL with safe 60-second revoke (never immediate!)
  const url = URL.createObjectURL(blob);
  triggerAnchorHref(url, payload.filename);
  window.setTimeout(() => {
    try {
      URL.revokeObjectURL(url);
    } catch {
      // ignore
    }
  }, 60_000);
  return 'blob';
}

export async function triggerDirectHttpsUrlDownload(url: string, filename: string): Promise<void> {
  triggerAnchorHref(url, filename);
}

export async function copyTextSafely(text: string): Promise<boolean> {
  try {
    if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // fallback to execCommand below
  }

  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.left = '-9999px';
    textarea.style.top = '0';
    document.body.appendChild(textarea);
    textarea.focus();
    textarea.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(textarea);
    return ok;
  } catch {
    return false;
  }
}

export async function openWhatsAppSafely(
  message: string,
  onNotify?: (msg: string, tone?: 'success' | 'error' | 'warning') => void
): Promise<void> {
  const copied = await copyTextSafely(message);

  // Truncate URL payload gracefully if huge to prevent Android Intent TransactionTooLargeException
  const safeUrlMessage =
    message.length > 3600 ? `${message.slice(0, 3550)}\n...(lanjutan sudah disalin ke clipboard)` : message;
  const waUrl = `https://api.whatsapp.com/send?text=${encodeURIComponent(safeUrlMessage)}`;

  if (isAndroidOrWebView()) {
    // In WebsiteToApp APK, native links without target="_blank" trigger shouldOverrideUrlLoading -> WhatsApp
    // Or if navigator.share is supported inside WebView, share sheet lets user pick WhatsApp directly without leaving the page
    if (typeof navigator !== 'undefined' && typeof navigator.share === 'function') {
      try {
        await navigator.share({ text: message });
        return;
      } catch (err) {
        if (err instanceof DOMException && err.name === 'AbortError') {
          return;
        }
      }
    }

    if (copied && onNotify) {
      onNotify('Membuka WhatsApp... Pesan juga sudah disalin otomatis ke clipboard.', 'success');
    }
    triggerAnchorHref(waUrl);
    return;
  }

  // Desktop / standard browser
  const link = document.createElement('a');
  link.href = waUrl;
  link.target = '_blank';
  link.rel = 'noopener noreferrer';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);

  if (copied && onNotify) {
    onNotify('Membuka WhatsApp (pesan juga disalin ke clipboard).', 'success');
  }
}
