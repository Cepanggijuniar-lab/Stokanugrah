import { handleLocalApiRequest } from './localWarehouseEngine';

export const PUBLIC_APP_ORIGIN =
  'https://ais-pre-l2xvlttzl2fcz3e2gjqeer-640639134158.asia-east1.run.app';

export interface ApiFetchOptions {
  method?: string;
  body?: unknown;
  token?: string;
  operatorId?: string;
  timeoutMs?: number;
}

export interface ApiFetchResult<T = Record<string, unknown>> {
  ok: boolean;
  status: number;
  data: T;
  source: 'server' | 'local';
}

let activeApiOrigin: string | null = null;
let localFallbackUntil = 0;

function isStaticWebViewOrigin(): boolean {
  if (typeof window === 'undefined') return false;
  const { protocol, hostname, origin } = window.location;
  if (
    protocol === 'file:' ||
    protocol === 'capacitor:' ||
    protocol === 'ionic:' ||
    protocol === 'content:' ||
    protocol === 'about:'
  ) {
    return true;
  }
  if (hostname === 'appassets.androidplatform.net') return true;
  if (!origin || origin === 'null') return true;
  return false;
}

function getConfiguredBaseUrl(): string {
  try {
    const envObj = (import.meta as ImportMeta & { env?: Record<string, string | undefined> }).env;
    const raw = envObj?.VITE_API_BASE_URL?.trim();
    if (raw) return raw.replace(/\/+$/, '');
  } catch {
    // ignore
  }
  return '';
}

export function getResolvedServerOrigin(): string {
  if (activeApiOrigin) return activeApiOrigin;
  const configured = getConfiguredBaseUrl();
  if (configured) return configured;
  if (typeof window !== 'undefined' && !isStaticWebViewOrigin()) {
    const origin = window.location.origin.replace(/\/+$/, '');
    if (origin.startsWith('http://') || origin.startsWith('https://')) {
      return origin;
    }
  }
  return PUBLIC_APP_ORIGIN;
}

function getCandidateOrigins(): string[] {
  const configured = getConfiguredBaseUrl();
  const candidates: string[] = [];

  if (configured) {
    candidates.push(configured);
  }

  if (typeof window !== 'undefined' && !isStaticWebViewOrigin()) {
    candidates.push('');
    const currentOrigin = window.location.origin.replace(/\/+$/, '');
    if (currentOrigin !== PUBLIC_APP_ORIGIN) {
      candidates.push(PUBLIC_APP_ORIGIN);
    }
  } else {
    candidates.push(PUBLIC_APP_ORIGIN);
  }

  const deduped = Array.from(new Set(candidates));
  if (activeApiOrigin !== null && deduped.includes(activeApiOrigin)) {
    return [activeApiOrigin, ...deduped.filter((c) => c !== activeApiOrigin)];
  }
  return deduped;
}

async function parseSafeJson(
  res: Response
): Promise<{ isJson: boolean; data: Record<string, unknown> | null }> {
  const contentType = (res.headers.get('content-type') || '').toLowerCase();
  const rawText = await res.text();
  const trimmed = rawText.trim();

  if (!trimmed) {
    return {
      isJson: contentType.includes('application/json'),
      data: contentType.includes('application/json') ? {} : null,
    };
  }

  const looksLikeJson =
    contentType.includes('application/json') ||
    trimmed.startsWith('{') ||
    trimmed.startsWith('[');

  if (!looksLikeJson) {
    return { isJson: false, data: null };
  }

  try {
    const parsed = JSON.parse(trimmed) as Record<string, unknown>;
    return { isJson: true, data: parsed && typeof parsed === 'object' ? parsed : {} };
  } catch {
    return { isJson: false, data: null };
  }
}

async function fetchWithTimeout(
  url: string,
  init: RequestInit,
  timeoutMs: number
): Promise<Response> {
  if (typeof AbortController === 'undefined') {
    return fetch(url, init);
  }
  const controller = new AbortController();
  const timer = globalThis.setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, { ...init, signal: controller.signal });
  } finally {
    globalThis.clearTimeout(timer);
  }
}

export async function apiFetch<T = Record<string, unknown>>(
  path: string,
  options: ApiFetchOptions = {}
): Promise<ApiFetchResult<T>> {
  const method = (options.method || 'GET').toUpperCase();
  const cleanPath = path.startsWith('/') ? path : `/${path}`;
  const operatorId = options.operatorId || 'Gudang Central';
  const timeoutMs =
    options.timeoutMs ?? (cleanPath === '/api/ocr/scan' ? 30000 : cleanPath === '/api/state' ? 4000 : 9000);

  if (Date.now() < localFallbackUntil && cleanPath !== '/api/state' && cleanPath !== '/api/exports/prepare') {
    const localRes = await handleLocalApiRequest(cleanPath, method, options.body, operatorId);
    return {
      ok: localRes.ok,
      status: localRes.status,
      data: localRes.data as T,
      source: 'local',
    };
  }

  const candidates = getCandidateOrigins();

  for (const baseOrigin of candidates) {
    const targetUrl = `${baseOrigin}${cleanPath}`;
    const headers: Record<string, string> = {
      'X-Requested-With': 'XMLHttpRequest',
      'X-Operator-Id': operatorId,
      Accept: 'application/json',
    };
    if (options.body !== undefined) {
      headers['Content-Type'] = 'application/json';
    }

    const credentialsMode: RequestCredentials = baseOrigin === '' ? 'same-origin' : 'omit';

    const init: RequestInit = {
      method,
      credentials: credentialsMode,
      headers,
      body: options.body !== undefined ? JSON.stringify(options.body) : undefined,
    };

    const maxAttempts = method === 'GET' && cleanPath !== '/api/state' ? 2 : 1;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      try {
        const res = await fetchWithTimeout(targetUrl, init, timeoutMs);

        if ((res.status === 502 || res.status === 503 || res.status === 504) && attempt < maxAttempts) {
          await new Promise((r) => globalThis.setTimeout(r, 350));
          continue;
        }

        const parsed = await parseSafeJson(res);
        if (!parsed.isJson) {
          break;
        }

        activeApiOrigin = baseOrigin;
        localFallbackUntil = 0;
        return {
          ok: res.ok,
          status: res.status,
          data: (parsed.data || {}) as T,
          source: 'server',
        };
      } catch {
        if (attempt < maxAttempts) {
          await new Promise((r) => globalThis.setTimeout(r, 300));
          continue;
        }
      }
    }
  }

  localFallbackUntil = Date.now() + 20_000;
  const localRes = await handleLocalApiRequest(cleanPath, method, options.body, operatorId);
  return {
    ok: localRes.ok,
    status: localRes.status,
    data: localRes.data as T,
    source: 'local',
  };
}

export function resolveWsUrl(operatorId = 'Gudang Central'): string | null {
  if (Date.now() < localFallbackUntil) return null;
  if (typeof window === 'undefined') return null;

  const query = `?operator=${encodeURIComponent(operatorId)}`;
  if (activeApiOrigin) {
    try {
      const parsed = new URL(activeApiOrigin);
      const wsProto = parsed.protocol === 'https:' ? 'wss:' : 'ws:';
      return `${wsProto}//${parsed.host}/ws${query}`;
    } catch {
      return null;
    }
  }

  if (isStaticWebViewOrigin()) return null;
  const protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
  return `${protocol}//${window.location.host}/ws${query}`;
}
