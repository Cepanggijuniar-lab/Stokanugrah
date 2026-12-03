import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import {AppErrorBoundary} from './components/AppErrorBoundary.tsx';
import './index.css';

// Polyfills for older Android System WebViews used in WebsiteToApp APKs
if (typeof Array.prototype.at !== 'function') {
  Object.defineProperty(Array.prototype, 'at', {
    value: function (n: number) {
      const idx = Math.trunc(n) || 0;
      const resolved = idx < 0 ? this.length + idx : idx;
      if (resolved < 0 || resolved >= this.length) return undefined;
      return this[resolved];
    },
    writable: true,
    configurable: true,
  });
}

if (typeof (Object as {hasOwn?: unknown}).hasOwn !== 'function') {
  Object.defineProperty(Object, 'hasOwn', {
    value: function (obj: object, prop: PropertyKey) {
      return Object.prototype.hasOwnProperty.call(obj, prop);
    },
    writable: true,
    configurable: true,
  });
}

if (typeof crypto !== 'undefined' && typeof crypto.randomUUID !== 'function') {
  try {
    Object.defineProperty(crypto, 'randomUUID', {
      value: () =>
        'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
          const r = (Math.random() * 16) | 0;
          const v = c === 'x' ? r : (r & 0x3) | 0x8;
          return v.toString(16);
        }),
      configurable: true,
    });
  } catch {
    // ignore read-only crypto object
  }
}

createRoot(document.getElementById('root')!).render(
  <AppErrorBoundary>
    <App />
  </AppErrorBoundary>
);
