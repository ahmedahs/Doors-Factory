import { BootstrapResponse } from '../api/client';

const DB_NAME = 'ataa_alwareth_pwa_db';
const DB_VERSION = 1;
const STORE_CACHE = 'cache';
const STORE_OUTBOX = 'outbox';

export type OfflineActionType =
  | 'createOrder'
  | 'updateOrder'
  | 'deleteOrder'
  | 'saveProduction'
  | 'saveDelivery'
  | 'savePayments'
  | 'saveSiraj'
  | 'warehouseIncoming'
  | 'warehouseConsumed'
  | 'warehouseAdjust'
  | 'updateLists';

export interface OfflineOutboxItem {
  id: string;
  createdAt: string;
  username: string;
  action: OfflineActionType;
  label: string;
  payload: unknown;
}

export interface CachedSnapshot {
  key: string;
  savedAt: string;
  data: BootstrapResponse;
}

function openOfflineDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_CACHE)) {
        db.createObjectStore(STORE_CACHE, { keyPath: 'key' });
      }
      if (!db.objectStoreNames.contains(STORE_OUTBOX)) {
        db.createObjectStore(STORE_OUTBOX, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('IndexedDB open failed'));
  });
}

export function getCacheKeyForUser(username: string): string {
  return `bootstrap_${username.trim().toLowerCase()}`;
}

export async function saveCachedSnapshot(username: string, data: BootstrapResponse): Promise<string> {
  const savedAt = new Date().toISOString();
  try {
    const db = await openOfflineDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_CACHE, 'readwrite');
      tx.objectStore(STORE_CACHE).put({
        key: getCacheKeyForUser(username),
        savedAt,
        data,
      } satisfies CachedSnapshot);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Graceful no-op if storage blocked in private mode
  }
  return savedAt;
}

export async function loadCachedSnapshot(username: string): Promise<CachedSnapshot | null> {
  try {
    const db = await openOfflineDb();
    const res = await new Promise<CachedSnapshot | null>((resolve, reject) => {
      const tx = db.transaction(STORE_CACHE, 'readonly');
      const req = tx.objectStore(STORE_CACHE).get(getCacheKeyForUser(username));
      req.onsuccess = () => resolve((req.result as CachedSnapshot | undefined) ?? null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return res;
  } catch {
    return null;
  }
}

export async function enqueueOutboxAction(
  username: string,
  action: OfflineActionType,
  label: string,
  payload: unknown
): Promise<OfflineOutboxItem> {
  const item: OfflineOutboxItem = {
    id: `q-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    createdAt: new Date().toISOString(),
    username: username.trim().toLowerCase(),
    action,
    label,
    payload,
  };
  try {
    const db = await openOfflineDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_OUTBOX, 'readwrite');
      tx.objectStore(STORE_OUTBOX).put(item);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Graceful no-op
  }
  return item;
}

export async function listOutboxActions(username: string): Promise<OfflineOutboxItem[]> {
  const userKey = username.trim().toLowerCase();
  try {
    const db = await openOfflineDb();
    const all = await new Promise<OfflineOutboxItem[]>((resolve, reject) => {
      const tx = db.transaction(STORE_OUTBOX, 'readonly');
      const req = tx.objectStore(STORE_OUTBOX).getAll();
      req.onsuccess = () => resolve((req.result as OfflineOutboxItem[]) || []);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return all
      .filter((x) => x.username === userKey)
      .sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  } catch {
    return [];
  }
}

export async function removeOutboxAction(id: string): Promise<void> {
  try {
    const db = await openOfflineDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_OUTBOX, 'readwrite');
      tx.objectStore(STORE_OUTBOX).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Graceful no-op
  }
}

export function isLikelyNetworkError(err: unknown): boolean {
  if (typeof navigator !== 'undefined' && !navigator.onLine) return true;
  if (err instanceof TypeError) return true;
  const msg = err instanceof Error ? err.message.toLowerCase() : '';
  return (
    msg.includes('failed to fetch') ||
    msg.includes('networkerror') ||
    msg.includes('network error') ||
    msg.includes('load failed') ||
    msg.includes('err_internet_disconnected')
  );
}

/**
 * Compresses mobile camera / gallery images down to max 800px and <= 80 KB JPEG data URL
 * so cloud/Supabase JSON sync stays fast and lightweight on mobile networks.
 */
export async function compressImageToDataUrl(
  file: File,
  maxDim = 800,
  maxBytes = 80 * 1024
): Promise<string> {
  const fallbackRead = () =>
    new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : '');
      reader.onerror = () => reject(reader.error || new Error('فشل قراءة الصورة'));
      reader.readAsDataURL(file);
    });

  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    return fallbackRead();
  }

  const objectUrl = URL.createObjectURL(file);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('Invalid image'));
      el.src = objectUrl;
    });

    const scale = Math.min(1, maxDim / Math.max(img.width || 1, img.height || 1));
    let w = Math.max(1, Math.round((img.width || maxDim) * scale));
    let h = Math.max(1, Math.round((img.height || maxDim) * scale));

    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');
    if (!ctx) return fallbackRead();

    let quality = 0.82;
    let dataUrl = '';

    for (let attempt = 0; attempt < 6; attempt++) {
      canvas.width = w;
      canvas.height = h;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      dataUrl = canvas.toDataURL('image/jpeg', quality);
      const approxBytes = Math.ceil((dataUrl.length - 'data:image/jpeg;base64,'.length) * 0.75);
      if (approxBytes <= maxBytes) break;
      if (quality > 0.45) {
        quality -= 0.14;
      } else {
        w = Math.max(240, Math.round(w * 0.75));
        h = Math.max(240, Math.round(h * 0.75));
      }
    }
    return dataUrl;
  } catch {
    return fallbackRead();
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}
