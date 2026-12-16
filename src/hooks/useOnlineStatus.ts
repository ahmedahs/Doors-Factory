import { useCallback, useEffect, useRef, useState } from 'react';
import { checkSupabaseHealth, isDirectSupabaseEnabled } from '../api/supabaseClient';

export function useOnlineStatus() {
  const [isOnline, setIsOnline] = useState<boolean>(() =>
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );
  const [storageBackend, setStorageBackend] = useState<'supabase' | 'local' | null>(() =>
    isDirectSupabaseEnabled() ? 'supabase' : null
  );
  const checkingRef = useRef(false);

  const probeServer = useCallback(async (): Promise<boolean> => {
    if (checkingRef.current) return isOnline;
    checkingRef.current = true;
    try {
      if (isDirectSupabaseEnabled()) {
        const timer = new Promise<never>((_, reject) =>
          window.setTimeout(() => reject(new Error('timeout')), 5500)
        );
        const health = await Promise.race([checkSupabaseHealth(), timer]);
        setStorageBackend('supabase');
        setIsOnline(Boolean(health?.ok));
        return Boolean(health?.ok);
      }

      const controller = new AbortController();
      const timer = window.setTimeout(() => controller.abort(), 4500);
      const res = await fetch('/api/health', {
        cache: 'no-store',
        signal: controller.signal,
      });
      window.clearTimeout(timer);
      if (res.ok) {
        try {
          const json = (await res.json()) as { storageBackend?: 'supabase' | 'local' };
          if (json.storageBackend) setStorageBackend(json.storageBackend);
        } catch {
          // ignore
        }
        setIsOnline(true);
        return true;
      }
      setIsOnline(false);
      return false;
    } catch {
      setIsOnline(false);
      return false;
    } finally {
      checkingRef.current = false;
    }
  }, [isOnline]);

  useEffect(() => {
    const handleOnline = () => {
      void probeServer();
    };
    const handleOffline = () => {
      setIsOnline(false);
    };

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);
    void probeServer();

    const interval = window.setInterval(() => {
      if (document.visibilityState === 'visible') {
        void probeServer();
      }
    }, 30000);

    return () => {
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
      window.clearInterval(interval);
    };
  }, [probeServer]);

  return {
    isOnline,
    storageBackend,
    probeServer,
  };
}
