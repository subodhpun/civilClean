import { useCallback, useEffect, useState } from 'react';

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed'; platform: string }>;
}

const OFFLINE_ENGINE_URLS = [
  '/assets/pdf.worker.min.mjs',
  '/assets/tesseract-worker.min.js',
  '/assets/tessdata/eng.traineddata.gz',
  '/assets/tessdata/nep.traineddata.gz',
  '/assets/tesseract-core/tesseract-core-relaxedsimd-lstm.wasm.js',
  '/assets/tesseract-core/tesseract-core-relaxedsimd-lstm.wasm',
  '/assets/tesseract-core/tesseract-core-simd-lstm.wasm.js',
  '/assets/tesseract-core/tesseract-core-simd-lstm.wasm',
  '/assets/tesseract-core/tesseract-core-lstm.wasm.js',
  '/assets/tesseract-core/tesseract-core-lstm.wasm',
];

export function useOnlineStatus(): boolean {
  const [isOnline, setIsOnline] = useState(
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );

  useEffect(() => {
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);

    return () => {
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
    };
  }, []);

  return isOnline;
}

export function usePWAInstall() {
  const [deferredPrompt, setDeferredPrompt] = useState<BeforeInstallPromptEvent | null>(null);
  const [isInstalled, setIsInstalled] = useState(false);
  const [isIOS, setIsIOS] = useState(false);
  const [isCachingEngines, setIsCachingEngines] = useState(false);
  const [enginesCached, setEnginesCached] = useState(false);

  useEffect(() => {
    const isStandalone =
      window.matchMedia('(display-mode: standalone)').matches ||
      (window.navigator as unknown as { standalone?: boolean }).standalone === true;
    setIsInstalled(isStandalone);

    const userAgent = window.navigator.userAgent.toLowerCase();
    const isIOSDevice = /iphone|ipad|ipod/.test(userAgent);
    setIsIOS(isIOSDevice);

    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e as BeforeInstallPromptEvent);
    };

    const handleAppInstalled = () => {
      setIsInstalled(true);
      setDeferredPrompt(null);
    };

    window.addEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
    window.addEventListener('appinstalled', handleAppInstalled);

    // Check if core offline engines are already stored in browser Cache Storage
    if (typeof caches !== 'undefined') {
      caches
        .match('/assets/tessdata/eng.traineddata.gz')
        .then((hit) => {
          if (hit) setEnginesCached(true);
        })
        .catch(() => {});
    }

    return () => {
      window.removeEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
      window.removeEventListener('appinstalled', handleAppInstalled);
    };
  }, []);

  const precacheOfflineEngines = useCallback(async () => {
    if (typeof caches === 'undefined') return false;
    setIsCachingEngines(true);
    try {
      const cache = await caches.open('civicredact-offline-engines');
      await Promise.all(
        OFFLINE_ENGINE_URLS.map(async (url) => {
          const existing = await cache.match(url);
          if (existing) return;
          const resp = await fetch(url);
          if (resp.ok) {
            await cache.put(url, resp);
          }
        })
      );
      setEnginesCached(true);
      return true;
    } catch {
      return false;
    } finally {
      setIsCachingEngines(false);
    }
  }, []);

  const install = async () => {
    if (!deferredPrompt) return false;
    await deferredPrompt.prompt();
    const { outcome } = await deferredPrompt.userChoice;
    if (outcome === 'accepted') {
      setIsInstalled(true);
      setDeferredPrompt(null);
      precacheOfflineEngines();
      return true;
    }
    return false;
  };

  return {
    isInstallable: !!deferredPrompt,
    isInstalled,
    isIOS,
    isCachingEngines,
    enginesCached,
    install,
    precacheOfflineEngines,
  };
}
