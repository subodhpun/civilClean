import React, { useState } from 'react';
import { CheckCircle2, Download, Laptop, WifiOff, X } from 'lucide-react';
import { useOnlineStatus, usePWAInstall } from '../hooks/usePWAInstall';

export const PWAInstallButton: React.FC = () => {
  const {
    isInstallable,
    isInstalled,
    isIOS,
    isCachingEngines,
    enginesCached,
    install,
    precacheOfflineEngines,
  } = usePWAInstall();
  const [showGuideModal, setShowGuideModal] = useState(false);

  if (isInstalled) {
    return null;
  }

  const handlePrimaryClick = async () => {
    if (isInstallable) {
      await install();
      return;
    }
    setShowGuideModal(true);
  };

  return (
    <>
      <button
        type="button"
        onClick={handlePrimaryClick}
        className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-100 bg-white/10 hover:bg-white/20 border border-white/20 rounded-md transition-colors whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-white/60"
      >
        <Download className="w-3.5 h-3.5" aria-hidden="true" />
        {isInstallable ? 'Install App' : 'Desktop App'}
      </button>

      {showGuideModal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 text-slate-900"
          role="dialog"
          aria-modal="true"
          aria-labelledby="install-guide-title"
        >
          <div className="w-full max-w-lg rounded-lg bg-white border border-slate-200 border-t-4 border-t-[#0B1F3A] shadow-xl p-6 space-y-4">
            <div className="flex items-start justify-between gap-4">
              <div className="flex items-center gap-2.5">
                <Laptop className="w-5 h-5 text-[#0B1F3A] shrink-0" aria-hidden="true" />
                <h3 id="install-guide-title" className="text-base font-semibold text-slate-900">
                  Ministry of Home Affairs — Standalone Offline Desktop App
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setShowGuideModal(false)}
                className="p-1 text-slate-400 hover:text-slate-700 rounded"
                aria-label="Close install guide"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {isIOS ? (
              <div className="text-xs text-slate-700 space-y-2 leading-relaxed">
                <p>
                  To add MoHA Redact to your iPhone or iPad Home Screen for standalone offline use:
                </p>
                <ol className="list-decimal list-inside space-y-1">
                  <li>
                    Tap the <strong>Share</strong> button in the Safari toolbar.
                  </li>
                  <li>
                    Scroll down and select <strong>Add to Home Screen</strong>.
                  </li>
                </ol>
              </div>
            ) : (
              <div className="space-y-3 text-xs text-slate-700 leading-relaxed">
                <div className="p-3 rounded-md bg-slate-50 border border-slate-200 space-y-1.5">
                  <div className="font-semibold text-slate-900">
                    Option 1 — Instant Browser App Install (Chrome / Edge, Zero Code)
                  </div>
                  <p>
                    Open this app directly in its own Chrome/Edge tab, click{' '}
                    <strong>Pre-Cache Offline PDF &amp; OCR Models</strong> below, then click{' '}
                    <strong>Install App</strong> (or Chrome/Edge address-bar install icon) to pin it to your Desktop or Taskbar for offline use.
                  </p>
                </div>

                <div className="p-3 rounded-md bg-slate-50 border border-slate-200 space-y-1.5">
                  <div className="font-semibold text-slate-900">
                    Option 2 — Standalone Windows Shortcut or Native Electron Executable
                  </div>
                  <p>
                    After downloading the folder and running <code className="font-mono">npm ci && npm run build</code>:
                  </p>
                  <ul className="list-disc list-inside space-y-0.5">
                    <li>
                      <strong>Silent Desktop Icon:</strong> Double-click <code className="font-mono">Create-Desktop-App.bat</code> (Windows) or run <code className="font-mono">./start-mac-linux.sh</code> (macOS/Linux).
                    </li>
                    <li>
                      <strong>Native Desktop Window (.exe / .dmg / .AppImage):</strong> Uses bundled <code className="font-mono">electron/main.cjs</code> (instructions inside <strong>Desktop App &amp; Docs</strong>).
                    </li>
                  </ul>
                </div>
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-200">
              <button
                type="button"
                disabled={isCachingEngines || enginesCached}
                onClick={precacheOfflineEngines}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border border-slate-300 bg-white text-slate-800 hover:bg-slate-50 disabled:opacity-60"
              >
                {enginesCached ? (
                  <>
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700" aria-hidden="true" />
                    Offline PDF &amp; OCR Models Cached
                  </>
                ) : isCachingEngines ? (
                  'Caching Offline Engines...'
                ) : (
                  'Pre-Cache Offline PDF & OCR Models'
                )}
              </button>

              <button
                type="button"
                onClick={() => setShowGuideModal(false)}
                className="px-4 py-1.5 text-xs font-semibold text-white bg-[#0B1F3A] hover:bg-[#142D52] rounded-md"
              >
                Done
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
};

export const OfflineIndicator: React.FC = () => {
  const isOnline = useOnlineStatus();

  if (isOnline) return null;

  return (
    <div className="fixed bottom-4 left-4 z-40 flex items-center gap-2 rounded-md bg-slate-900 text-white px-3 py-1.5 text-xs font-medium shadow-lg border border-slate-700">
      <WifiOff className="w-3.5 h-3.5 text-emerald-400" aria-hidden="true" />
      <span>Offline Mode Active · All Processing Local</span>
    </div>
  );
};
