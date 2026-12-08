import { useCallback, useEffect, useState } from 'react';
import { AnimatePresence, motion, useReducedMotion } from 'motion/react';
import { TopBar, AppView } from './components/TopBar';
import { DashboardView } from './components/DashboardView';
import { WorkspaceView } from './components/WorkspaceView';
import { ExportView } from './components/ExportView';
import { DocsAndTestsView } from './components/DocsAndTestsView';
import { OfflineIndicator } from './components/PWAInstallButton';
import { AppSettings, DocumentSession } from './types/document';
import {
  appendFilesToSession,
  loadDocumentFromBytes,
  loadMultipleDocumentsFromFiles,
} from './modules/importers/documentLoader';
import { SyntheticSampleSpec } from './modules/samples/syntheticGenerator';
import {
  deleteLocalSession,
  listLocalSessions,
  loadSettings,
  saveLocalSession,
  saveSettings,
} from './modules/storage/sessionStore';

const DIRECT_IMAGE_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/jpg': 'jpg',
  'image/webp': 'webp',
  'image/bmp': 'bmp',
  'image/tiff': 'tiff',
};

async function normalizeClipboardImage(blob: Blob): Promise<{ fileName: string; bytes: Uint8Array }> {
  const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
  const directExt = DIRECT_IMAGE_EXT[blob.type.toLowerCase()];
  if (directExt) {
    const buf = await blob.arrayBuffer();
    return {
      fileName: `screenshot_${stamp}.${directExt}`,
      bytes: new Uint8Array(buf),
    };
  }

  const objectUrl = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('Unable to decode pasted clipboard image.'));
      el.src = objectUrl;
    });
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth || 1200;
    canvas.height = img.naturalHeight || 800;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Canvas context unavailable for screenshot conversion.');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0);
    const pngBlob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Failed to encode screenshot PNG.'))), 'image/png');
    });
    const buf = await pngBlob.arrayBuffer();
    return {
      fileName: `screenshot_${stamp}.png`,
      bytes: new Uint8Array(buf),
    };
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

export default function App() {
  const [activeView, setActiveView] = useState<AppView>('dashboard');
  const [session, setSession] = useState<DocumentSession | null>(null);
  const [recentSessions, setRecentSessions] = useState<DocumentSession[]>([]);
  const [settings, setSettings] = useState<AppSettings>(() => loadSettings());
  const [isLoading, setIsLoading] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [clipboardNotice, setClipboardNotice] = useState<string | null>(null);
  const prefersReducedMotion = useReducedMotion();

  const refreshRecentSessions = async () => {
    const list = await listLocalSessions();
    setRecentSessions(list);
  };

  useEffect(() => {
    refreshRecentSessions();
  }, []);

  const handleUpdateSettings = (next: AppSettings) => {
    setSettings(next);
    saveSettings(next);
  };

  const importClipboardBlob = useCallback(
    async (blob: Blob) => {
      setIsLoading(true);
      setErrorMessage(null);
      setClipboardNotice(null);
      try {
        const { fileName, bytes } = await normalizeClipboardImage(blob);
        const loaded = await loadDocumentFromBytes(fileName, bytes);
        loaded.purgeHiddenContentOnExport = settings.autoPurgeHiddenOfficeData;
        setSession(loaded);
        setActiveView('workspace');
      } catch (err) {
        setErrorMessage(
          err instanceof Error ? err.message : 'Unable to import pasted screenshot.'
        );
      } finally {
        setIsLoading(false);
      }
    },
    [settings.autoPurgeHiddenOfficeData]
  );

  useEffect(() => {
    const onPaste = async (e: ClipboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.isContentEditable)
      ) {
        return;
      }

      const items = e.clipboardData?.items;
      if (items) {
        for (let i = 0; i < items.length; i++) {
          const item = items[i];
          if (item.kind === 'file' && item.type.startsWith('image/')) {
            const file = item.getAsFile();
            if (file) {
              e.preventDefault();
              await importClipboardBlob(file);
              return;
            }
          }
        }
      }

      const files = e.clipboardData?.files;
      if (files && files.length > 0 && files[0].type.startsWith('image/')) {
        e.preventDefault();
        await importClipboardBlob(files[0]);
      }
    };

    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, [importClipboardBlob]);

  const handlePasteScreenshotClick = async () => {
    setErrorMessage(null);
    setClipboardNotice(null);
    if (!navigator.clipboard || typeof navigator.clipboard.read !== 'function') {
      setClipboardNotice(
        'Press Ctrl+V (or Cmd+V on Mac) anywhere on this page to paste your screenshot directly from clipboard.'
      );
      return;
    }

    try {
      const clipboardItems = await navigator.clipboard.read();
      for (const item of clipboardItems) {
        const imgType = item.types.find((t) => t.startsWith('image/'));
        if (imgType) {
          const blob = await item.getType(imgType);
          await importClipboardBlob(blob);
          return;
        }
      }
      setClipboardNotice(
        'No image found in clipboard. Take a screenshot (Win+Shift+S / Cmd+Ctrl+Shift+4), then click Paste Screenshot or press Ctrl+V.'
      );
    } catch {
      setClipboardNotice(
        'Press Ctrl+V (or Cmd+V on Mac) anywhere on this screen to paste your screenshot directly.'
      );
    }
  };

  const handleImportFiles = async (files: FileList) => {
    const fileArr = Array.from(files);
    if (fileArr.length === 0) return;
    setIsLoading(true);
    setErrorMessage(null);
    setClipboardNotice(null);
    try {
      const loaded = await loadMultipleDocumentsFromFiles(fileArr);
      loaded.purgeHiddenContentOnExport = settings.autoPurgeHiddenOfficeData;
      setSession(loaded);
      setActiveView('workspace');
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Unable to import the selected document(s).'
      );
      setActiveView('dashboard');
    } finally {
      setIsLoading(false);
    }
  };

  const handleAppendFiles = async (files: FileList) => {
    const fileArr = Array.from(files);
    if (fileArr.length === 0 || !session) return;
    setIsLoading(true);
    setErrorMessage(null);
    try {
      const updated = await appendFilesToSession(session, fileArr);
      setSession(updated);
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Unable to append the selected file(s).'
      );
    } finally {
      setIsLoading(false);
    }
  };

  const handleLoadSample = async (sample: SyntheticSampleSpec) => {
    setIsLoading(true);
    setErrorMessage(null);
    setClipboardNotice(null);
    try {
      const bytes = await sample.generate();
      const loaded = await loadDocumentFromBytes(sample.fileName, bytes);
      loaded.purgeHiddenContentOnExport = settings.autoPurgeHiddenOfficeData;
      setSession(loaded);
      setActiveView('workspace');
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Failed to generate synthetic sample document.'
      );
    } finally {
      setIsLoading(false);
    }
  };

  const handleSaveLocal = async () => {
    if (!session) return;
    await saveLocalSession(session);
    await refreshRecentSessions();
  };

  const handleOpenRecent = (saved: DocumentSession) => {
    setErrorMessage(null);
    setClipboardNotice(null);
    setSession(saved);
    setActiveView('workspace');
  };

  const handleDeleteRecent = async (id: string) => {
    await deleteLocalSession(id);
    await refreshRecentSessions();
  };

  return (
    <div className="min-h-screen flex flex-col bg-[#f4f6f9] text-slate-900">
      <TopBar
        activeView={activeView}
        hasActiveSession={Boolean(session)}
        onNavigate={setActiveView}
        onImportFiles={handleImportFiles}
      />

      <main className="flex-1">
        <AnimatePresence mode="wait">
          <motion.div
            key={activeView}
            initial={prefersReducedMotion ? undefined : { opacity: 0, y: 8 }}
            animate={{ opacity: 1, y: 0 }}
            exit={prefersReducedMotion ? undefined : { opacity: 0, y: -6 }}
            transition={{ duration: 0.2, ease: [0.16, 1, 0.3, 1] }}
            className="h-full"
          >
            {activeView === 'dashboard' && (
              <DashboardView
                recentSessions={recentSessions}
                settings={settings}
                isLoading={isLoading}
                errorMessage={errorMessage}
                clipboardNotice={clipboardNotice}
                onDismissError={() => setErrorMessage(null)}
                onDismissClipboardNotice={() => setClipboardNotice(null)}
                onImportFiles={handleImportFiles}
                onPasteScreenshot={handlePasteScreenshotClick}
                onLoadSample={handleLoadSample}
                onOpenRecent={handleOpenRecent}
                onDeleteRecent={handleDeleteRecent}
                onUpdateSettings={handleUpdateSettings}
                onOpenDocs={() => setActiveView('docs')}
              />
            )}

            {activeView === 'workspace' && session && (
              <WorkspaceView
                session={session}
                settings={settings}
                onUpdateSession={setSession}
                onAppendFiles={handleAppendFiles}
                onCloseSession={() => {
                  setSession(null);
                  setActiveView('dashboard');
                }}
                onSaveLocal={handleSaveLocal}
                onProceedToExport={() => setActiveView('export')}
              />
            )}

            {activeView === 'export' && session && (
              <ExportView
                session={session}
                settings={settings}
                onUpdateSettings={handleUpdateSettings}
                onBackToWorkspace={() => setActiveView('workspace')}
              />
            )}

            {activeView === 'docs' && <DocsAndTestsView />}
          </motion.div>
        </AnimatePresence>
      </main>
      {activeView !== 'workspace' && (
        <footer className="bg-white border-t border-slate-200 px-6 py-4 text-xs text-slate-600">
          <div className="max-w-6xl mx-auto flex flex-wrap items-center justify-between gap-3">
            <span>
              Government of Nepal · Ministry of Home Affairs · Offline Document Sanitization &amp; Reconstruction Desk
            </span>
            <span>
              Developer: <strong className="text-[#091E3A]">Subodh Kiran Pun Magar</strong>
            </span>
          </div>
        </footer>
      )}
      <OfflineIndicator />
    </div>
  );
}
