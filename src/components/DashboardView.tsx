import React, { useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowRight,
  Building2,
  ClipboardPaste,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Image as ImageIcon,
  Lock,
  Presentation,
  ShieldCheck,
  Trash2,
  Upload,
} from 'lucide-react';
import { AnimatePresence, motion, useReducedMotion, useScroll, useSpring, useTransform } from 'motion/react';
import { AppSettings, DocumentSession } from '../types/document';
import { SYNTHETIC_SAMPLES, SyntheticSampleSpec } from '../modules/samples/syntheticGenerator';
import { MohaEmblem } from './MohaEmblem';

interface DashboardViewProps {
  recentSessions: DocumentSession[];
  settings: AppSettings;
  isLoading: boolean;
  errorMessage: string | null;
  clipboardNotice: string | null;
  onDismissError: () => void;
  onDismissClipboardNotice: () => void;
  onImportFiles: (files: FileList) => void;
  onPasteScreenshot: () => void;
  onLoadSample: (sample: SyntheticSampleSpec) => void;
  onOpenRecent: (session: DocumentSession) => void;
  onDeleteRecent: (id: string) => void;
  onUpdateSettings: (next: AppSettings) => void;
  onOpenDocs: () => void;
}

interface EditorialImageProps {
  src: string;
  alt: string;
  caption?: string;
  className?: string;
}

const EditorialPhoto: React.FC<EditorialImageProps> = ({ src, alt, caption, className = '' }) => {
  const [failed, setFailed] = useState(false);

  return (
    <div className={`relative overflow-hidden bg-[#091E3A] ${className}`}>
      {!failed ? (
        <img
          src={src}
          alt={alt}
          referrerPolicy="no-referrer"
          onError={() => setFailed(true)}
          className="w-full h-full object-cover transition-transform duration-700 ease-out hover:scale-[1.03]"
        />
      ) : (
        <div className="w-full h-full min-h-[240px] flex flex-col items-center justify-center p-6 text-center bg-gradient-to-br from-[#091E3A] to-[#173966] text-slate-200">
          <Building2 className="w-8 h-8 text-[#F3D58D] mb-2" aria-hidden="true" />
          <p className="text-xs font-medium text-white max-w-xs">{alt}</p>
        </div>
      )}
      <div className="pointer-events-none absolute inset-0 bg-gradient-to-t from-[#091E3A]/85 via-[#091E3A]/15 to-transparent" />
      {caption && (
        <div className="absolute bottom-0 inset-x-0 px-4 py-3 text-xs text-slate-100 font-medium">
          {caption}
        </div>
      )}
    </div>
  );
};

const CAPABILITY_PILLARS = [
  {
    id: 'bilingual',
    index: '01',
    tabLabel: '01. Text & Seal Isolation',
    title: 'Bilingual Text & Seal Isolation',
    summary:
      'Dual English and Nepali (Devanagari) OCR combined with local computer-vision stroke analysis separates readable text from official seals, signatures, borders, and tables.',
    highlights: [
      'One-click Erase All Text with visual box review and undo history',
      'Text-Only Manual Brush skips logos, table gridlines, and ink stamps',
      'Paste direct screenshots (Ctrl+V) or drop files into the dotted intake section above',
    ],
    image: '/src/assets/images/moha_archives_inspection_1796360761726.jpg',
    imageAlt: 'Ministry administrative folders, stamped forms, and brass seal on walnut desk',
    caption: 'Fig. 1 — Official ministerial correspondence, seals, and tabular records remain intact',
  },
  {
    id: 'vault',
    index: '02',
    tabLabel: '02. Air-Gapped Privacy',
    title: 'Zero-Leakage Air-Gapped Vault',
    summary:
      'Original documents stay strictly inside local workstation memory. Automated verification inspects exported PDF streams, cleaned raster buffers, and Office XML before export.',
    highlights: [
      'Purges tracked deletions, comments, hidden sheets, and speaker notes',
      'Strips EXIF camera telemetry from cleaned PNG and JPEG outputs',
      'Strict Air-Gapped Offline Lock prevents outbound transmission by default',
    ],
    image: '/src/assets/images/moha_security_vault_1796360761740.jpg',
    imageAlt: 'Secure government records archive room and isolated workstation',
    caption: 'Fig. 2 — Air-gapped local verification ensures zero original data enters AI packages',
  },
  {
    id: 'national',
    index: '03',
    tabLabel: '03. Offline Deployment',
    title: 'District & Offline Desktop Deployment',
    summary:
      'Designed to international public-sector accessibility and offline reliability standards so provincial and district administration desks can run the full engine without internet.',
    highlights: [
      'Includes bundled local PDF.js worker, WASM OCR, and Devanagari models',
      'Installable as a standalone Windows Desktop app or offline PWA',
      'Generates structured JSON and AI-ready packages for editable reconstruction',
    ],
    image: '/src/assets/images/moha_himalaya_banner_1796360762649.jpg',
    imageAlt: 'Himalayan mountain range rising above Nepal terraced mid-hills at sunrise',
    caption: 'Fig. 3 — Portable across ministry secretariats and district administration offices',
  },
] as const;

export const DashboardView: React.FC<DashboardViewProps> = ({
  recentSessions,
  settings,
  isLoading,
  errorMessage,
  clipboardNotice,
  onDismissError,
  onDismissClipboardNotice,
  onImportFiles,
  onPasteScreenshot,
  onLoadSample,
  onOpenRecent,
  onDeleteRecent,
  onUpdateSettings,
  onOpenDocs,
}) => {
  const dropInputRef = useRef<HTMLInputElement>(null);
  const heroRef = useRef<HTMLElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [activePillarId, setActivePillarId] = useState<(typeof CAPABILITY_PILLARS)[number]['id']>('bilingual');

  const prefersReducedMotion = useReducedMotion();
  const { scrollYProgress } = useScroll();
  const scaleX = useSpring(scrollYProgress, { stiffness: 180, damping: 28, restDelta: 0.001 });

  const { scrollYProgress: heroScroll } = useScroll({
    target: heroRef,
    offset: ['start start', 'end start'],
  });
  const heroPhotoY = useTransform(heroScroll, [0, 1], prefersReducedMotion ? [0, 0] : [0, 26]);

  const activePillar =
    CAPABILITY_PILLARS.find((p) => p.id === activePillarId) || CAPABILITY_PILLARS[0];

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      onImportFiles(e.dataTransfer.files);
    }
  };

  const formatIcon = (cat: string) => {
    switch (cat) {
      case 'xlsx':
        return <FileSpreadsheet className="w-4 h-4 text-slate-600" aria-hidden="true" />;
      case 'pptx':
        return <Presentation className="w-4 h-4 text-slate-600" aria-hidden="true" />;
      case 'image':
        return <ImageIcon className="w-4 h-4 text-slate-600" aria-hidden="true" />;
      default:
        return <FileText className="w-4 h-4 text-slate-600" aria-hidden="true" />;
    }
  };

  const revealProps = prefersReducedMotion
    ? {}
    : {
        initial: { opacity: 0, y: 18 },
        whileInView: { opacity: 1, y: 0 },
        viewport: { once: true, amount: 0.14 },
        transition: { duration: 0.45, ease: [0.16, 1, 0.3, 1] as const },
      };

  const intakeRef = useRef<HTMLElement>(null);
  const [pasteBoxFocused, setPasteBoxFocused] = useState(false);

  return (
    <div className="relative">
      {/* Subtle Top Scroll Progress Ribbon */}
      {!prefersReducedMotion && (
        <motion.div
          style={{ scaleX }}
          className="fixed top-[4.25rem] left-0 right-0 h-[2px] bg-[#9B1C24] origin-left z-20 pointer-events-none"
          aria-hidden="true"
        />
      )}

      <div className="max-w-6xl mx-auto px-6 py-8 space-y-10">
        {/* Section 1: Sovereign Singha Durbar Hero */}
        <section
          ref={heroRef}
          className="grid grid-cols-1 lg:grid-cols-12 items-stretch rounded-lg overflow-hidden border border-slate-200 bg-[#091E3A] text-white shadow-sm"
        >
          {/* Left Column: Ministry Identity & Mission */}
          <div className="lg:col-span-7 p-6 sm:p-8 flex flex-col justify-between gap-6">
            <div className="space-y-4">
              <div className="flex items-center gap-3.5">
                <MohaEmblem size={62} />
                <div>
                  <div className="text-xs font-semibold tracking-wider text-[#F3D58D] uppercase">
                    Government of Nepal · गृह मन्त्रालय
                  </div>
                  <div className="text-sm font-semibold text-slate-100">
                    Ministry of Home Affairs
                  </div>
                </div>
              </div>

              <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-white text-balance leading-tight">
                Sovereign Document Sanitization &amp; Reconstruction Desk
              </h1>

              <p className="text-sm text-slate-200 leading-relaxed max-w-2xl">
                Sanitize confidential citizen records, scanned official letters, spreadsheets, and screenshots completely offline. Remove all English &amp; Nepali text or brush selectively while preserving stamps, seals, signatures, and tables.
              </p>
            </div>

            <div className="space-y-4">
              <div className="flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  onClick={() =>
                    intakeRef.current?.scrollIntoView({
                      behavior: prefersReducedMotion ? 'auto' : 'smooth',
                      block: 'center',
                    })
                  }
                  className="inline-flex items-center gap-2 px-5 py-2.5 text-xs font-semibold text-white bg-[#9B1C24] hover:bg-[#7F151C] active:scale-[0.98] rounded-md transition-all whitespace-nowrap"
                >
                  Open Import &amp; Screenshot Area
                  <ArrowRight className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
                <button
                  type="button"
                  onClick={onOpenDocs}
                  className="inline-flex items-center gap-2 px-4 py-2.5 text-xs font-semibold text-white bg-white/10 hover:bg-white/15 border border-white/25 rounded-md transition-colors whitespace-nowrap"
                >
                  Offline Desktop App &amp; Guide
                </button>
              </div>

              <div className="pt-3 border-t border-white/15 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-300">
                <span className="inline-flex items-center gap-1.5">
                  {settings.offlineAirGappedMode ? (
                    <Lock className="w-3.5 h-3.5 text-emerald-300 shrink-0" aria-hidden="true" />
                  ) : (
                    <ShieldCheck className="w-3.5 h-3.5 text-[#F3D58D] shrink-0" aria-hidden="true" />
                  )}
                  <span>
                    {settings.offlineAirGappedMode
                      ? 'Air-Gapped Offline Lock · Zero External Uploads'
                      : 'Local Verification Active · Manual AI Unlocked'}
                  </span>
                </span>
                <span>
                  Developer: <strong className="text-[#F3D58D]">Subodh Kiran Pun Magar</strong>
                </span>
              </div>
            </div>
          </div>

          {/* Right Column: Authentic Singha Durbar Palace Photograph */}
          <div className="lg:col-span-5 relative min-h-[250px] lg:min-h-full overflow-hidden border-t lg:border-t-0 lg:border-l border-white/10">
            <motion.div style={{ y: heroPhotoY }} className="w-full h-full">
              <EditorialPhoto
                src="/assets/singha_durbar_palace.jpg"
                alt="Singha Durbar Main Palace Facade, Government of Nepal, Kathmandu"
                caption="Singha Durbar · Ministry of Home Affairs, Kathmandu"
                className="w-full h-full"
              />
            </motion.div>
          </div>
        </section>

        {/* Section 2: Dedicated Dotted Document Intake & Screenshot Capture Station (Separate Archival Slate Surface) */}
        <section
          ref={intakeRef}
          aria-label="Document import and screenshot capture area"
          className="rounded-xl border border-[#C6D2E0] bg-[#E8EEF5] p-6 sm:p-7 space-y-5 shadow-sm"
        >
          <input
            ref={dropInputRef}
            type="file"
            multiple
            className="hidden"
            accept=".jpg,.jpeg,.png,.tif,.tiff,.bmp,.webp,.pdf,.docx,.xlsx,.pptx"
            onChange={(e) => {
              if (e.target.files && e.target.files.length > 0) {
                onImportFiles(e.target.files);
                e.target.value = '';
              }
            }}
          />

          <div className="flex flex-wrap items-end justify-between gap-3 border-b border-[#C6D2E0] pb-4">
            <div>
              <h2 className="text-lg font-bold text-[#091E3A] tracking-tight">
                Document Intake &amp; Screenshot Capture Station
              </h2>
              <p className="text-xs text-slate-700 mt-1">
                Use either dedicated dotted zone below to load a document, batch-import multiple photos at once, or paste a captured screenshot directly into memory.
              </p>
            </div>
            <span className="text-[11px] font-medium text-[#091E3A] bg-white/80 border border-[#C6D2E0] px-2.5 py-1 rounded">
              100% Local Browser / Desktop Decoding
            </span>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
            {/* Dotted Zone A: Import Document */}
            <div
              role="button"
              tabIndex={0}
              aria-label="Import document or multiple images dropzone"
              onClick={() => {
                if (!isLoading) dropInputRef.current?.click();
              }}
              onKeyDown={(e) => {
                if ((e.key === 'Enter' || e.key === ' ') && !isLoading) {
                  e.preventDefault();
                  dropInputRef.current?.click();
                }
              }}
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={handleDrop}
              className={`group cursor-pointer rounded-xl border-2 border-dashed p-7 sm:p-8 flex flex-col items-center justify-between text-center gap-5 min-h-[250px] transition-all ${
                isDragging
                  ? 'border-[#9B1C24] bg-white ring-2 ring-[#9B1C24]/25'
                  : 'border-[#091E3A]/40 bg-white/95 hover:border-[#091E3A] hover:bg-white'
              }`}
            >
              <div className="w-12 h-12 rounded-lg bg-[#091E3A]/10 text-[#091E3A] flex items-center justify-center group-hover:bg-[#091E3A] group-hover:text-white transition-colors">
                <Upload className="w-6 h-6" aria-hidden="true" />
              </div>

              <div className="space-y-1.5">
                <h3 className="text-base font-bold text-[#091E3A]">
                  Import Document or Multiple Images
                </h3>
                <p className="text-xs text-slate-600 max-w-xs mx-auto leading-relaxed">
                  Drag &amp; drop one document or multiple photos all at once into this dotted area, or click to select multiple files.
                </p>
                <p className="text-[11px] font-mono text-slate-500 pt-1">
                  PDF · DOCX · XLSX · PPTX · JPG · PNG · TIFF · BMP · WebP
                </p>
              </div>

              <span className="inline-flex items-center gap-2 px-5 py-2.5 text-xs font-semibold text-white bg-[#9B1C24] group-hover:bg-[#7F151C] rounded-md transition-colors whitespace-nowrap">
                <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                {isLoading ? 'Decoding Locally...' : 'Select File(s) From Computer'}
              </span>
            </div>

            {/* Dotted Zone B: Paste Screenshot */}
            <div
              role="button"
              tabIndex={0}
              aria-label="Paste screenshot area"
              onClick={() => {
                if (!isLoading) onPasteScreenshot();
              }}
              onFocus={() => setPasteBoxFocused(true)}
              onBlur={() => setPasteBoxFocused(false)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && !isLoading) {
                  e.preventDefault();
                  onPasteScreenshot();
                }
              }}
              className={`group cursor-pointer rounded-xl border-2 border-dashed p-7 sm:p-8 flex flex-col items-center justify-between text-center gap-5 min-h-[250px] transition-all focus:outline-none ${
                pasteBoxFocused
                  ? 'border-[#9B1C24] bg-white ring-2 ring-[#9B1C24]/25'
                  : 'border-[#9B1C24]/45 bg-[#FCFDFE] hover:border-[#9B1C24] hover:bg-white'
              }`}
            >
              <div className="w-12 h-12 rounded-lg bg-[#9B1C24]/10 text-[#9B1C24] flex items-center justify-center group-hover:bg-[#9B1C24] group-hover:text-white transition-colors">
                <ClipboardPaste className="w-6 h-6" aria-hidden="true" />
              </div>

              <div className="space-y-1.5">
                <h3 className="text-base font-bold text-[#091E3A]">
                  Paste Screenshot
                </h3>
                <p className="text-xs text-slate-600 max-w-xs mx-auto leading-relaxed">
                  Click inside this dotted capture box or press{' '}
                  <kbd className="px-1.5 py-0.5 text-[11px] font-mono bg-slate-100 text-slate-800 rounded border border-slate-300">
                    Ctrl+V
                  </kbd>{' '}
                  /{' '}
                  <kbd className="px-1.5 py-0.5 text-[11px] font-mono bg-slate-100 text-slate-800 rounded border border-slate-300">
                    Cmd+V
                  </kbd>{' '}
                  to paste a clipboard image immediately.
                </p>
                <p className="text-[11px] font-mono text-slate-500 pt-1">
                  Win+Shift+S · macOS Cmd+Ctrl+Shift+4 · PrtScn
                </p>
              </div>

              <span className="inline-flex items-center gap-2 px-5 py-2.5 text-xs font-semibold text-white bg-[#091E3A] group-hover:bg-[#12315B] rounded-md transition-colors whitespace-nowrap">
                <ClipboardPaste className="w-3.5 h-3.5" aria-hidden="true" />
                {isLoading ? 'Importing Screenshot...' : 'Paste Screenshot From Clipboard'}
              </span>
            </div>
          </div>

          {/* Inline Alerts (File Error or Clipboard Guidance) */}
          <AnimatePresence>
            {errorMessage && (
              <motion.div
                initial={{ opacity: 0, y: -6 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -6 }}
                role="alert"
                className="flex items-start justify-between gap-4 bg-red-50 border border-red-200 rounded-md px-4 py-3 text-sm text-red-900"
              >
                <div className="flex items-start gap-2.5">
                  <AlertCircle className="w-4 h-4 text-red-700 mt-0.5 shrink-0" aria-hidden="true" />
                  <span>{errorMessage}</span>
                </div>
                <button
                  type="button"
                  onClick={onDismissError}
                  className="text-xs font-medium text-red-800 hover:underline shrink-0"
                >
                  Dismiss
                </button>
              </motion.div>
            )}

            {clipboardNotice && (
              <motion.div
                initial={{ opacity: 0, y: -6 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -6 }}
                role="status"
                className="flex items-start justify-between gap-4 bg-white border border-slate-300 rounded-md px-4 py-3 text-xs text-slate-800"
              >
                <div className="flex items-start gap-2.5">
                  <ClipboardPaste className="w-4 h-4 text-[#091E3A] mt-0.5 shrink-0" aria-hidden="true" />
                  <span>{clipboardNotice}</span>
                </div>
                <button
                  type="button"
                  onClick={onDismissClipboardNotice}
                  className="text-xs font-medium text-[#091E3A] hover:underline shrink-0"
                >
                  Dismiss
                </button>
              </motion.div>
            )}
          </AnimatePresence>
        </section>

        {/* Section 2: Interactive Ministry Capabilities & Safeguards Showcase */}
        <motion.section
          {...revealProps}
          className="bg-white border border-slate-200 rounded-lg overflow-hidden"
          aria-label="Ministry capabilities showcase"
        >
          <div className="grid grid-cols-1 lg:grid-cols-12 items-stretch">
            {/* Left Interactive Tab Navigation & Narrative */}
            <div className="lg:col-span-6 p-6 sm:p-7 flex flex-col justify-between gap-6">
              <div className="space-y-4">
                <div>
                  <h2 className="text-base font-semibold text-[#091E3A]">
                    Public-Sector Document Safeguards
                  </h2>
                  <p className="text-xs text-slate-600 mt-1">
                    Select a safeguard pillar to inspect how the workstation protects ministerial records.
                  </p>
                </div>

                {/* Interactive Animated Pillar Switcher */}
                <div className="flex flex-wrap gap-1.5 p-1 bg-slate-100 rounded-md">
                  {CAPABILITY_PILLARS.map((pillar) => {
                    const isActive = pillar.id === activePillar.id;
                    return (
                      <button
                        key={pillar.id}
                        type="button"
                        onClick={() => setActivePillarId(pillar.id)}
                        className={`relative px-3 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                          isActive ? 'text-white' : 'text-slate-700 hover:text-slate-900'
                        }`}
                      >
                        {isActive && (
                          <motion.span
                            layoutId={prefersReducedMotion ? undefined : 'moha-pillar-active'}
                            transition={{ type: 'spring', stiffness: 420, damping: 34 }}
                            className="absolute inset-0 bg-[#091E3A] rounded shadow-sm"
                          />
                        )}
                        <span className="relative z-10">{pillar.tabLabel}</span>
                      </button>
                    );
                  })}
                </div>

                {/* Animated Detail Content */}
                <AnimatePresence mode="wait">
                  <motion.div
                    key={activePillar.id}
                    initial={prefersReducedMotion ? undefined : { opacity: 0, y: 8 }}
                    animate={{ opacity: 1, y: 0 }}
                    exit={prefersReducedMotion ? undefined : { opacity: 0, y: -8 }}
                    transition={{ duration: 0.2, ease: [0.16, 1, 0.3, 1] }}
                    className="space-y-3 pt-1"
                  >
                    <h3 className="text-lg font-semibold text-[#091E3A]">{activePillar.title}</h3>
                    <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                      {activePillar.summary}
                    </p>
                    <ul className="space-y-1.5 text-xs text-slate-700 pt-1">
                      {activePillar.highlights.map((item) => (
                        <li key={item} className="flex items-start gap-2">
                          <span className="text-[#9B1C24] font-bold mt-0.5" aria-hidden="true">
                            ·
                          </span>
                          <span>{item}</span>
                        </li>
                      ))}
                    </ul>
                  </motion.div>
                </AnimatePresence>
              </div>

              <div className="pt-4 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3">
                <button
                  type="button"
                  onClick={onOpenDocs}
                  className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#9B1C24] hover:underline whitespace-nowrap"
                >
                  Open Offline Desktop App &amp; Run Guide
                  <ArrowRight className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
                <span className="text-xs text-slate-500 font-mono tabular-nums">
                  {activePillar.index} / 03
                </span>
              </div>
            </div>

            {/* Right Interactive Editorial Photo Stage */}
            <div className="lg:col-span-6 relative min-h-[280px] border-t lg:border-t-0 lg:border-l border-slate-200 bg-[#091E3A]">
              <AnimatePresence mode="wait">
                <motion.div
                  key={activePillar.id}
                  initial={prefersReducedMotion ? undefined : { opacity: 0, scale: 1.02 }}
                  animate={{ opacity: 1, scale: 1 }}
                  exit={prefersReducedMotion ? undefined : { opacity: 0 }}
                  transition={{ duration: 0.28, ease: [0.16, 1, 0.3, 1] }}
                  className="w-full h-full"
                >
                  <EditorialPhoto
                    src={activePillar.image}
                    alt={activePillar.imageAlt}
                    caption={activePillar.caption}
                    className="w-full h-full min-h-[280px]"
                  />
                </motion.div>
              </AnimatePresence>
            </div>
          </div>
        </motion.section>

        {/* Section 3: Compact Sample Quick-Launch + Recent Local Sessions + Settings */}
        <motion.section {...revealProps} className="space-y-8">
          {/* Compact Sample Quick-Launch Bar */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="space-y-0.5 shrink-0">
              <h2 className="text-sm font-semibold text-[#091E3A]">
                Test With Sample Fixtures
              </h2>
              <p className="text-xs text-slate-500">
                Load fictional ministry templates directly into Cleaning Studio.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {SYNTHETIC_SAMPLES.map((sample) => (
                <button
                  key={sample.id}
                  type="button"
                  disabled={isLoading}
                  onClick={() => onLoadSample(sample)}
                  title={sample.description}
                  className="px-3 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-[#091E3A] hover:text-white active:scale-[0.98] disabled:opacity-50 rounded-md transition-all whitespace-nowrap"
                >
                  {sample.formatLabel} · {sample.title.split(' ').slice(0, 2).join(' ')}
                </button>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
            {/* Recent Local Sessions */}
            <div className="lg:col-span-7 bg-white border border-slate-200 rounded-lg p-6 space-y-4">
              <div className="flex items-center justify-between">
                <h2 className="text-base font-semibold text-[#091E3A]">Recent Local Sessions</h2>
                <span className="text-xs text-slate-500 tabular-nums">
                  {recentSessions.length} saved locally
                </span>
              </div>

              {recentSessions.length === 0 ? (
                <div className="py-8 text-center space-y-2 border border-dashed border-slate-200 rounded-md">
                  <FolderOpen className="w-6 h-6 text-slate-400 mx-auto" aria-hidden="true" />
                  <p className="text-sm font-medium text-slate-700">No saved local sessions yet</p>
                  <p className="text-xs text-slate-500">
                    Save an active workspace session to resume redaction offline later.
                  </p>
                </div>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="border-b border-slate-200 text-slate-500">
                        <th className="py-2 pr-3 font-medium">Document</th>
                        <th className="py-2 px-3 font-medium">Format</th>
                        <th className="py-2 px-3 font-medium text-right">Pages</th>
                        <th className="py-2 pl-3 font-medium text-right">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {recentSessions.map((s) => (
                        <tr key={s.id} className="hover:bg-slate-50 transition-colors">
                          <td className="py-2.5 pr-3 font-medium text-slate-900 max-w-[220px] truncate">
                            <div className="flex items-center gap-2">
                              {formatIcon(s.category)}
                              <span className="truncate">{s.fileName}</span>
                            </div>
                          </td>
                          <td className="py-2.5 px-3 text-slate-600 uppercase font-mono">
                            {s.format}
                          </td>
                          <td className="py-2.5 px-3 text-slate-600 text-right tabular-nums">
                            {s.pageCount}
                          </td>
                          <td className="py-2.5 pl-3 text-right whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => onOpenRecent(s)}
                              className="text-[#091E3A] hover:underline font-semibold mr-3"
                            >
                              Reopen
                            </button>
                            <button
                              type="button"
                              aria-label={`Delete saved session ${s.fileName}`}
                              onClick={() => onDeleteRecent(s.id)}
                              className="text-slate-400 hover:text-red-600 align-middle"
                            >
                              <Trash2 className="w-3.5 h-3.5 inline" />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>

            {/* Workstation Settings */}
            <div className="lg:col-span-5 bg-white border border-slate-200 rounded-lg p-6 space-y-5">
              <h2 className="text-base font-semibold text-[#091E3A]">Workstation Settings</h2>

              <div className="space-y-4 text-xs">
                <label className="flex items-start justify-between gap-4 cursor-pointer">
                  <div>
                    <div className="font-medium text-slate-900">Strict Air-Gapped Offline Lock</div>
                    <div className="text-slate-500 mt-0.5">
                      Disables manual AI submission buttons so no outbound network call can occur.
                    </div>
                  </div>
                  <input
                    type="checkbox"
                    checked={settings.offlineAirGappedMode}
                    onChange={(e) =>
                      onUpdateSettings({ ...settings, offlineAirGappedMode: e.target.checked })
                    }
                    className="mt-1 h-4 w-4 accent-[#091E3A]"
                  />
                </label>

                <label className="flex items-start justify-between gap-4 cursor-pointer">
                  <div>
                    <div className="font-medium text-slate-900">Auto-Purge Hidden Office Data</div>
                    <div className="text-slate-500 mt-0.5">
                      Automatically remove comments, tracked deletions, hidden sheets, speaker notes, and metadata on export.
                    </div>
                  </div>
                  <input
                    type="checkbox"
                    checked={settings.autoPurgeHiddenOfficeData}
                    onChange={(e) =>
                      onUpdateSettings({ ...settings, autoPurgeHiddenOfficeData: e.target.checked })
                    }
                    className="mt-1 h-4 w-4 accent-[#091E3A]"
                  />
                </label>

                <div className="pt-2 border-t border-slate-100 space-y-2">
                  <label className="block font-medium text-slate-900" htmlFor="brush-target-select">
                    Default Manual Brush Behavior
                  </label>
                  <select
                    id="brush-target-select"
                    value={settings.defaultBrushTarget || 'text_only'}
                    onChange={(e) =>
                      onUpdateSettings({
                        ...settings,
                        defaultBrushTarget: e.target.value as AppSettings['defaultBrushTarget'],
                      })
                    }
                    className="w-full border border-slate-300 rounded-md px-3 py-2 text-xs bg-white text-slate-900"
                  >
                    <option value="text_only">Text Only (EN &amp; NE) — Protect shapes, borders &amp; images</option>
                    <option value="erase_anything">Erase Anything — Erase all pixels under brush</option>
                  </select>
                </div>

                <div className="pt-2 border-t border-slate-100 space-y-2">
                  <label className="block font-medium text-slate-900" htmlFor="ocr-lang-select">
                    Local Offline OCR Language Pack
                  </label>
                  <select
                    id="ocr-lang-select"
                    value={settings.ocrLanguage}
                    onChange={(e) =>
                      onUpdateSettings({
                        ...settings,
                        ocrLanguage: e.target.value as AppSettings['ocrLanguage'],
                      })
                    }
                    className="w-full border border-slate-300 rounded-md px-3 py-2 text-xs bg-white text-slate-900"
                  >
                    <option value="eng+nep">Mixed Nepali (Devanagari) + English (eng+nep)</option>
                    <option value="eng">English Only (eng)</option>
                    <option value="nep">Nepali Devanagari Only (nep)</option>
                  </select>
                </div>
              </div>
            </div>
          </div>
        </motion.section>
      </div>
    </div>
  );
};
