import React, { useRef } from 'react';
import { Upload } from 'lucide-react';
import { motion, useReducedMotion } from 'motion/react';
import { MohaEmblem } from './MohaEmblem';
import { PWAInstallButton } from './PWAInstallButton';

export type AppView = 'dashboard' | 'workspace' | 'export' | 'docs';

interface TopBarProps {
  activeView: AppView;
  hasActiveSession: boolean;
  onNavigate: (view: AppView) => void;
  onImportFiles: (files: FileList) => void;
}

export const TopBar: React.FC<TopBarProps> = ({
  activeView,
  hasActiveSession,
  onNavigate,
  onImportFiles,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const prefersReducedMotion = useReducedMotion();

  const navItems: Array<{ id: AppView; label: string; disabled?: boolean }> = [
    { id: 'dashboard', label: '1. Overview & Import' },
    { id: 'workspace', label: '2. Cleaning Studio', disabled: !hasActiveSession },
    { id: 'export', label: '3. Verify & Export', disabled: !hasActiveSession },
    { id: 'docs', label: 'Desktop App & Docs' },
  ];

  return (
    <header className="sticky top-0 z-30 bg-[#091E3A] text-white border-t-[3px] border-t-[#9B1C24] shadow-sm">
      <div className="h-[1px] bg-[#D4A64A]/70 w-full" />
      <div className="h-16 px-6 flex items-center justify-between gap-6 border-b border-[#1E3A5F]">
        {/* Zone 1: Official Ministry Emblem & Title */}
        <button
          type="button"
          onClick={() => onNavigate('dashboard')}
          className="flex items-center gap-3 text-left whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-amber-300/70 rounded py-1"
        >
          <MohaEmblem size={42} className="shrink-0" />
          <span className="leading-tight">
            <span className="block text-[10px] font-semibold tracking-wider text-[#F3D58D] uppercase">
              Government of Nepal · गृह मन्त्रालय
            </span>
            <span className="block text-sm font-bold tracking-wide text-white uppercase">
              Ministry of Home Affairs
            </span>
            <span className="block text-[11px] font-normal text-slate-300">
              Document Sanitization &amp; Reconstruction Desk
            </span>
          </span>
        </button>

        {/* Zone 2: Workflow navigation with smooth shared-layout active indicator */}
        <nav className="flex items-center gap-6 overflow-x-auto h-full" aria-label="Primary navigation">
          {navItems.map((item) => {
            const isActive = activeView === item.id;
            return (
              <button
                key={item.id}
                type="button"
                disabled={item.disabled}
                onClick={() => onNavigate(item.id)}
                className={`relative h-full inline-flex items-center text-xs font-semibold tracking-wide whitespace-nowrap shrink-0 transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-white/60 ${
                  isActive
                    ? 'text-white'
                    : item.disabled
                      ? 'text-slate-500 cursor-not-allowed'
                      : 'text-slate-300 hover:text-white'
                }`}
              >
                {item.label}
                {isActive && (
                  <motion.span
                    layoutId={prefersReducedMotion ? undefined : 'moha-active-nav-underline'}
                    transition={{ type: 'spring', stiffness: 420, damping: 36 }}
                    className="absolute bottom-0 inset-x-0 h-[2.5px] bg-[#D4A64A] rounded-t"
                  />
                )}
              </button>
            );
          })}
        </nav>

        {/* Zone 3: App install + Import Document */}
        <div className="flex items-center gap-2.5 shrink-0">
          <PWAInstallButton />
          <input
            ref={fileInputRef}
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
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-[#9B1C24] hover:bg-[#7F151C] active:scale-[0.98] border border-[#D4A64A]/40 rounded-md transition-all whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-amber-300"
          >
            <Upload className="w-3.5 h-3.5" aria-hidden="true" />
            Import Files
          </button>
        </div>
      </div>
    </header>
  );
};
