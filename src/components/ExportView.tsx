import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  ArrowLeft,
  CheckCircle2,
  Download,
  FileCheck2,
  Lock,
  Package,
  RefreshCw,
  Send,
  ShieldCheck,
  Unlock,
} from 'lucide-react';
import {
  AppSettings,
  DocumentPage,
  DocumentSession,
  PrivacyVerificationReport,
  ReconstructionResult,
} from '../types/document';
import { exportSanitizedPdf } from '../modules/export/pdfExporter';
import {
  ExportFormatChoice,
  exportNativeScrubbedOfficeForGroup,
  exportSelectedPagesInFormat,
} from '../modules/export/officeWrapperExporter';
import { summarizeSessionSourceFiles } from '../modules/importers/documentLoader';
import { AiPackageBuildResult, buildAiReadyPackage } from '../modules/export/aiPackageBuilder';

interface ExportViewProps {
  session: DocumentSession;
  settings: AppSettings;
  onUpdateSettings: (next: AppSettings) => void;
  onBackToWorkspace: () => void;
}

function triggerDownload(bytes: Uint8Array | string, fileName: string, mimeType: string) {
  const blob =
    typeof bytes === 'string'
      ? new Blob([bytes], { type: mimeType })
      : new Blob([new Uint8Array(bytes)], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export const ExportView: React.FC<ExportViewProps> = ({
  session,
  settings,
  onUpdateSettings,
  onBackToWorkspace,
}) => {
  const [previewPageIdx, setPreviewPageIdx] = useState(0);
  const [exportScope, setExportScope] = useState<'all' | 'specific'>('all');
  const [selectedIndices, setSelectedIndices] = useState<Set<number>>(
    () => new Set(session.pages.map((_, i) => i))
  );
  const [exportFormatChoice, setExportFormatChoice] = useState<ExportFormatChoice>('match_original');
  const [isDownloadingExport, setIsDownloadingExport] = useState(false);

  const [building, setBuilding] = useState(false);
  const [buildError, setBuildError] = useState<string | null>(null);
  const [pdfBytes, setPdfBytes] = useState<Uint8Array | null>(null);
  const [officeBytes, setOfficeBytes] = useState<Uint8Array | null>(null);
  const [aiPackage, setAiPackage] = useState<AiPackageBuildResult | null>(null);
  const [inspectTab, setInspectTab] = useState<'structure' | 'manifest' | 'prompt'>('structure');

  const [targetAiFormat, setTargetAiFormat] =
    useState<ReconstructionResult['targetFormat']>(
      session.category === 'xlsx' ? 'xlsx_csv' : 'docx_html'
    );
  const [aiSubmitting, setAiSubmitting] = useState(false);
  const [aiError, setAiError] = useState<string | null>(null);
  const [aiResult, setAiResult] = useState<ReconstructionResult | null>(null);

  const baseName = session.fileName.replace(/\.[^.]+$/, '') || 'document';
  const sourceFiles = useMemo(() => summarizeSessionSourceFiles(session), [session]);

  useEffect(() => {
    setSelectedIndices(new Set(session.pages.map((_, i) => i)));
    setExportScope('all');
    setPreviewPageIdx(0);
    setExportFormatChoice('match_original');
  }, [session.id, session.pages.length]);

  const selectedPages: DocumentPage[] = useMemo(() => {
    if (exportScope === 'all') return session.pages;
    return session.pages.filter((_, i) => selectedIndices.has(i));
  }, [session.pages, exportScope, selectedIndices]);

  const inferredOriginalLabel = useMemo(() => {
    if (selectedPages.length === 0) return 'Same as Inserted';
    const fmts = Array.from(
      new Set(
        selectedPages.map((p) => (p.sourceFormat || session.format).toUpperCase())
      )
    );
    if (fmts.length === 1) {
      return `Same as Inserted (${fmts[0]})`;
    }
    return `Same as Inserted (${fmts.join(' + ')} ZIP)`;
  }, [selectedPages, session.format]);

  const singleNativeOfficeMeta = useMemo(() => {
    if (selectedPages.length === 0) return null;
    const first = selectedPages[0];
    const sid = first.sourceFileId || session.id;
    const allSameSource = selectedPages.every((p) => (p.sourceFileId || session.id) === sid);
    const cat = first.sourceCategory || session.category;
    const buf = first.sourceBufferBase64 ?? session.originalBufferBase64;
    if (allSameSource && buf && (cat === 'docx' || cat === 'xlsx' || cat === 'pptx')) {
      return {
        category: cat,
        format: first.sourceFormat || session.format,
        bufferBase64: buf,
        fileName: first.sourceFileName || session.fileName,
      };
    }
    return null;
  }, [selectedPages, session]);

  const runBuildAndVerification = async () => {
    if (selectedPages.length === 0) {
      setPdfBytes(null);
      setOfficeBytes(null);
      setAiPackage(null);
      return;
    }

    setBuilding(true);
    setBuildError(null);
    try {
      const scopedSession: DocumentSession = {
        ...session,
        pages: selectedPages,
        pageCount: selectedPages.length,
      };

      const nextPdfBytes = await exportSanitizedPdf(selectedPages);
      setPdfBytes(nextPdfBytes);

      let nextOfficeBytes: Uint8Array | undefined;
      if (singleNativeOfficeMeta) {
        nextOfficeBytes = await exportNativeScrubbedOfficeForGroup(
          selectedPages,
          singleNativeOfficeMeta.category,
          singleNativeOfficeMeta.bufferBase64,
          session.purgeHiddenContentOnExport
        );
      }
      setOfficeBytes(nextOfficeBytes || null);

      const pkg = await buildAiReadyPackage(scopedSession, {
        exportedPdfBytes: nextPdfBytes,
        exportedOfficeBytes: nextOfficeBytes,
      });
      setAiPackage(pkg);
    } catch (err) {
      setBuildError(
        err instanceof Error ? err.message : 'Failed to compile sanitized export artifacts.'
      );
    } finally {
      setBuilding(false);
    }
  };

  useEffect(() => {
    runBuildAndVerification();
  }, [session, exportScope, selectedIndices]); // eslint-disable-line react-hooks/exhaustive-deps

  const report: PrivacyVerificationReport | undefined = aiPackage?.verificationReport;

  const handlePrimaryExport = async (choiceOverride?: ExportFormatChoice) => {
    if (selectedPages.length === 0) {
      setBuildError('Select at least one page or image to export.');
      return;
    }
    setIsDownloadingExport(true);
    setBuildError(null);
    try {
      const res = await exportSelectedPagesInFormat(
        session,
        selectedPages,
        choiceOverride || exportFormatChoice
      );
      triggerDownload(res.bytes, res.fileName, res.mimeType);
    } catch (err) {
      setBuildError(err instanceof Error ? err.message : 'Failed to export selected items.');
    } finally {
      setIsDownloadingExport(false);
    }
  };

  const renderStatusBanner = () => {
    if (!report) return null;
    if (report.status === 'verified_safe') {
      return (
        <div className="bg-emerald-50 border border-emerald-200 rounded-lg p-4 flex items-start gap-3">
          <ShieldCheck className="w-5 h-5 text-emerald-700 mt-0.5 shrink-0" aria-hidden="true" />
          <div className="space-y-1">
            <div className="text-sm font-semibold text-emerald-950">
              Privacy Verification: Verified Safe
            </div>
            <p className="text-xs text-emerald-900">
              All automated byte-level, XML, PDF content-stream, and AI-package containment checks passed. No removed text tokens, hidden comments, undo stacks, or original files were detected in the export.
            </p>
            {report.warnings.map((w, i) => (
              <p key={i} className="text-xs text-amber-800 pt-1">
                Note: {w}
              </p>
            ))}
          </div>
        </div>
      );
    }

    if (report.status === 'verification_incomplete') {
      return (
        <div className="bg-amber-50 border border-amber-200 rounded-lg p-4 flex items-start gap-3">
          <AlertTriangle className="w-5 h-5 text-amber-700 mt-0.5 shrink-0" aria-hidden="true" />
          <div className="space-y-1">
            <div className="text-sm font-semibold text-amber-950">
              Privacy Verification: Verification Incomplete
            </div>
            <p className="text-xs text-amber-900">
              {report.warnings[0] ||
                'Verification could not complete all checks. Review the preview before exporting.'}
            </p>
          </div>
        </div>
      );
    }

    return (
      <div className="bg-red-50 border border-red-200 rounded-lg p-4 flex items-start gap-3">
        <AlertCircle className="w-5 h-5 text-red-700 mt-0.5 shrink-0" aria-hidden="true" />
        <div className="space-y-1">
          <div className="text-sm font-semibold text-red-950">
            Privacy Verification: Verification Failed — AI Submission Blocked
          </div>
          {report.blockedReasons.map((r, i) => (
            <p key={i} className="text-xs text-red-900">
              {r}
            </p>
          ))}
        </div>
      </div>
    );
  };

  const handleManualAiSubmit = async () => {
    if (!aiPackage || !report || report.status !== 'verified_safe') return;
    setAiSubmitting(true);
    setAiError(null);
    try {
      const response = await fetch('/api/ai/reconstruct', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          userExplicitlyInitiated: true,
          verificationStatus: report.status,
          targetOutputFormat: targetAiFormat,
          structure: aiPackage.structure,
          reconstructionPrompt: aiPackage.reconstructionPrompt,
          sanitizedPageImages: selectedPages.map((p) => p.currentDataUrl).slice(0, 6),
        }),
      });
      const data = await response.json();
      if (!response.ok) {
        throw new Error(data.error || 'AI reconstruction request failed.');
      }
      setAiResult(data as ReconstructionResult);
    } catch (err) {
      setAiError(err instanceof Error ? err.message : 'Failed to submit sanitized package.');
    } finally {
      setAiSubmitting(false);
    }
  };

  const previewPage = session.pages[previewPageIdx] || session.pages[0];

  return (
    <div className="max-w-6xl mx-auto px-6 py-8 space-y-8">
      {/* Header */}
      <div className="flex flex-wrap items-center justify-between gap-4 pb-5 border-b border-slate-200">
        <div className="space-y-1">
          <button
            type="button"
            onClick={onBackToWorkspace}
            className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#091E3A] hover:underline mb-1"
          >
            <ArrowLeft className="w-3.5 h-3.5" aria-hidden="true" />
            Return to Cleaning Studio
          </button>
          <h1 className="text-xl font-bold text-[#091E3A]">
            Export, Privacy Verification &amp; AI Package
          </h1>
          <p className="text-xs text-slate-600 tabular-nums">
            {session.fileName} · {selectedPages.length} of {session.pageCount} page(s) targeted
            {report?.packageSha256 ? ` · SHA-256 ${report.packageSha256.slice(0, 12)}...` : ''}
          </p>
        </div>

        <button
          type="button"
          disabled={building}
          onClick={runBuildAndVerification}
          className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
        >
          <RefreshCw className={`w-3.5 h-3.5 ${building ? 'animate-spin' : ''}`} aria-hidden="true" />
          Re-run Privacy Inspection
        </button>
      </div>

      {buildError && (
        <div className="bg-red-50 border border-red-200 rounded-md p-4 text-xs text-red-900">
          {buildError}
        </div>
      )}

      {renderStatusBanner()}

      {/* Two-Column Split: Sanitized Preview + Direct Export / Verification Table */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-8 items-start">
        {/* Left: Sanitized Output Preview */}
        <div className="lg:col-span-6 bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <div className="flex items-center justify-between gap-2 flex-wrap">
            <h2 className="text-sm font-semibold text-slate-900">Sanitized Output Preview</h2>
            {session.pages.length > 1 && (
              <div className="flex items-center flex-wrap gap-1.5 text-xs">
                {session.pages.map((p, idx) => (
                  <button
                    key={p.index}
                    type="button"
                    onClick={() => setPreviewPageIdx(idx)}
                    className={`px-2 py-1 rounded border tabular-nums ${
                      idx === previewPageIdx
                        ? 'border-[#091E3A] bg-[#091E3A]/10 text-[#091E3A] font-semibold'
                        : 'border-slate-200 text-slate-600'
                    }`}
                  >
                    {idx + 1}
                  </button>
                ))}
              </div>
            )}
          </div>

          {previewPage && (
            <div className="border border-slate-200 rounded bg-slate-100 p-3 flex items-center justify-center max-h-[520px] overflow-auto">
              <img
                src={previewPage.currentDataUrl}
                alt={`Sanitized preview of ${previewPage.label}`}
                className="max-w-full h-auto shadow-sm bg-white"
              />
            </div>
          )}
        </div>

        {/* Right: Selective Format Exporter + Verification Report + AI Package */}
        <div className="lg:col-span-6 space-y-6">
          {/* Selective Scope & Multi-Format Export */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h2 className="text-sm font-semibold text-slate-900">Export Sanitized Document</h2>
              <span className="text-[11px] font-medium text-slate-600 tabular-nums">
                {selectedPages.length} / {session.pages.length} selected
              </span>
            </div>

            {/* Scope Toggle: All vs Specific */}
            <div className="space-y-2.5">
              <div className="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-md border border-slate-200">
                <button
                  type="button"
                  onClick={() => setExportScope('all')}
                  className={`px-3 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                    exportScope === 'all'
                      ? 'bg-[#091E3A] text-white shadow-sm'
                      : 'text-slate-700 hover:text-slate-900'
                  }`}
                >
                  All Files &amp; Pages ({session.pages.length})
                </button>
                <button
                  type="button"
                  onClick={() => setExportScope('specific')}
                  className={`px-3 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                    exportScope === 'specific'
                      ? 'bg-[#091E3A] text-white shadow-sm'
                      : 'text-slate-700 hover:text-slate-900'
                  }`}
                >
                  Specific Pages / Files ({selectedIndices.size})
                </button>
              </div>

              {exportScope === 'specific' && (
                <div className="border border-slate-200 rounded-md p-3 bg-slate-50 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-[11px] font-semibold text-slate-700">
                      Choose items to include in export:
                    </span>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => setSelectedIndices(new Set(session.pages.map((_, i) => i)))}
                        className="px-2 py-0.5 text-[11px] font-medium bg-white border border-slate-300 rounded hover:bg-slate-100 whitespace-nowrap"
                      >
                        Select All
                      </button>
                      <button
                        type="button"
                        onClick={() => setSelectedIndices(new Set())}
                        className="px-2 py-0.5 text-[11px] font-medium bg-white border border-slate-300 rounded hover:bg-slate-100 whitespace-nowrap"
                      >
                        Clear
                      </button>
                    </div>
                  </div>

                  {sourceFiles.length > 1 && (
                    <div className="flex flex-wrap items-center gap-1.5 pt-1 border-t border-slate-200">
                      <span className="text-[11px] text-slate-500 mr-1">By file:</span>
                      {sourceFiles.map((sf) => {
                        const allChecked = sf.pageIndices.every((idx) => selectedIndices.has(idx));
                        return (
                          <button
                            key={sf.sourceFileId}
                            type="button"
                            onClick={() => {
                              setSelectedIndices((prev) => {
                                const next = new Set(prev);
                                sf.pageIndices.forEach((idx) => {
                                  if (allChecked) next.delete(idx);
                                  else next.add(idx);
                                });
                                return next;
                              });
                            }}
                            className={`px-2 py-0.5 text-[11px] rounded border transition-colors whitespace-nowrap ${
                              allChecked
                                ? 'border-[#091E3A] bg-[#091E3A]/10 text-[#091E3A] font-semibold'
                                : 'border-slate-300 bg-white text-slate-600 hover:bg-slate-100'
                            }`}
                          >
                            {sf.sourceFileName} ({sf.sourceFormat.toUpperCase()})
                          </button>
                        );
                      })}
                    </div>
                  )}

                  <div className="max-h-40 overflow-y-auto space-y-1 pr-1">
                    {session.pages.map((p, idx) => {
                      const checked = selectedIndices.has(idx);
                      const fmtBadge = (p.sourceFormat || session.format).toUpperCase();
                      return (
                        <label
                          key={p.index}
                          className={`flex items-center justify-between gap-2 px-2.5 py-1.5 rounded border text-xs cursor-pointer ${
                            checked
                              ? 'border-[#091E3A]/40 bg-white text-slate-900'
                              : 'border-slate-200 bg-slate-100/60 text-slate-500'
                          }`}
                        >
                          <span className="flex items-center gap-2 min-w-0">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={(e) => {
                                const on = e.target.checked;
                                setSelectedIndices((prev) => {
                                  const next = new Set(prev);
                                  if (on) next.add(idx);
                                  else next.delete(idx);
                                  return next;
                                });
                              }}
                              className="accent-[#091E3A] h-3.5 w-3.5 shrink-0"
                            />
                            <span className="truncate">{p.label}</span>
                          </span>
                          <span className="font-mono text-[10px] px-1.5 py-0.5 rounded bg-slate-100 border border-slate-200 text-slate-600 shrink-0">
                            {fmtBadge}
                          </span>
                        </label>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            {/* Format Chooser */}
            <div className="space-y-2">
              <label
                htmlFor="export-format-select"
                className="block text-xs font-semibold text-slate-700"
              >
                Save Format
              </label>
              <div className="flex flex-wrap sm:flex-nowrap items-center gap-2.5">
                <select
                  id="export-format-select"
                  value={exportFormatChoice}
                  onChange={(e) => setExportFormatChoice(e.target.value as ExportFormatChoice)}
                  className="flex-1 min-w-0 border border-slate-300 rounded-md px-3 py-2 text-xs bg-white text-slate-900 font-medium"
                >
                  <option value="match_original">{inferredOriginalLabel}</option>
                  <option value="pdf">Flattened PDF (.pdf)</option>
                  <option value="docx">Word Document (.docx)</option>
                  <option value="xlsx">Excel Workbook (.xlsx)</option>
                  <option value="pptx">PowerPoint Presentation (.pptx)</option>
                  <option value="png">PNG Image(s) (.png — No EXIF)</option>
                  <option value="jpg">JPEG Image(s) (.jpg — No EXIF)</option>
                  <option value="tiff">TIFF Image(s) (.tiff)</option>
                </select>

                <button
                  type="button"
                  disabled={selectedPages.length === 0 || isDownloadingExport}
                  onClick={() => handlePrimaryExport()}
                  className="inline-flex items-center justify-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-[#9B1C24] hover:bg-[#7F151C] disabled:opacity-50 rounded-md transition-colors whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  {isDownloadingExport
                    ? 'Preparing Export...'
                    : `Save Selected (${selectedPages.length})`}
                </button>
              </div>
              <p className="text-[11px] text-slate-500">
                By default, each file exports in the same format you inserted (or a single ZIP if multiple mixed files are selected), or choose any output format above.
              </p>
            </div>

            {/* Quick One-Click Format Shortcuts */}
            <div className="pt-2 border-t border-slate-100 flex flex-wrap gap-2">
              <button
                type="button"
                disabled={selectedPages.length === 0 || isDownloadingExport}
                onClick={() => handlePrimaryExport('png')}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded-md whitespace-nowrap disabled:opacity-50"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                PNG
              </button>
              <button
                type="button"
                disabled={selectedPages.length === 0 || isDownloadingExport}
                onClick={() => handlePrimaryExport('jpg')}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded-md whitespace-nowrap disabled:opacity-50"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                JPEG
              </button>
              <button
                type="button"
                disabled={selectedPages.length === 0 || isDownloadingExport}
                onClick={() => handlePrimaryExport('tiff')}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded-md whitespace-nowrap disabled:opacity-50"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                TIFF
              </button>
              <button
                type="button"
                disabled={!pdfBytes || selectedPages.length === 0}
                onClick={() => {
                  if (pdfBytes) triggerDownload(pdfBytes, `${baseName}_sanitized.pdf`, 'application/pdf');
                }}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-800 bg-slate-100 hover:bg-slate-200 rounded-md whitespace-nowrap disabled:opacity-50"
              >
                <FileCheck2 className="w-3.5 h-3.5" aria-hidden="true" />
                Flattened PDF
              </button>
              {officeBytes && singleNativeOfficeMeta && (
                <button
                  type="button"
                  onClick={() => {
                    const outBase = singleNativeOfficeMeta.fileName.replace(/\.[^.]+$/, '') || baseName;
                    triggerDownload(
                      officeBytes,
                      `${outBase}_sanitized.${singleNativeOfficeMeta.format}`,
                      'application/octet-stream'
                    );
                  }}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-[#091E3A] bg-[#091E3A]/5 border border-[#091E3A]/20 hover:bg-[#091E3A]/10 rounded-md whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  Native .{singleNativeOfficeMeta.format.toUpperCase()}
                </button>
              )}
            </div>
          </div>

          {/* Verification Report Table */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
            <h2 className="text-sm font-semibold text-slate-900">
              Export Verification Report
            </h2>
            {report ? (
              <div className="divide-y divide-slate-100 text-xs">
                {report.checks.map((chk) => (
                  <div key={chk.id} className="py-2.5 flex items-start gap-2.5">
                    {chk.passed ? (
                      <CheckCircle2 className="w-4 h-4 text-emerald-700 mt-0.5 shrink-0" aria-hidden="true" />
                    ) : (
                      <AlertCircle className="w-4 h-4 text-red-700 mt-0.5 shrink-0" aria-hidden="true" />
                    )}
                    <div>
                      <div className="font-medium text-slate-900">{chk.label}</div>
                      <div className="text-slate-600 mt-0.5">{chk.details}</div>
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <p className="text-xs text-slate-500">
                {selectedPages.length === 0
                  ? 'Select at least one page or file to run verification.'
                  : 'Running verification checks...'}
              </p>
            )}
          </div>

          {/* PREPARE FOR AI Package */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
            <div className="space-y-1">
              <h2 className="text-sm font-semibold text-slate-900">
                AI-Ready Sanitized Package
              </h2>
              <p className="text-xs text-slate-600">
                Bundles cleaned page renders, non-sensitive table/layout JSON, SHA-256 manifest, verification report, and AI reconstruction instructions.
              </p>
            </div>

            <button
              type="button"
              disabled={!aiPackage || report?.status === 'verification_failed' || selectedPages.length === 0}
              onClick={() => {
                if (aiPackage) {
                  triggerDownload(
                    aiPackage.zipBytes,
                    `${baseName}_AI_READY_PACKAGE.zip`,
                    'application/zip'
                  );
                }
              }}
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-xs font-semibold text-white bg-[#091E3A] hover:bg-[#142D52] disabled:opacity-50 rounded-md transition-colors whitespace-nowrap"
            >
              <Package className="w-4 h-4" aria-hidden="true" />
              Download PREPARE FOR AI Package (.zip)
            </button>
          </div>
        </div>
      </div>

      {/* Inspect Package Contents Before Sharing */}
      {aiPackage && (
        <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <h2 className="text-sm font-semibold text-slate-900">
              Final Package Inspection (Zero Original Data Verified)
            </h2>
            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md text-xs">
              {(
                [
                  { id: 'structure', label: 'document_structure.json' },
                  { id: 'manifest', label: 'manifest.json' },
                  { id: 'prompt', label: 'AI_RECONSTRUCTION_PROMPT.md' },
                ] as const
              ).map((t) => (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => setInspectTab(t.id)}
                  className={`px-3 py-1 rounded font-mono text-[11px] whitespace-nowrap ${
                    inspectTab === t.id
                      ? 'bg-white text-slate-900 shadow-sm font-medium'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {t.label}
                </button>
              ))}
            </div>
          </div>

          <pre className="bg-slate-900 text-slate-100 rounded-md p-4 text-xs overflow-auto max-h-64 leading-relaxed">
            {inspectTab === 'structure'
              ? JSON.stringify(aiPackage.structure, null, 2)
              : inspectTab === 'manifest'
                ? JSON.stringify(aiPackage.manifest, null, 2)
                : aiPackage.reconstructionPrompt}
          </pre>
        </section>
      )}

      {/* Optional User-Initiated Manual AI Reconstruction */}
      <section className="bg-white border border-slate-200 rounded-lg p-6 space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="space-y-1 max-w-2xl">
            <h2 className="text-sm font-semibold text-slate-900">
              Optional: Manual AI-Assisted Document Reconstruction
            </h2>
            <p className="text-xs text-slate-600">
              Never runs automatically. Only after reviewing the verified package above, you may manually submit the sanitized package (never the original file) to reconstruct an editable layout.
            </p>
          </div>

          <button
            type="button"
            onClick={() =>
              onUpdateSettings({
                ...settings,
                offlineAirGappedMode: !settings.offlineAirGappedMode,
              })
            }
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium border border-slate-300 rounded-md bg-slate-50 hover:bg-slate-100 text-slate-800 whitespace-nowrap"
          >
            {settings.offlineAirGappedMode ? (
              <>
                <Lock className="w-3.5 h-3.5 text-emerald-700" aria-hidden="true" />
                Unlock Air-Gap Lock for Manual AI Step
              </>
            ) : (
              <>
                <Unlock className="w-3.5 h-3.5 text-[#9B1C24]" aria-hidden="true" />
                Re-enable Strict Air-Gap Lock
              </>
            )}
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-3 pt-2">
          <select
            aria-label="Target reconstructed editable format"
            value={targetAiFormat}
            onChange={(e) =>
              setTargetAiFormat(e.target.value as ReconstructionResult['targetFormat'])
            }
            className="border border-slate-300 rounded-md px-3 py-2 text-xs bg-white text-slate-900"
          >
            <option value="docx_html">Editable Word Document (.doc / HTML-Word)</option>
            <option value="xlsx_csv">Editable Excel Spreadsheet (.csv)</option>
            <option value="markdown_blueprint">Structured Layout Blueprint (.md)</option>
          </select>

          <button
            type="button"
            disabled={
              settings.offlineAirGappedMode ||
              aiSubmitting ||
              report?.status !== 'verified_safe'
            }
            onClick={handleManualAiSubmit}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-40 rounded-md transition-colors whitespace-nowrap"
          >
            <Send className="w-3.5 h-3.5" aria-hidden="true" />
            {aiSubmitting
              ? 'Reconstructing from Sanitized Package...'
              : 'Manually Submit Verified Package to AI'}
          </button>
        </div>

        {settings.offlineAirGappedMode && (
          <p className="text-xs text-slate-500">
            Air-Gapped Offline Mode is locked. You can still download the AI-Ready ZIP package above for completely offline local models, or unlock to run manual reconstruction.
          </p>
        )}

        {aiError && (
          <div className="bg-red-50 border border-red-200 rounded p-3 text-xs text-red-900">
            {aiError}
          </div>
        )}

        {aiResult && (
          <div className="border-t border-slate-200 pt-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="text-xs font-semibold text-slate-900">
                Reconstructed Output: {aiResult.title}
              </div>
              <button
                type="button"
                onClick={() => {
                  const ext =
                    aiResult.targetFormat === 'docx_html'
                      ? 'doc'
                      : aiResult.targetFormat === 'xlsx_csv'
                        ? 'csv'
                        : 'md';
                  const mime =
                    aiResult.targetFormat === 'docx_html'
                      ? 'application/msword'
                      : aiResult.targetFormat === 'xlsx_csv'
                        ? 'text/csv'
                        : 'text/markdown';
                  triggerDownload(aiResult.content, `${baseName}_reconstructed.${ext}`, mime);
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-[#9B1C24] hover:bg-[#7F151C] rounded-md whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                Download Editable File
              </button>
            </div>
            {aiResult.notes.length > 0 && (
              <ul className="text-xs text-slate-600 list-disc pl-5 space-y-1">
                {aiResult.notes.map((n, i) => (
                  <li key={i}>{n}</li>
                ))}
              </ul>
            )}
            <pre className="bg-slate-50 border border-slate-200 rounded p-4 text-xs overflow-auto max-h-72 text-slate-800">
              {aiResult.content}
            </pre>
          </div>
        )}
      </section>
    </div>
  );
};
