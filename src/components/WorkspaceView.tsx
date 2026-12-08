import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  Check,
  Eraser,
  Eye,
  FileText,
  Hand,
  Layers,
  Plus,
  Redo2,
  RotateCcw,
  Save,
  ScanText,
  ShieldAlert,
  Trash,
  Trash2,
  Undo2,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import {
  AppSettings,
  BoundingBox,
  BrushTargetMode,
  DocumentPage,
  DocumentSession,
  EraseAppearance,
} from '../types/document';
import {
  applyBrushStrokeToPixels,
  clientToDocumentCoords,
  eraseAllExceptTextInPixels,
  eraseBoundingBoxInPixels,
  Point2D,
  restorePixelsFromOriginal,
} from '../modules/cleaning/brushEngine';
import {
  buildTextOnlyPixelMask,
  computeAreaCoverageFraction,
  detectTextRegionsByCV,
  TextOnlyMaskBundle,
} from '../modules/cleaning/cvTextDetector';
import { detectTextForPage, OcrDetectionResult } from '../modules/cleaning/ocrEngine';
import {
  removePagesFromSession,
  removeSourceFileFromSession,
  summarizeSessionSourceFiles,
} from '../modules/importers/documentLoader';

interface WorkspaceViewProps {
  session: DocumentSession;
  settings: AppSettings;
  onUpdateSession: (next: DocumentSession) => void;
  onAppendFiles?: (files: FileList) => Promise<void> | void;
  onCloseSession?: () => void;
  onSaveLocal: () => Promise<void>;
  onProceedToExport: () => void;
}

function boxesOverlap(a: BoundingBox, b: BoundingBox): boolean {
  return (
    a.x < b.x + b.width &&
    a.x + a.width > b.x &&
    a.y < b.y + b.height &&
    a.y + a.height > b.y
  );
}

export const WorkspaceView: React.FC<WorkspaceViewProps> = ({
  session,
  settings,
  onUpdateSession,
  onAppendFiles,
  onCloseSession,
  onSaveLocal,
  onProceedToExport,
}) => {
  const [activePageIdx, setActivePageIdx] = useState(0);
  const [selectedPageIndices, setSelectedPageIndices] = useState<Set<number>>(() => new Set());
  const [batchEraseScope, setBatchEraseScope] = useState<'current' | 'selected' | 'all'>('current');
  const [toolMode, setToolMode] = useState<'brush' | 'restore' | 'pan'>('brush');
  const [erasePassByPage, setErasePassByPage] = useState<Record<number, number>>({});
  const [brushTargetMode, setBrushTargetMode] = useState<BrushTargetMode>(
    settings.defaultBrushTarget || 'text_only'
  );
  const [showTextMaskOverlay, setShowTextMaskOverlay] = useState(false);
  const [maskIndexingState, setMaskIndexingState] = useState<'idle' | 'indexing' | 'ready'>('idle');
  const [brushSize, setBrushSize] = useState(settings.defaultBrushSize);
  const [appearance, setAppearance] = useState<EraseAppearance>(settings.defaultEraseAppearance);
  const [customColor, setCustomColor] = useState(settings.defaultCustomColor);
  const [zoom, setZoom] = useState(1.0);
  const [panOffset, setPanOffset] = useState<Point2D>({ x: 0, y: 0 });
  const [isDetectingText, setIsDetectingText] = useState(false);
  const [reviewingCandidates, setReviewingCandidates] = useState(false);
  const [statusNotice, setStatusNotice] = useState<string | null>(null);
  const [saveFeedback, setSaveFeedback] = useState<string | null>(null);
  const [spacePressed, setSpacePressed] = useState(false);

  const viewportRef = useRef<HTMLDivElement>(null);
  const appendInputRef = useRef<HTMLInputElement>(null);
  const stageTransformRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const overlayCanvasRef = useRef<HTMLCanvasElement>(null);
  const cursorReadoutRef = useRef<HTMLSpanElement>(null);
  const textMaskBundleRef = useRef<TextOnlyMaskBundle | null>(null);
  const lastBakedCanvasUrlRef = useRef<string | null>(null);
  const lastLoadedKeyRef = useRef<string>('');
  const originalImageRef = useRef<HTMLImageElement | null>(null);
  const originalImageDataRef = useRef<ImageData | null>(null);
  const lastOrigLoadedKeyRef = useRef<string>('');
  const sessionRef = useRef(session);
  sessionRef.current = session;

  const panOffsetRef = useRef<Point2D>(panOffset);
  panOffsetRef.current = panOffset;
  const cursorDocPosRef = useRef<Point2D | null>(null);
  const overlayRafRef = useRef<number | null>(null);
  const panRafRef = useRef<number | null>(null);

  const isDrawingRef = useRef(false);
  const isPanningRef = useRef(false);
  const panStartRef = useRef<{ clientX: number; clientY: number; origX: number; origY: number }>({
    clientX: 0,
    clientY: 0,
    origX: 0,
    origY: 0,
  });
  const strokePointsRef = useRef<Point2D[]>([]);
  const activeImageDataRef = useRef<ImageData | null>(null);
  const strokeBoundsRef = useRef<BoundingBox | null>(null);
  const preStrokeDataUrlRef = useRef<string>('');
  const inFlightOcrRef = useRef<Map<string, Promise<OcrDetectionResult>>>(new Map());

  const putDirtyRect = (
    ctx: CanvasRenderingContext2D,
    imgData: ImageData,
    box: BoundingBox,
    width: number,
    height: number
  ) => {
    if (box.width <= 0 || box.height <= 0) return;
    const dx = Math.max(0, Math.floor(box.x) - 2);
    const dy = Math.max(0, Math.floor(box.y) - 2);
    const x2 = Math.min(width, Math.ceil(box.x + box.width) + 2);
    const y2 = Math.min(height, Math.ceil(box.y + box.height) + 2);
    const dw = x2 - dx;
    const dh = y2 - dy;
    if (dw > 0 && dh > 0) {
      ctx.putImageData(imgData, 0, 0, dx, dy, dw, dh);
    }
  };

  const runDeduplicatedOcr = useCallback(
    (pageIndex: number, dataUrl: string, passLevel = 1) => {
      const key = `${pageIndex}:p${passLevel}:${dataUrl.length}:${dataUrl.slice(-32)}`;
      const existing = inFlightOcrRef.current.get(key);
      if (existing) return existing;
      const p = detectTextForPage(pageIndex, dataUrl, settings.ocrLanguage, passLevel).finally(() => {
        inFlightOcrRef.current.delete(key);
      });
      inFlightOcrRef.current.set(key, p);
      return p;
    },
    [settings.ocrLanguage]
  );

  const currentPage: DocumentPage | undefined = session.pages[activePageIdx];

  // Reset active page index, page checkboxes, and pass tracking when loading a new document session
  useEffect(() => {
    setSelectedPageIndices(new Set());
    setBatchEraseScope('current');
    setErasePassByPage({});
  }, [session.id]);

  useEffect(() => {
    if (activePageIdx >= session.pages.length) {
      setActivePageIdx(0);
    }
    setSelectedPageIndices((prev) => {
      const next = new Set<number>();
      prev.forEach((idx) => {
        if (idx >= 0 && idx < session.pages.length) next.add(idx);
      });
      return next.size === prev.size ? prev : next;
    });
  }, [session.pages.length, activePageIdx]);

  // Fit zoom to viewport when opening a new page or document
  const handleFitToViewport = useCallback(() => {
    if (!viewportRef.current || !currentPage) return;
    const rect = viewportRef.current.getBoundingClientRect();
    const availW = Math.max(320, rect.width - 64);
    const availH = Math.max(320, rect.height - 64);
    const fitScale = Math.min(availW / currentPage.width, availH / currentPage.height, 1.25);
    setZoom(Math.max(0.25, Math.round(fitScale * 100) / 100));
    setPanOffset({ x: 0, y: 0 });
  }, [currentPage]);

  useEffect(() => {
    handleFitToViewport();
    setReviewingCandidates(false);
  }, [session.id, activePageIdx]); // eslint-disable-line react-hooks/exhaustive-deps

  // Spacebar temporary pan support
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.code === 'Space' && document.activeElement?.tagName !== 'INPUT') {
        e.preventDefault();
        setSpacePressed(true);
      }
    };
    const onKeyUp = (e: KeyboardEvent) => {
      if (e.code === 'Space') setSpacePressed(false);
    };
    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('keyup', onKeyUp);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('keyup', onKeyUp);
    };
  }, []);

  // Draw current baked page pixels onto primary canvas & build Text-Only mask when needed
  useEffect(() => {
    if (!currentPage || !canvasRef.current) return;
    const pageKey = `${session.id}:${currentPage.index}:${brushTargetMode}`;

    // Skip expensive image decode & full-page CV scan when canvas already holds this baked state
    if (
      lastLoadedKeyRef.current === pageKey &&
      lastBakedCanvasUrlRef.current === currentPage.currentDataUrl &&
      (brushTargetMode !== 'text_only' || textMaskBundleRef.current !== null)
    ) {
      return;
    }

    const canvas = canvasRef.current;
    if (canvas.width !== currentPage.width) canvas.width = currentPage.width;
    if (canvas.height !== currentPage.height) canvas.height = currentPage.height;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) return;

    if (!currentPage.currentDataUrl) {
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      textMaskBundleRef.current = null;
      lastLoadedKeyRef.current = pageKey;
      lastBakedCanvasUrlRef.current = '';
      return;
    }

    let cancelled = false;
    const img = new Image();
    img.onload = async () => {
      if (cancelled) return;
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      lastLoadedKeyRef.current = pageKey;
      lastBakedCanvasUrlRef.current = currentPage.currentDataUrl;

      if (brushTargetMode === 'text_only') {
        const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
        const alreadyErasedAllText = currentPage.redactedRegions.some(
          (r) => r.method === 'full_text_erase'
        );
        const cvCands = detectTextRegionsByCV(
          imgData.data,
          canvas.width,
          canvas.height,
          currentPage.index
        );
        const initialCands =
          currentPage.textCandidates.length > 0 && !alreadyErasedAllText
            ? [
                ...currentPage.textCandidates,
                ...cvCands.filter(
                  (cv) => computeAreaCoverageFraction(cv.bbox, currentPage.textCandidates) < 0.7
                ),
              ]
            : cvCands;

        textMaskBundleRef.current = buildTextOnlyPixelMask(
          imgData.data,
          canvas.width,
          canvas.height,
          initialCands
        );

        // If scanned page has never been OCR-indexed yet, run offline EN+NE OCR once in background
        if (currentPage.isScanned && currentPage.textCandidates.length === 0) {
          setMaskIndexingState('indexing');
          try {
            const ocrRes = await runDeduplicatedOcr(currentPage.index, currentPage.currentDataUrl);
            if (cancelled) return;
            textMaskBundleRef.current = buildTextOnlyPixelMask(
              imgData.data,
              canvas.width,
              canvas.height,
              ocrRes.candidates
            );
            const curSess = sessionRef.current;
            const targetPg = curSess.pages[activePageIdx];
            if (targetPg && targetPg.index === currentPage.index && targetPg.textCandidates.length === 0) {
              onUpdateSession({
                ...curSess,
                pages: curSess.pages.map((p, i) =>
                  i === activePageIdx ? { ...p, textCandidates: ocrRes.candidates } : p
                ),
              });
            }
            setMaskIndexingState('ready');
          } catch {
            if (!cancelled) setMaskIndexingState('ready');
          }
        } else {
          setMaskIndexingState('ready');
        }
      } else {
        textMaskBundleRef.current = null;
        setMaskIndexingState('idle');
      }
    };
    img.src = currentPage.currentDataUrl;

    return () => {
      cancelled = true;
    };
  }, [
    session.id,
    currentPage?.currentDataUrl,
    currentPage?.width,
    currentPage?.height,
    currentPage?.index,
    brushTargetMode,
    settings.ocrLanguage,
  ]); // eslint-disable-line react-hooks/exhaustive-deps

  // Imperative zero-re-render overlay drawer (brush cursor ring + candidate review boxes)
  const overlayStateRef = useRef({
    currentPage,
    reviewingCandidates,
    showTextMaskOverlay,
    brushTargetMode,
    toolMode,
    spacePressed,
    brushSize,
    appearance,
    zoom,
  });
  overlayStateRef.current = {
    currentPage,
    reviewingCandidates,
    showTextMaskOverlay,
    brushTargetMode,
    toolMode,
    spacePressed,
    brushSize,
    appearance,
    zoom,
  };

  const drawOverlayCanvas = useCallback(() => {
    const {
      currentPage: pg,
      reviewingCandidates: reviewing,
      showTextMaskOverlay: showMask,
      brushTargetMode: targetMode,
      toolMode: tool,
      spacePressed: space,
      brushSize: size,
      appearance: appMode,
      zoom: curZoom,
    } = overlayStateRef.current;

    if (!pg || !overlayCanvasRef.current) return;
    const overlay = overlayCanvasRef.current;
    if (overlay.width !== pg.width) overlay.width = pg.width;
    if (overlay.height !== pg.height) overlay.height = pg.height;
    const ctx = overlay.getContext('2d');
    if (!ctx) return;
    ctx.clearRect(0, 0, overlay.width, overlay.height);

    if (reviewing || (showMask && targetMode === 'text_only')) {
      for (const cand of pg.textCandidates) {
        ctx.save();
        if (reviewing) {
          ctx.strokeStyle = cand.selected ? '#9B1C24' : '#94A3B8';
          ctx.fillStyle = cand.selected ? 'rgba(155, 28, 36, 0.14)' : 'rgba(148, 163, 184, 0.12)';
        } else {
          ctx.strokeStyle = 'rgba(22, 163, 74, 0.65)';
          ctx.fillStyle = 'rgba(22, 163, 74, 0.12)';
        }
        ctx.lineWidth = 2;
        ctx.fillRect(cand.bbox.x, cand.bbox.y, cand.bbox.width, cand.bbox.height);
        ctx.strokeRect(cand.bbox.x, cand.bbox.y, cand.bbox.width, cand.bbox.height);
        ctx.restore();
      }
    }

    const cursorPt = cursorDocPosRef.current;
    if (cursorPt && !space && !reviewing) {
      if (tool === 'restore') {
        const radius = size / 2;
        if (originalImageRef.current) {
          ctx.save();
          ctx.beginPath();
          ctx.arc(cursorPt.x, cursorPt.y, radius, 0, Math.PI * 2);
          ctx.clip();
          ctx.drawImage(originalImageRef.current, 0, 0, pg.width, pg.height);
          ctx.restore();
        }
        ctx.save();
        ctx.strokeStyle = '#091E3A';
        ctx.lineWidth = Math.max(2.5, 3 / curZoom);
        ctx.beginPath();
        ctx.arc(cursorPt.x, cursorPt.y, radius, 0, Math.PI * 2);
        ctx.stroke();

        ctx.strokeStyle = '#D4A64A';
        ctx.lineWidth = Math.max(1.25, 1.5 / curZoom);
        ctx.beginPath();
        ctx.arc(cursorPt.x, cursorPt.y, radius, 0, Math.PI * 2);
        ctx.stroke();
        ctx.restore();
      } else if (tool === 'brush') {
        ctx.save();
        ctx.strokeStyle =
          targetMode === 'text_only'
            ? '#15803D'
            : appMode === 'black'
              ? '#FFFFFF'
              : '#9B1C24';
        ctx.lineWidth = Math.max(1.5, 1.5 / curZoom);
        ctx.beginPath();
        ctx.arc(cursorPt.x, cursorPt.y, size / 2, 0, Math.PI * 2);
        ctx.stroke();
        ctx.restore();
      }
    }
  }, []);

  const scheduleOverlayDraw = useCallback(() => {
    if (overlayRafRef.current !== null) return;
    overlayRafRef.current = requestAnimationFrame(() => {
      overlayRafRef.current = null;
      drawOverlayCanvas();
    });
  }, [drawOverlayCanvas]);

  // Cache baseline original image + pixel buffer for instant hover-reveal & click/drag restore
  useEffect(() => {
    if (!currentPage || !currentPage.originalDataUrl) {
      originalImageRef.current = null;
      originalImageDataRef.current = null;
      lastOrigLoadedKeyRef.current = '';
      return;
    }
    const origKey = `${session.id}:${currentPage.index}:${currentPage.originalDataUrl}`;
    if (lastOrigLoadedKeyRef.current === origKey && originalImageDataRef.current) {
      return;
    }

    let cancelled = false;
    const origImg = new Image();
    origImg.onload = () => {
      if (cancelled) return;
      originalImageRef.current = origImg;
      const offCanvas = document.createElement('canvas');
      offCanvas.width = currentPage.width;
      offCanvas.height = currentPage.height;
      const offCtx = offCanvas.getContext('2d', { willReadFrequently: true });
      if (offCtx) {
        offCtx.drawImage(origImg, 0, 0, currentPage.width, currentPage.height);
        originalImageDataRef.current = offCtx.getImageData(
          0,
          0,
          currentPage.width,
          currentPage.height
        );
      }
      lastOrigLoadedKeyRef.current = origKey;
      scheduleOverlayDraw();
    };
    origImg.src = currentPage.originalDataUrl;

    return () => {
      cancelled = true;
    };
  }, [
    session.id,
    currentPage?.index,
    currentPage?.originalDataUrl,
    currentPage?.width,
    currentPage?.height,
    scheduleOverlayDraw,
  ]);

  const updateCursorReadout = useCallback((pt: Point2D | null) => {
    if (!cursorReadoutRef.current) return;
    cursorReadoutRef.current.textContent = pt
      ? `Cursor: ${Math.round(pt.x)}, ${Math.round(pt.y)} px`
      : 'Hold Space or select Pan to move canvas';
  }, []);

  useEffect(() => {
    drawOverlayCanvas();
  }, [
    drawOverlayCanvas,
    currentPage,
    reviewingCandidates,
    showTextMaskOverlay,
    brushTargetMode,
    maskIndexingState,
    toolMode,
    spacePressed,
    brushSize,
    appearance,
    zoom,
  ]);

  useEffect(() => {
    return () => {
      if (overlayRafRef.current !== null) cancelAnimationFrame(overlayRafRef.current);
      if (panRafRef.current !== null) cancelAnimationFrame(panRafRef.current);
    };
  }, []);

  const updateCurrentPage = useCallback(
    (updater: (page: DocumentPage) => DocumentPage) => {
      const nextPages = session.pages.map((p, idx) => (idx === activePageIdx ? updater(p) : p));
      onUpdateSession({
        ...session,
        updatedAt: Date.now(),
        pages: nextPages,
      });
    },
    [session, activePageIdx, onUpdateSession]
  );

  const syncOverlappingNativeElements = (
    page: DocumentPage,
    affectedBox: BoundingBox
  ): {
    updatedPage: DocumentPage;
  } => {
    const newRemovedStrings = [...page.removedStringsForVerification];
    const overlappedIds = new Set<string>();

    for (const cand of page.textCandidates) {
      if (boxesOverlap(affectedBox, cand.bbox)) {
        if (cand.text.trim() && !cand.text.startsWith('[CV ')) {
          newRemovedStrings.push(cand.text.trim());
        }
        if (cand.nativeElementId) {
          overlappedIds.add(cand.nativeElementId);
        }
      }
    }

    const updatedParagraphs = page.nativeParagraphs?.map((para) => {
      if (overlappedIds.has(para.id)) {
        if (para.text.trim()) newRemovedStrings.push(para.text.trim());
        return { ...para, redacted: true };
      }
      return para;
    });

    const updatedTables = page.nativeTables?.map((tbl) => ({
      ...tbl,
      cells: tbl.cells.map((cell) => {
        const key1 = `${tbl.id}:${cell.row}:${cell.col}`;
        const key2 = `${page.index}:${cell.row}:${cell.col}`;
        if (overlappedIds.has(key1) || overlappedIds.has(key2)) {
          if (cell.text.trim()) newRemovedStrings.push(cell.text.trim());
          return { ...cell, redacted: true };
        }
        return cell;
      }),
    }));

    const updatedShapes = page.nativeSlideShapes?.map((sh) => {
      const key = `${page.index}:${sh.id}`;
      if (overlappedIds.has(key)) {
        sh.paragraphs.forEach((p) => {
          if (p.text.trim()) newRemovedStrings.push(p.text.trim());
        });
        return { ...sh, redacted: true };
      }
      return sh;
    });

    return {
      updatedPage: {
        ...page,
        nativeParagraphs: updatedParagraphs,
        nativeTables: updatedTables,
        nativeSlideShapes: updatedShapes,
        removedStringsForVerification: Array.from(new Set(newRemovedStrings)),
      },
    };
  };

  const unsyncRestoredNativeElements = (
    page: DocumentPage,
    restoredBox: BoundingBox
  ): DocumentPage => {
    const restoredStrings = new Set<string>();
    const restoredIds = new Set<string>();

    for (const cand of page.textCandidates) {
      if (boxesOverlap(restoredBox, cand.bbox)) {
        if (cand.text.trim() && !cand.text.startsWith('[CV ')) {
          restoredStrings.add(cand.text.trim());
        }
        if (cand.nativeElementId) {
          restoredIds.add(cand.nativeElementId);
        }
      }
    }

    const updatedParagraphs = page.nativeParagraphs?.map((para) => {
      if (restoredIds.has(para.id)) {
        if (para.text.trim()) restoredStrings.add(para.text.trim());
        return { ...para, redacted: false };
      }
      return para;
    });

    const updatedTables = page.nativeTables?.map((tbl) => ({
      ...tbl,
      cells: tbl.cells.map((cell) => {
        const key1 = `${tbl.id}:${cell.row}:${cell.col}`;
        const key2 = `${page.index}:${cell.row}:${cell.col}`;
        if (restoredIds.has(key1) || restoredIds.has(key2)) {
          if (cell.text.trim()) restoredStrings.add(cell.text.trim());
          return { ...cell, redacted: false };
        }
        return cell;
      }),
    }));

    const updatedShapes = page.nativeSlideShapes?.map((sh) => {
      const key = `${page.index}:${sh.id}`;
      if (restoredIds.has(key)) {
        sh.paragraphs.forEach((p) => {
          if (p.text.trim()) restoredStrings.add(p.text.trim());
        });
        return { ...sh, redacted: false };
      }
      return sh;
    });

    const prunedRegions = page.redactedRegions.filter((reg) => {
      const cx = reg.bbox.x + reg.bbox.width / 2;
      const cy = reg.bbox.y + reg.bbox.height / 2;
      const centerInside =
        cx >= restoredBox.x &&
        cx <= restoredBox.x + restoredBox.width &&
        cy >= restoredBox.y &&
        cy <= restoredBox.y + restoredBox.height;
      return !centerInside;
    });

    return {
      ...page,
      nativeParagraphs: updatedParagraphs,
      nativeTables: updatedTables,
      nativeSlideShapes: updatedShapes,
      redactedRegions: prunedRegions,
      removedStringsForVerification: page.removedStringsForVerification.filter(
        (s) => !restoredStrings.has(s)
      ),
    };
  };

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!currentPage || !canvasRef.current) return;
    const canvas = canvasRef.current;

    if (toolMode === 'pan' || spacePressed || e.button === 1) {
      isPanningRef.current = true;
      panStartRef.current = {
        clientX: e.clientX,
        clientY: e.clientY,
        origX: panOffsetRef.current.x,
        origY: panOffsetRef.current.y,
      };
      e.currentTarget.setPointerCapture(e.pointerId);
      return;
    }

    const rect = canvas.getBoundingClientRect();
    const docPt = clientToDocumentCoords(e.clientX, e.clientY, rect, currentPage.width, currentPage.height);
    cursorDocPosRef.current = docPt;
    updateCursorReadout(docPt);
    scheduleOverlayDraw();

    // If reviewing OCR/Text boxes, clicking toggles selection of the clicked candidate box
    if (reviewingCandidates) {
      const hitIdx = currentPage.textCandidates.findIndex(
        (c) =>
          docPt.x >= c.bbox.x &&
          docPt.x <= c.bbox.x + c.bbox.width &&
          docPt.y >= c.bbox.y &&
          docPt.y <= c.bbox.y + c.bbox.height
      );
      if (hitIdx >= 0) {
        updateCurrentPage((p) => ({
          ...p,
          textCandidates: p.textCandidates.map((c, idx) =>
            idx === hitIdx ? { ...c, selected: !c.selected } : c
          ),
        }));
      }
      return;
    }

    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) return;

    if (toolMode === 'restore') {
      if (!originalImageDataRef.current) {
        setStatusNotice('Original page baseline is still preparing; try again in a moment.');
        return;
      }
      e.currentTarget.setPointerCapture(e.pointerId);
      isDrawingRef.current = true;
      preStrokeDataUrlRef.current = currentPage.currentDataUrl;
      const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
      activeImageDataRef.current = imgData;
      strokePointsRef.current = [docPt];

      const firstBox = restorePixelsFromOriginal(
        imgData.data,
        originalImageDataRef.current.data,
        canvas.width,
        canvas.height,
        [docPt],
        { radius: brushSize / 2 }
      );
      strokeBoundsRef.current = firstBox.width > 0 ? firstBox : null;
      putDirtyRect(ctx, imgData, firstBox, canvas.width, canvas.height);
      return;
    }

    // Begin continuous permanent brush stroke
    e.currentTarget.setPointerCapture(e.pointerId);
    isDrawingRef.current = true;
    preStrokeDataUrlRef.current = currentPage.currentDataUrl;
    const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
    activeImageDataRef.current = imgData;
    strokePointsRef.current = [docPt];

    const firstBox = applyBrushStrokeToPixels(imgData.data, canvas.width, canvas.height, [docPt], {
      radius: brushSize / 2,
      appearance,
      customHex: customColor,
      targetMode: brushTargetMode,
      textMaskBundle: textMaskBundleRef.current,
    });
    strokeBoundsRef.current = firstBox.width > 0 ? firstBox : null;
    putDirtyRect(ctx, imgData, firstBox, canvas.width, canvas.height);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!currentPage || !canvasRef.current) return;

    if (isPanningRef.current) {
      const dx = e.clientX - panStartRef.current.clientX;
      const dy = e.clientY - panStartRef.current.clientY;
      const nextPan = {
        x: panStartRef.current.origX + dx,
        y: panStartRef.current.origY + dy,
      };
      panOffsetRef.current = nextPan;
      if (panRafRef.current === null) {
        panRafRef.current = requestAnimationFrame(() => {
          panRafRef.current = null;
          if (stageTransformRef.current) {
            stageTransformRef.current.style.transform = `translate(${panOffsetRef.current.x}px, ${panOffsetRef.current.y}px) scale(${zoom})`;
          }
        });
      }
      return;
    }

    const canvas = canvasRef.current;
    const rect = canvas.getBoundingClientRect();
    const docPt = clientToDocumentCoords(e.clientX, e.clientY, rect, currentPage.width, currentPage.height);
    cursorDocPosRef.current = docPt;
    updateCursorReadout(docPt);
    scheduleOverlayDraw();

    if (!isDrawingRef.current || !activeImageDataRef.current) return;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) return;

    const prevPt = strokePointsRef.current[strokePointsRef.current.length - 1];
    strokePointsRef.current.push(docPt);

    const segBox =
      toolMode === 'restore' && originalImageDataRef.current
        ? restorePixelsFromOriginal(
            activeImageDataRef.current.data,
            originalImageDataRef.current.data,
            canvas.width,
            canvas.height,
            [prevPt, docPt],
            { radius: brushSize / 2 }
          )
        : applyBrushStrokeToPixels(
            activeImageDataRef.current.data,
            canvas.width,
            canvas.height,
            [prevPt, docPt],
            {
              radius: brushSize / 2,
              appearance,
              customHex: customColor,
              targetMode: brushTargetMode,
              textMaskBundle: textMaskBundleRef.current,
            }
          );

    if (segBox.width > 0) {
      if (strokeBoundsRef.current) {
        const cur = strokeBoundsRef.current;
        const minX = Math.min(cur.x, segBox.x);
        const minY = Math.min(cur.y, segBox.y);
        const maxX = Math.max(cur.x + cur.width, segBox.x + segBox.width);
        const maxY = Math.max(cur.y + cur.height, segBox.y + segBox.height);
        strokeBoundsRef.current = { x: minX, y: minY, width: maxX - minX, height: maxY - minY };
      } else {
        strokeBoundsRef.current = segBox;
      }
      putDirtyRect(ctx, activeImageDataRef.current, segBox, canvas.width, canvas.height);
    }
  };

  const finalizeStroke = () => {
    if (isPanningRef.current) {
      isPanningRef.current = false;
      setPanOffset({ ...panOffsetRef.current });
      return;
    }
    if (!isDrawingRef.current || !canvasRef.current || !currentPage) return;
    isDrawingRef.current = false;

    const bounds = strokeBoundsRef.current;
    const prevUrl = preStrokeDataUrlRef.current;
    const wasRestoreMode = toolMode === 'restore';

    activeImageDataRef.current = null;
    strokePointsRef.current = [];
    strokeBoundsRef.current = null;

    if (!bounds || bounds.width === 0 || bounds.height === 0) {
      return;
    }

    const canvas = canvasRef.current;
    const bakedUrl = canvas.toDataURL('image/png');
    lastBakedCanvasUrlRef.current = bakedUrl;

    if (wasRestoreMode) {
      if (brushTargetMode === 'text_only') {
        const ctx = canvas.getContext('2d', { willReadFrequently: true });
        if (ctx) {
          const updatedImg = ctx.getImageData(0, 0, canvas.width, canvas.height);
          const refreshedCv = detectTextRegionsByCV(
            updatedImg.data,
            canvas.width,
            canvas.height,
            currentPage.index
          );
          textMaskBundleRef.current = buildTextOnlyPixelMask(
            updatedImg.data,
            canvas.width,
            canvas.height,
            refreshedCv
          );
        }
      }

      updateCurrentPage((page) => {
        const restoredPage = unsyncRestoredNativeElements(page, bounds);
        return {
          ...restoredPage,
          currentDataUrl: bakedUrl,
          undoStack: [...restoredPage.undoStack.slice(-24), prevUrl],
          redoStack: [],
        };
      });
      return;
    }

    updateCurrentPage((page) => {
      const { updatedPage } = syncOverlappingNativeElements(page, bounds);
      return {
        ...updatedPage,
        currentDataUrl: bakedUrl,
        undoStack: [...updatedPage.undoStack.slice(-24), prevUrl],
        redoStack: [],
        redactedRegions: [
          ...updatedPage.redactedRegions,
          {
            id: `brush-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            pageIndex: updatedPage.index,
            bbox: bounds,
            method: 'manual_brush',
            appearance,
            timestamp: Date.now(),
          },
        ],
      };
    });
  };

  const handleUndo = () => {
    if (!currentPage || currentPage.undoStack.length === 0) return;
    lastBakedCanvasUrlRef.current = null;
    updateCurrentPage((p) => {
      const prev = p.undoStack[p.undoStack.length - 1];
      return {
        ...p,
        currentDataUrl: prev,
        undoStack: p.undoStack.slice(0, -1),
        redoStack: [...p.redoStack, p.currentDataUrl],
      };
    });
  };

  const handleRedo = () => {
    if (!currentPage || currentPage.redoStack.length === 0) return;
    lastBakedCanvasUrlRef.current = null;
    updateCurrentPage((p) => {
      const next = p.redoStack[p.redoStack.length - 1];
      return {
        ...p,
        currentDataUrl: next,
        redoStack: p.redoStack.slice(0, -1),
        undoStack: [...p.undoStack, p.currentDataUrl],
      };
    });
  };

  const handleResetPage = () => {
    if (!currentPage) return;
    lastBakedCanvasUrlRef.current = null;
    updateCurrentPage((p) => ({
      ...p,
      currentDataUrl: p.originalDataUrl,
      undoStack: [...p.undoStack, p.currentDataUrl],
      redoStack: [],
      redactedRegions: [],
      removedStringsForVerification: [],
      nativeParagraphs: p.nativeParagraphs?.map((para) => ({ ...para, redacted: false })),
      nativeTables: p.nativeTables?.map((tbl) => ({
        ...tbl,
        cells: tbl.cells.map((c) => ({ ...c, redacted: false })),
      })),
      nativeSlideShapes: p.nativeSlideShapes?.map((sh) => ({ ...sh, redacted: false })),
    }));
    setErasePassByPage((prev) => ({ ...prev, [activePageIdx]: 0 }));
    setReviewingCandidates(false);
    setStatusNotice('Current page restored to imported baseline.');
  };

  const handleClearAllEdits = () => {
    lastBakedCanvasUrlRef.current = null;
    onUpdateSession({
      ...session,
      updatedAt: Date.now(),
      pages: session.pages.map((p) => ({
        ...p,
        currentDataUrl: p.originalDataUrl,
        undoStack: [],
        redoStack: [],
        redactedRegions: [],
        removedStringsForVerification: [],
        nativeParagraphs: p.nativeParagraphs?.map((para) => ({ ...para, redacted: false })),
        nativeTables: p.nativeTables?.map((tbl) => ({
          ...tbl,
          cells: tbl.cells.map((c) => ({ ...c, redacted: false })),
        })),
        nativeSlideShapes: p.nativeSlideShapes?.map((sh) => ({ ...sh, redacted: false })),
      })),
    });
    setErasePassByPage({});
    setReviewingCandidates(false);
    setStatusNotice('All pages cleared back to original imported state.');
  };

  const remapIndicesAfterRemoval = (removedSet: Set<number>) => {
    const oldToNew = new Map<number, number>();
    let nextIdx = 0;
    for (let i = 0; i < session.pages.length; i++) {
      if (!removedSet.has(i)) {
        oldToNew.set(i, nextIdx++);
      }
    }

    setSelectedPageIndices((prev) => {
      const next = new Set<number>();
      prev.forEach((oldIdx) => {
        const mapped = oldToNew.get(oldIdx);
        if (mapped !== undefined) next.add(mapped);
      });
      if (next.size === 0 && batchEraseScope === 'selected') {
        setBatchEraseScope('current');
      }
      return next;
    });

    setErasePassByPage((prev) => {
      const next: Record<number, number> = {};
      Object.entries(prev).forEach(([k, val]) => {
        const mapped = oldToNew.get(Number(k));
        if (mapped !== undefined) next[mapped] = val;
      });
      return next;
    });

    const mappedActive = oldToNew.get(activePageIdx);
    if (mappedActive !== undefined) {
      setActivePageIdx(mappedActive);
    } else {
      const remainingCount = nextIdx;
      setActivePageIdx(Math.max(0, Math.min(activePageIdx, remainingCount - 1)));
    }
  };

  const resetCanvasCachesForRemoval = () => {
    lastBakedCanvasUrlRef.current = null;
    lastLoadedKeyRef.current = '';
    lastOrigLoadedKeyRef.current = '';
    textMaskBundleRef.current = null;
    setReviewingCandidates(false);
  };

  const handleRemovePage = (idxToRemove: number, label: string) => {
    resetCanvasCachesForRemoval();
    const updated = removePagesFromSession(session, [idxToRemove]);
    if (!updated) {
      onCloseSession?.();
      return;
    }
    remapIndicesAfterRemoval(new Set([idxToRemove]));
    onUpdateSession(updated);
    setStatusNotice(`Removed "${label}" (${updated.pageCount} page(s)/image(s) remaining).`);
  };

  const handleRemoveSourceFile = (sourceFileId: string, fileName: string, pageIndices: number[]) => {
    resetCanvasCachesForRemoval();
    const updated = removeSourceFileFromSession(session, sourceFileId);
    if (!updated) {
      onCloseSession?.();
      return;
    }
    remapIndicesAfterRemoval(new Set(pageIndices));
    onUpdateSession(updated);
    setStatusNotice(`Removed file "${fileName}" (${updated.pageCount} page(s)/image(s) remaining).`);
  };

  const ensureDetectedText = async (
    passLevel = 1
  ): Promise<{
    candidates: DocumentPage['textCandidates'];
    maskBundle: TextOnlyMaskBundle | null;
    engineLabel: string;
    warnings: string[];
  }> => {
    if (!currentPage || !canvasRef.current) {
      return { candidates: [], maskBundle: null, engineLabel: 'None', warnings: [] };
    }
    const canvas = canvasRef.current;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) return { candidates: [], maskBundle: null, engineLabel: 'None', warnings: [] };

    const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
    const alreadyRanAutoErase = currentPage.redactedRegions.some(
      (r) => r.method === 'full_text_erase'
    );

    if (passLevel === 1 && currentPage.textCandidates.length > 0 && !alreadyRanAutoErase) {
      let candidates = currentPage.textCandidates;
      const cvCands = detectTextRegionsByCV(
        imgData.data,
        canvas.width,
        canvas.height,
        currentPage.index,
        undefined,
        undefined,
        { passLevel: 1 }
      );
      const extras = cvCands.filter(
        (cv) => computeAreaCoverageFraction(cv.bbox, candidates) < 0.7
      );
      if (extras.length > 0) {
        candidates = [...candidates, ...extras];
      }
      const maskBundle = buildTextOnlyPixelMask(
        imgData.data,
        canvas.width,
        canvas.height,
        candidates
      );
      textMaskBundleRef.current = maskBundle;
      return {
        candidates,
        maskBundle,
        engineLabel: currentPage.isScanned
          ? `Pass 1 Offline OCR (${settings.ocrLanguage})`
          : 'Pass 1 Native Document Text + CV',
        warnings: [],
      };
    }

    const result = await runDeduplicatedOcr(
      currentPage.index,
      currentPage.currentDataUrl,
      passLevel
    );
    const maskBundle = buildTextOnlyPixelMask(
      imgData.data,
      canvas.width,
      canvas.height,
      result.candidates
    );
    textMaskBundleRef.current = maskBundle;
    setMaskIndexingState('ready');
    const passTag =
      passLevel === 1
        ? 'Pass 1'
        : passLevel === 2
          ? 'Pass 2 Deep Residual'
          : `Pass ${passLevel} Ultra-Deep Micro`;
    const engineLabel =
      result.engineUsed === 'tesseract_offline'
        ? `${passTag} Offline OCR (${settings.ocrLanguage})`
        : `${passTag} CV Detector`;
    return { candidates: result.candidates, maskBundle, engineLabel, warnings: result.warnings };
  };

  const eraseTextOnPageOffscreen = async (
    page: DocumentPage,
    passLevel = 1
  ): Promise<{
    updatedPage: DocumentPage;
    erasedCount: number;
    engineLabel: string;
    warnings: string[];
  }> => {
    const offCanvas = document.createElement('canvas');
    offCanvas.width = page.width;
    offCanvas.height = page.height;
    const ctx = offCanvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) {
      return { updatedPage: page, erasedCount: 0, engineLabel: 'None', warnings: [] };
    }

    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error(`Unable to decode ${page.label} for text erasure.`));
      el.src = page.currentDataUrl;
    });
    ctx.drawImage(img, 0, 0, page.width, page.height);
    const imgData = ctx.getImageData(0, 0, page.width, page.height);

    const alreadyRanAutoErase = page.redactedRegions.some((r) => r.method === 'full_text_erase');
    let candidates: DocumentPage['textCandidates'] = [];
    let engineLabel = 'Local CV Text Detector';
    let warnings: string[] = [];

    if (passLevel === 1 && page.textCandidates.length > 0 && !alreadyRanAutoErase) {
      const cvCands = detectTextRegionsByCV(
        imgData.data,
        page.width,
        page.height,
        page.index,
        undefined,
        undefined,
        { passLevel: 1 }
      );
      const extras = cvCands.filter(
        (cv) => computeAreaCoverageFraction(cv.bbox, page.textCandidates) < 0.7
      );
      candidates = extras.length > 0 ? [...page.textCandidates, ...extras] : page.textCandidates;
      engineLabel = page.isScanned
        ? `Pass 1 Offline OCR (${settings.ocrLanguage})`
        : 'Pass 1 Native Document Text + CV';
    } else {
      const result = await runDeduplicatedOcr(page.index, page.currentDataUrl, passLevel);
      candidates = result.candidates;
      warnings = result.warnings;
      const passTag =
        passLevel === 1
          ? 'Pass 1'
          : passLevel === 2
            ? 'Pass 2 Deep Residual'
            : `Pass ${passLevel} Ultra-Deep Micro`;
      engineLabel =
        result.engineUsed === 'tesseract_offline'
          ? `${passTag} Offline OCR (${settings.ocrLanguage})`
          : `${passTag} CV Detector`;
    }

    if (candidates.length === 0) {
      return { updatedPage: page, erasedCount: 0, engineLabel, warnings };
    }

    const maskBundle = buildTextOnlyPixelMask(imgData.data, page.width, page.height, candidates);
    const prevUrl = page.currentDataUrl;

    if (appearance === 'white') {
      for (const cand of candidates) {
        const x0 = Math.max(0, Math.floor(cand.bbox.x));
        const y0 = Math.max(0, Math.floor(cand.bbox.y));
        const x1 = Math.min(page.width - 1, Math.ceil(cand.bbox.x + cand.bbox.width));
        const y1 = Math.min(page.height - 1, Math.ceil(cand.bbox.y + cand.bbox.height));
        if (x1 <= x0 || y1 <= y0) continue;

        let bgR = 0;
        let bgG = 0;
        let bgB = 0;
        let cnt = 0;
        const topY = Math.max(0, y0 - 1);
        const botY = Math.min(page.height - 1, y1 + 1);
        const stepX = Math.max(1, Math.floor((x1 - x0) / 8));
        for (let x = x0; x <= x1; x += stepX) {
          for (const sy of [topY, botY]) {
            const i = (sy * page.width + x) * 4;
            bgR += imgData.data[i];
            bgG += imgData.data[i + 1];
            bgB += imgData.data[i + 2];
            cnt++;
          }
        }
        const avgR = cnt > 0 ? Math.round(bgR / cnt) : 255;
        const avgG = cnt > 0 ? Math.round(bgG / cnt) : 255;
        const avgB = cnt > 0 ? Math.round(bgB / cnt) : 255;
        const bgLuma = (avgR * 77 + avgG * 150 + avgB * 29) >> 8;
        const fillR = bgLuma < 155 ? avgR : 255;
        const fillG = bgLuma < 155 ? avgG : 255;
        const fillB = bgLuma < 155 ? avgB : 255;

        for (let y = y0; y <= y1; y++) {
          const rOff = y * page.width;
          for (let x = x0; x <= x1; x++) {
            const pIdx = rOff + x;
            if (maskBundle.inkMask[pIdx] === 1 && maskBundle.borderMask[pIdx] === 0) {
              const idx = pIdx * 4;
              imgData.data[idx] = fillR;
              imgData.data[idx + 1] = fillG;
              imgData.data[idx + 2] = fillB;
              imgData.data[idx + 3] = 255;
            }
          }
        }
      }
    } else {
      for (const cand of candidates) {
        eraseBoundingBoxInPixels(
          imgData.data,
          page.width,
          page.height,
          cand.bbox,
          appearance,
          customColor,
          maskBundle.borderMask
        );
      }
    }

    ctx.putImageData(imgData, 0, 0);
    const bakedUrl = offCanvas.toDataURL('image/png');

    const mergedCandidates =
      passLevel === 1
        ? candidates
        : [
            ...page.textCandidates,
            ...candidates.filter(
              (nc) => computeAreaCoverageFraction(nc.bbox, page.textCandidates) < 0.85
            ),
          ];

    let nextPage: DocumentPage = {
      ...page,
      textCandidates: mergedCandidates,
      currentDataUrl: bakedUrl,
      undoStack: [...page.undoStack.slice(-24), prevUrl],
      redoStack: [],
      redactedRegions: [
        ...page.redactedRegions,
        ...candidates.map((b) => ({
          id: `txt-p${passLevel}-${Date.now()}-${b.id}`,
          pageIndex: page.index,
          bbox: b.bbox,
          method: 'full_text_erase' as const,
          appearance,
          timestamp: Date.now(),
        })),
      ],
    };

    for (const b of candidates) {
      nextPage = syncOverlappingNativeElements(nextPage, b.bbox).updatedPage;
      if (b.text.trim() && !b.text.startsWith('[CV ')) {
        nextPage.removedStringsForVerification = Array.from(
          new Set([...nextPage.removedStringsForVerification, b.text.trim()])
        );
      }
    }

    return {
      updatedPage: nextPage,
      erasedCount: candidates.length,
      engineLabel,
      warnings,
    };
  };

  // Batch-aware Escalating Erase All Text: Pass 1 -> Pass 2 Deep Residual -> Pass 3+ Ultra-Deep Micro
  const runBatchEraseAllText = async (scopeOverride?: 'current' | 'selected' | 'all') => {
    const scope = scopeOverride || batchEraseScope;
    const totalCount = session.pages.length;
    if (totalCount === 0) return;

    let targetIndices: number[] = [];
    if (scope === 'all') {
      targetIndices = session.pages.map((_, idx) => idx);
    } else if (scope === 'selected') {
      targetIndices = Array.from(selectedPageIndices)
        .filter((idx) => idx >= 0 && idx < totalCount)
        .sort((a, b) => a - b);
      if (targetIndices.length === 0) {
        setStatusNotice('Select one or more pages/images in the left list first, or switch scope to All.');
        return;
      }
    } else {
      targetIndices = [activePageIdx];
    }

    // Fast direct path for single current page when canvas is already mounted
    if (targetIndices.length === 1 && targetIndices[0] === activePageIdx && currentPage && canvasRef.current) {
      setStatusNotice(null);
      setIsDetectingText(true);
      const inferredBase =
        erasePassByPage[activePageIdx] ??
        (currentPage.redactedRegions.some((r) => r.method === 'full_text_erase') ? 1 : 0);
      const nextPass = inferredBase + 1;
      try {
        const { candidates, maskBundle, engineLabel, warnings } = await ensureDetectedText(nextPass);
        setErasePassByPage((prev) => ({ ...prev, [activePageIdx]: nextPass }));

        if (candidates.length === 0) {
          setStatusNotice(
            nextPass < 3
              ? `${engineLabel}: No additional text found on this sweep. Click Ultra-Deep Erase (Pass ${nextPass + 1}) to scan even finer fragments, or use Restore Text cursor to reveal any hidden spots.`
              : `${engineLabel}: Maximum detection sweep complete with no remaining text detected on ${currentPage.label}. Use Manual Brush for any subtle marks, or Restore Text cursor to peek and bring text back.`
          );
          return;
        }

        const canvas = canvasRef.current;
        const ctx = canvas.getContext('2d', { willReadFrequently: true });
        if (!ctx) return;

        const prevUrl = currentPage.currentDataUrl;
        const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);

        if (maskBundle && appearance === 'white') {
          for (const cand of candidates) {
            const x0 = Math.max(0, Math.floor(cand.bbox.x));
            const y0 = Math.max(0, Math.floor(cand.bbox.y));
            const x1 = Math.min(canvas.width - 1, Math.ceil(cand.bbox.x + cand.bbox.width));
            const y1 = Math.min(canvas.height - 1, Math.ceil(cand.bbox.y + cand.bbox.height));
            if (x1 <= x0 || y1 <= y0) continue;

            let bgR = 0;
            let bgG = 0;
            let bgB = 0;
            let cnt = 0;
            const topY = Math.max(0, y0 - 1);
            const botY = Math.min(canvas.height - 1, y1 + 1);
            const stepX = Math.max(1, Math.floor((x1 - x0) / 8));
            for (let x = x0; x <= x1; x += stepX) {
              for (const sy of [topY, botY]) {
                const i = (sy * canvas.width + x) * 4;
                bgR += imgData.data[i];
                bgG += imgData.data[i + 1];
                bgB += imgData.data[i + 2];
                cnt++;
              }
            }
            const avgR = cnt > 0 ? Math.round(bgR / cnt) : 255;
            const avgG = cnt > 0 ? Math.round(bgG / cnt) : 255;
            const avgB = cnt > 0 ? Math.round(bgB / cnt) : 255;
            const bgLuma = (avgR * 77 + avgG * 150 + avgB * 29) >> 8;
            const fillR = bgLuma < 155 ? avgR : 255;
            const fillG = bgLuma < 155 ? avgG : 255;
            const fillB = bgLuma < 155 ? avgB : 255;

            for (let y = y0; y <= y1; y++) {
              const rOff = y * canvas.width;
              for (let x = x0; x <= x1; x++) {
                const pIdx = rOff + x;
                if (maskBundle.inkMask[pIdx] === 1 && maskBundle.borderMask[pIdx] === 0) {
                  const idx = pIdx * 4;
                  imgData.data[idx] = fillR;
                  imgData.data[idx + 1] = fillG;
                  imgData.data[idx + 2] = fillB;
                  imgData.data[idx + 3] = 255;
                }
              }
            }
          }
        } else {
          for (const cand of candidates) {
            eraseBoundingBoxInPixels(
              imgData.data,
              canvas.width,
              canvas.height,
              cand.bbox,
              appearance,
              customColor,
              maskBundle?.borderMask
            );
          }
        }

        ctx.putImageData(imgData, 0, 0);
        const bakedUrl = canvas.toDataURL('image/png');
        lastBakedCanvasUrlRef.current = bakedUrl;

        if (brushTargetMode === 'text_only') {
          const postEraseCv = detectTextRegionsByCV(
            imgData.data,
            canvas.width,
            canvas.height,
            currentPage.index
          );
          textMaskBundleRef.current = buildTextOnlyPixelMask(
            imgData.data,
            canvas.width,
            canvas.height,
            postEraseCv
          );
        }

        updateCurrentPage((page) => {
          const mergedCandidates =
            nextPass === 1
              ? candidates
              : [
                  ...page.textCandidates,
                  ...candidates.filter(
                    (nc) => computeAreaCoverageFraction(nc.bbox, page.textCandidates) < 0.85
                  ),
                ];

          let nextPage: DocumentPage = {
            ...page,
            textCandidates: mergedCandidates,
            currentDataUrl: bakedUrl,
            undoStack: [...page.undoStack.slice(-24), prevUrl],
            redoStack: [],
            redactedRegions: [
              ...page.redactedRegions,
              ...candidates.map((b) => ({
                id: `txt-p${nextPass}-${Date.now()}-${b.id}`,
                pageIndex: page.index,
                bbox: b.bbox,
                method: 'full_text_erase' as const,
                appearance,
                timestamp: Date.now(),
              })),
            ],
          };

          for (const b of candidates) {
            nextPage = syncOverlappingNativeElements(nextPage, b.bbox).updatedPage;
            if (b.text.trim() && !b.text.startsWith('[CV ')) {
              nextPage.removedStringsForVerification = Array.from(
                new Set([...nextPage.removedStringsForVerification, b.text.trim()])
              );
            }
          }
          return nextPage;
        });

        setReviewingCandidates(false);
        const warnSuffix = warnings.length > 0 ? ` (${warnings[0]})` : '';
        const nextHint =
          nextPass === 1
            ? 'Click again for Deep Erase Remaining (Pass 2), or use Restore Text cursor to reveal and recover any area.'
            : nextPass === 2
              ? 'Click again for Ultra-Deep Erase (Pass 3) if faint watermarks remain, or use Restore Text cursor to recover text.'
              : 'Use Restore Text cursor to hover over any erased spot and reveal or restore text.';
        setStatusNotice(
          `${engineLabel}: Erased ${candidates.length} text region(s). ${nextHint}${warnSuffix}`
        );
      } catch (err) {
        setStatusNotice(
          `Text detection failed: ${err instanceof Error ? err.message : 'Unknown error'}.`
        );
      } finally {
        setIsDetectingText(false);
      }
      return;
    }

    // Batch multi-page / multi-image escalating offscreen erasure
    setIsDetectingText(true);
    setReviewingCandidates(false);
    try {
      const nextPages = [...session.pages];
      const nextPasses = { ...erasePassByPage };
      let totalErasedBoxes = 0;
      let touchedPages = 0;
      let maxPassRun = 1;
      let lastEngine = 'Local OCR + CV';
      const allWarnings = new Set<string>();

      for (let step = 0; step < targetIndices.length; step++) {
        const pageIdx = targetIndices[step];
        const pg = nextPages[pageIdx];
        if (!pg) continue;

        const basePass =
          nextPasses[pageIdx] ??
          (pg.redactedRegions.some((r) => r.method === 'full_text_erase') ? 1 : 0);
        const pLevel = basePass + 1;
        nextPasses[pageIdx] = pLevel;
        if (pLevel > maxPassRun) maxPassRun = pLevel;

        setStatusNotice(
          `Pass ${pLevel} erasing text (${step + 1}/${targetIndices.length}): ${pg.label}...`
        );
        await new Promise((r) => setTimeout(r, 0));

        const res = await eraseTextOnPageOffscreen(pg, pLevel);
        lastEngine = res.engineLabel;
        res.warnings.forEach((w) => allWarnings.add(w));
        if (res.erasedCount > 0) {
          nextPages[pageIdx] = res.updatedPage;
          totalErasedBoxes += res.erasedCount;
          touchedPages++;
        }
      }

      setErasePassByPage(nextPasses);
      if (targetIndices.includes(activePageIdx)) {
        lastBakedCanvasUrlRef.current = null;
      }

      onUpdateSession({
        ...session,
        updatedAt: Date.now(),
        pages: nextPages,
      });

      const warnSuffix = allWarnings.size > 0 ? ` (${Array.from(allWarnings)[0]})` : '';
      setStatusNotice(
        `${lastEngine}: Erased ${totalErasedBoxes} text region(s) across ${touchedPages} of ${targetIndices.length} targeted page(s)/image(s). Click again for Pass ${maxPassRun + 1} deeper detection or use Restore Text cursor to recover erased areas.${warnSuffix}`
      );
    } catch (err) {
      setStatusNotice(
        `Batch text erasure failed: ${err instanceof Error ? err.message : 'Unknown error'}.`
      );
    } finally {
      setIsDetectingText(false);
    }
  };

  const handleAutoEraseAllText = () => runBatchEraseAllText();

  // 1-Click Auto Remove Everything EXCEPT Text (erases shapes, borders, stamps, images; keeps text!)
  const handleEraseAllExceptText = async () => {
    if (!currentPage || !canvasRef.current) return;
    setStatusNotice(null);
    setIsDetectingText(true);
    try {
      const { candidates, maskBundle, engineLabel } = await ensureDetectedText();
      if (!maskBundle || candidates.length === 0) {
        setStatusNotice(
          `${engineLabel}: No text regions found to preserve. Aborting Erase All Except Text to avoid wiping the entire page.`
        );
        return;
      }

      const canvas = canvasRef.current;
      const ctx = canvas.getContext('2d');
      if (!ctx) return;

      const prevUrl = currentPage.currentDataUrl;
      const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);

      eraseAllExceptTextInPixels(
        imgData.data,
        canvas.width,
        canvas.height,
        maskBundle,
        appearance,
        customColor
      );

      ctx.putImageData(imgData, 0, 0);
      const bakedUrl = canvas.toDataURL('image/png');
      lastBakedCanvasUrlRef.current = bakedUrl;

      updateCurrentPage((page) => ({
        ...page,
        textCandidates: candidates,
        currentDataUrl: bakedUrl,
        undoStack: [...page.undoStack.slice(-24), prevUrl],
        redoStack: [],
      }));

      setReviewingCandidates(false);
      setStatusNotice(
        `${engineLabel}: Kept ${candidates.length} text region(s) intact and erased all surrounding shapes, borders, stamps, and images.`
      );
    } catch (err) {
      setStatusNotice(
        `Failed to isolate text: ${err instanceof Error ? err.message : 'Unknown error'}.`
      );
    } finally {
      setIsDetectingText(false);
    }
  };

  // Optional box-by-box review overlay before erasing
  const handleStartReviewBoxes = async () => {
    if (!currentPage) return;
    setStatusNotice(null);
    setIsDetectingText(true);
    try {
      const { candidates, engineLabel, warnings } = await ensureDetectedText();
      const selectedAll = candidates.map((c) => ({ ...c, selected: true }));
      updateCurrentPage((p) => ({ ...p, textCandidates: selectedAll }));
      setReviewingCandidates(true);
      const warnSuffix = warnings.length > 0 ? ` ${warnings[0]}` : '';
      setStatusNotice(
        `${engineLabel} detected ${selectedAll.length} text region(s). Click boxes to keep/exclude, then click Apply Permanent Erase.${warnSuffix}`
      );
    } catch (err) {
      setStatusNotice(
        `Text detection encountered an error: ${err instanceof Error ? err.message : 'Unknown error'}.`
      );
    } finally {
      setIsDetectingText(false);
    }
  };

  const handleApplyTextErase = () => {
    if (!currentPage || !canvasRef.current) return;
    const selectedBoxes = currentPage.textCandidates.filter((c) => c.selected);
    if (selectedBoxes.length === 0) {
      setReviewingCandidates(false);
      return;
    }

    const canvas = canvasRef.current;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    const prevUrl = currentPage.currentDataUrl;
    const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);

    for (const cand of selectedBoxes) {
      eraseBoundingBoxInPixels(
        imgData.data,
        canvas.width,
        canvas.height,
        cand.bbox,
        appearance,
        customColor,
        textMaskBundleRef.current?.borderMask
      );
    }
    ctx.putImageData(imgData, 0, 0);
    const bakedUrl = canvas.toDataURL('image/png');
    lastBakedCanvasUrlRef.current = bakedUrl;
    if (brushTargetMode === 'text_only') {
      const postCv = detectTextRegionsByCV(imgData.data, canvas.width, canvas.height, currentPage.index);
      textMaskBundleRef.current = buildTextOnlyPixelMask(imgData.data, canvas.width, canvas.height, postCv);
    }

    updateCurrentPage((page) => {
      let nextPage: DocumentPage = {
        ...page,
        currentDataUrl: bakedUrl,
        undoStack: [...page.undoStack.slice(-24), prevUrl],
        redoStack: [],
        redactedRegions: [
          ...page.redactedRegions,
          ...selectedBoxes.map((b) => ({
            id: `txt-${Date.now()}-${b.id}`,
            pageIndex: page.index,
            bbox: b.bbox,
            method: 'full_text_erase' as const,
            appearance,
            timestamp: Date.now(),
          })),
        ],
      };

      for (const b of selectedBoxes) {
        nextPage = syncOverlappingNativeElements(nextPage, b.bbox).updatedPage;
        if (b.text.trim() && !b.text.startsWith('[CV ')) {
          nextPage.removedStringsForVerification = Array.from(
            new Set([...nextPage.removedStringsForVerification, b.text.trim()])
          );
        }
      }

      return nextPage;
    });

    setReviewingCandidates(false);
    setStatusNotice(
      `Permanently erased ${selectedBoxes.length} selected text region(s) while preserving surrounding borders and graphics.`
    );
  };

  const toggleNativeParagraph = (paraId: string) => {
    if (!currentPage) return;
    const cand = currentPage.textCandidates.find((c) => c.nativeElementId === paraId);
    const targetPara = currentPage.nativeParagraphs?.find((p) => p.id === paraId);
    if (!targetPara) return;

    const nextRedacted = !targetPara.redacted;
    if (nextRedacted && cand && canvasRef.current) {
      const ctx = canvasRef.current.getContext('2d');
      if (ctx) {
        const prevUrl = currentPage.currentDataUrl;
        const imgData = ctx.getImageData(0, 0, canvasRef.current.width, canvasRef.current.height);
        // Erase all candidate boxes belonging to this paragraph
        for (const c of currentPage.textCandidates.filter((x) => x.nativeElementId === paraId)) {
          eraseBoundingBoxInPixels(imgData.data, canvasRef.current.width, canvasRef.current.height, c.bbox, appearance, customColor);
        }
        ctx.putImageData(imgData, 0, 0);
        const baked = canvasRef.current.toDataURL('image/png');
        lastBakedCanvasUrlRef.current = baked;
        updateCurrentPage((p) => ({
          ...p,
          currentDataUrl: baked,
          undoStack: [...p.undoStack.slice(-24), prevUrl],
          nativeParagraphs: p.nativeParagraphs?.map((x) => (x.id === paraId ? { ...x, redacted: true } : x)),
          removedStringsForVerification: targetPara.text.trim()
            ? Array.from(new Set([...p.removedStringsForVerification, targetPara.text.trim()]))
            : p.removedStringsForVerification,
        }));
        return;
      }
    }

    updateCurrentPage((p) => ({
      ...p,
      nativeParagraphs: p.nativeParagraphs?.map((x) =>
        x.id === paraId ? { ...x, redacted: nextRedacted } : x
      ),
    }));
  };

  const toggleNativeCell = (tableId: string, row: number, col: number) => {
    if (!currentPage) return;
    const nativeId1 = `${tableId}:${row}:${col}`;
    const nativeId2 = `${currentPage.index}:${row}:${col}`;
    const cand = currentPage.textCandidates.find(
      (c) => c.nativeElementId === nativeId1 || c.nativeElementId === nativeId2
    );
    const tbl = currentPage.nativeTables?.find((t) => t.id === tableId);
    const cell = tbl?.cells.find((c) => c.row === row && c.col === col);
    if (!cell) return;

    const nextRedacted = !cell.redacted;
    if (nextRedacted && cand && canvasRef.current) {
      const ctx = canvasRef.current.getContext('2d');
      if (ctx) {
        const prevUrl = currentPage.currentDataUrl;
        const imgData = ctx.getImageData(0, 0, canvasRef.current.width, canvasRef.current.height);
        eraseBoundingBoxInPixels(imgData.data, canvasRef.current.width, canvasRef.current.height, cand.bbox, appearance, customColor);
        ctx.putImageData(imgData, 0, 0);
        const baked = canvasRef.current.toDataURL('image/png');
        lastBakedCanvasUrlRef.current = baked;
        updateCurrentPage((p) => ({
          ...p,
          currentDataUrl: baked,
          undoStack: [...p.undoStack.slice(-24), prevUrl],
          nativeTables: p.nativeTables?.map((t) =>
            t.id === tableId
              ? {
                  ...t,
                  cells: t.cells.map((c) =>
                    c.row === row && c.col === col ? { ...c, redacted: true } : c
                  ),
                }
              : t
          ),
          removedStringsForVerification: cell.text.trim()
            ? Array.from(new Set([...p.removedStringsForVerification, cell.text.trim()]))
            : p.removedStringsForVerification,
        }));
        return;
      }
    }

    updateCurrentPage((p) => ({
      ...p,
      nativeTables: p.nativeTables?.map((t) =>
        t.id === tableId
          ? {
              ...t,
              cells: t.cells.map((c) =>
                c.row === row && c.col === col ? { ...c, redacted: nextRedacted } : c
              ),
            }
          : t
      ),
    }));
  };

  const toggleNativeShape = (shapeId: string) => {
    if (!currentPage) return;
    const sh = currentPage.nativeSlideShapes?.find((s) => s.id === shapeId);
    if (!sh) return;
    const nextRedacted = !sh.redacted;
    const cand = currentPage.textCandidates.find(
      (c) => c.nativeElementId === `${currentPage.index}:${shapeId}`
    );

    if (nextRedacted && cand && canvasRef.current) {
      const ctx = canvasRef.current.getContext('2d');
      if (ctx) {
        const prevUrl = currentPage.currentDataUrl;
        const imgData = ctx.getImageData(0, 0, canvasRef.current.width, canvasRef.current.height);
        eraseBoundingBoxInPixels(imgData.data, canvasRef.current.width, canvasRef.current.height, cand.bbox, appearance, customColor);
        ctx.putImageData(imgData, 0, 0);
        const baked = canvasRef.current.toDataURL('image/png');
        lastBakedCanvasUrlRef.current = baked;
        const removed = sh.paragraphs.map((p) => p.text.trim()).filter(Boolean);
        updateCurrentPage((p) => ({
          ...p,
          currentDataUrl: baked,
          undoStack: [...p.undoStack.slice(-24), prevUrl],
          nativeSlideShapes: p.nativeSlideShapes?.map((s) =>
            s.id === shapeId ? { ...s, redacted: true } : s
          ),
          removedStringsForVerification: Array.from(
            new Set([...p.removedStringsForVerification, ...removed])
          ),
        }));
        return;
      }
    }

    updateCurrentPage((p) => ({
      ...p,
      nativeSlideShapes: p.nativeSlideShapes?.map((s) =>
        s.id === shapeId ? { ...s, redacted: nextRedacted } : s
      ),
    }));
  };

  if (!currentPage) return null;

  const activePassCompleted =
    erasePassByPage[activePageIdx] ??
    (currentPage.redactedRegions.some((r) => r.method === 'full_text_erase') ? 1 : 0);
  const nextActivePass = activePassCompleted + 1;
  const activeEraseButtonLabel = isDetectingText
    ? 'Detecting & Erasing...'
    : session.pages.length > 1 && batchEraseScope === 'all'
      ? activePassCompleted >= 1
        ? `Deep Erase All (${session.pages.length} · Pass ${nextActivePass})`
        : `Erase All Text (${session.pages.length})`
      : session.pages.length > 1 && batchEraseScope === 'selected'
        ? activePassCompleted >= 1
          ? `Deep Erase Selected (${selectedPageIndices.size} · Pass ${nextActivePass})`
          : `Erase Text (${selectedPageIndices.size} Selected)`
        : activePassCompleted === 0
          ? 'Erase All Text'
          : activePassCompleted === 1
            ? 'Deep Erase Remaining (Pass 2)'
            : `Ultra-Deep Erase (Pass ${nextActivePass})`;

  return (
    <div className="flex flex-col h-[calc(100vh-4.25rem)] bg-slate-100">
      {/* Primary Editing Toolbar */}
      <div className="bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center justify-between gap-3 shrink-0">
        <div className="flex flex-wrap items-center gap-2">
          {/* Mode Category Switcher: Text Only vs Anything Erase */}
          <div
            className="flex items-center p-0.5 bg-slate-100 rounded-md border border-slate-200"
            title="Text Only protects shapes, borders, and images. Anything Erase enables erasing any pixel or erasing everything except text."
          >
            <button
              type="button"
              onClick={() => {
                setBrushTargetMode('text_only');
                setToolMode('brush');
                setReviewingCandidates(false);
                setStatusNotice(
                  'Manual Brush (Text Only) active — click or drag over any remaining text to erase it while keeping shapes, logos & borders safe.'
                );
              }}
              className={`px-2.5 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                brushTargetMode === 'text_only'
                  ? 'bg-emerald-700 text-white shadow-sm'
                  : 'text-slate-700 hover:text-slate-900'
              }`}
            >
              Text Only
            </button>
            <button
              type="button"
              onClick={() => {
                setBrushTargetMode('erase_anything');
                setToolMode('brush');
                setReviewingCandidates(false);
                setStatusNotice(
                  'Manual Brush (Anything) active — click or drag anywhere on the page to erase all pixels under the brush.'
                );
              }}
              className={`px-2.5 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                brushTargetMode === 'erase_anything'
                  ? 'bg-[#091E3A] text-white shadow-sm'
                  : 'text-slate-700 hover:text-slate-900'
              }`}
            >
              Anything Erase
            </button>
          </div>

          {/* Tool Selector: Manual Brush vs Restore Text vs Pan */}
          <div className="flex items-center p-0.5 bg-slate-100 rounded-md">
            <button
              type="button"
              onClick={() => {
                setToolMode('brush');
                setReviewingCandidates(false);
                setStatusNotice(
                  brushTargetMode === 'text_only'
                    ? 'Manual Brush (Text Only) ready — click or drag directly on any remaining text.'
                    : 'Manual Brush (Anything) ready — click or drag anywhere to erase.'
                );
              }}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                toolMode === 'brush'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Eraser className="w-3.5 h-3.5" aria-hidden="true" />
              {brushTargetMode === 'text_only' ? 'Manual Brush (Text Only)' : 'Manual Brush (Anything)'}
            </button>
            <button
              type="button"
              onClick={() => {
                setToolMode('restore');
                setReviewingCandidates(false);
                setStatusNotice(
                  'Restore Text Cursor active — hover over any erased text spot to peek at it live; click or drag to restore it cleanly.'
                );
              }}
              title="Move cursor over erased spots to peek at erased text live; click or drag to restore"
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                toolMode === 'restore'
                  ? 'bg-[#091E3A] text-amber-200 shadow-sm'
                  : 'text-slate-700 hover:text-slate-900'
              }`}
            >
              <Eye className="w-3.5 h-3.5" aria-hidden="true" />
              Restore Text
            </button>
            <button
              type="button"
              onClick={() => {
                setToolMode('pan');
                setReviewingCandidates(false);
              }}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                toolMode === 'pan'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Hand className="w-3.5 h-3.5" aria-hidden="true" />
              Pan
            </button>
          </div>

          {/* 1-Click Escalating Auto Erase Actions + Multi-Page Scope */}
          <div className="flex items-center gap-1.5 pl-2 border-l border-slate-200">
            {session.pages.length > 1 && (
              <div
                className="flex items-center p-0.5 bg-slate-100 rounded-md border border-slate-200"
                title="Choose whether Erase All Text applies to the current page, checked pages/images, or every page/image at once"
              >
                <button
                  type="button"
                  onClick={() => setBatchEraseScope('current')}
                  className={`px-2 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap ${
                    batchEraseScope === 'current'
                      ? 'bg-white text-[#091E3A] shadow-sm font-semibold'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  This Page
                </button>
                <button
                  type="button"
                  onClick={() => setBatchEraseScope('selected')}
                  className={`px-2 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap ${
                    batchEraseScope === 'selected'
                      ? 'bg-white text-[#091E3A] shadow-sm font-semibold'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Selected ({selectedPageIndices.size})
                </button>
                <button
                  type="button"
                  onClick={() => setBatchEraseScope('all')}
                  className={`px-2 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap ${
                    batchEraseScope === 'all'
                      ? 'bg-white text-[#091E3A] shadow-sm font-semibold'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  All ({session.pages.length})
                </button>
              </div>
            )}

            <button
              type="button"
              disabled={isDetectingText}
              onClick={handleAutoEraseAllText}
              title={
                activePassCompleted >= 1
                  ? 'Run a stronger deeper detection pass on any remaining faint, angled, or watermarked text'
                  : 'Detect and erase all visible text while preserving tables, borders, and seals'
              }
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap disabled:opacity-50 border ${
                activePassCompleted >= 1
                  ? 'text-[#091E3A] bg-amber-200 hover:bg-amber-300 border-amber-400'
                  : 'text-slate-900 bg-amber-100 hover:bg-amber-200 border-amber-300'
              }`}
            >
              <ScanText className="w-3.5 h-3.5" aria-hidden="true" />
              {activeEraseButtonLabel}
            </button>

            {brushTargetMode === 'erase_anything' && (
              <button
                type="button"
                disabled={isDetectingText}
                onClick={handleEraseAllExceptText}
                title="Preserve all detected text and erase shapes, borders, stamps, and images"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-slate-800 hover:bg-slate-900 rounded-md transition-colors whitespace-nowrap disabled:opacity-50"
              >
                Erase All Except Text
              </button>
            )}

            <button
              type="button"
              disabled={isDetectingText}
              onClick={handleStartReviewBoxes}
              className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap disabled:opacity-50"
            >
              Review Boxes
            </button>

            {brushTargetMode === 'text_only' && (
              <button
                type="button"
                onClick={() => setShowTextMaskOverlay((v) => !v)}
                className={`px-2.5 py-1.5 text-xs font-medium rounded border transition-colors whitespace-nowrap ${
                  showTextMaskOverlay
                    ? 'border-emerald-700 bg-emerald-50 text-emerald-900'
                    : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                }`}
              >
                {showTextMaskOverlay ? 'Hide Mask' : 'Show Mask'}
              </button>
            )}
          </div>

          {/* Brush Size */}
          <div className="flex items-center gap-2 px-2.5 py-1 border-l border-slate-200">
            <label htmlFor="brush-size-slider" className="text-xs text-slate-600 whitespace-nowrap">
              Size
            </label>
            <input
              id="brush-size-slider"
              type="range"
              min={4}
              max={120}
              value={brushSize}
              onChange={(e) => setBrushSize(Number(e.target.value))}
              className="w-24 accent-[#091E3A]"
            />
            <span className="text-xs font-mono tabular-nums text-slate-700 w-10 text-right">
              {brushSize}px
            </span>
          </div>

          {/* Erase Appearance */}
          <div className="flex items-center gap-1.5 px-2.5 py-1 border-l border-slate-200">
            <span className="text-xs text-slate-600 whitespace-nowrap mr-1">Fill:</span>
            {(
              [
                { id: 'white', label: 'White' },
                { id: 'black', label: 'Black' },
                { id: 'custom', label: 'Custom' },
                { id: 'reconstruct', label: 'Bg Approx' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setAppearance(opt.id)}
                className={`px-2 py-1 text-xs rounded border transition-colors whitespace-nowrap ${
                  appearance === opt.id
                    ? 'border-[#091E3A] bg-[#091E3A]/10 text-[#091E3A] font-medium'
                    : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                }`}
              >
                {opt.label}
              </button>
            ))}
            {appearance === 'custom' && (
              <input
                type="color"
                aria-label="Custom erase fill color"
                value={customColor}
                onChange={(e) => setCustomColor(e.target.value)}
                className="w-6 h-6 rounded border border-slate-300 cursor-pointer"
              />
            )}
          </div>
        </div>

        {/* History & Export Actions */}
        <div className="flex items-center gap-2">
          <button
            type="button"
            disabled={currentPage.undoStack.length === 0}
            onClick={handleUndo}
            title="Undo"
            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 disabled:opacity-40 rounded-md whitespace-nowrap"
          >
            <Undo2 className="w-3.5 h-3.5" aria-hidden="true" />
            Undo
          </button>
          <button
            type="button"
            disabled={currentPage.redoStack.length === 0}
            onClick={handleRedo}
            title="Redo"
            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 disabled:opacity-40 rounded-md whitespace-nowrap"
          >
            <Redo2 className="w-3.5 h-3.5" aria-hidden="true" />
            Redo
          </button>
          <button
            type="button"
            onClick={handleResetPage}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            Reset Page
          </button>
          <button
            type="button"
            onClick={handleClearAllEdits}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <Trash className="w-3.5 h-3.5" aria-hidden="true" />
            Clear All
          </button>
          <button
            type="button"
            onClick={async () => {
              await onSaveLocal();
              setSaveFeedback('Saved locally');
              setTimeout(() => setSaveFeedback(null), 2500);
            }}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <Save className="w-3.5 h-3.5" aria-hidden="true" />
            {saveFeedback || 'Save Local'}
          </button>
          <button
            type="button"
            onClick={onProceedToExport}
            className="px-4 py-1.5 text-xs font-semibold text-white bg-[#9B1C24] hover:bg-[#7F151C] rounded-md transition-colors whitespace-nowrap"
          >
            Verify &amp; Export (AI Ready)
          </button>
        </div>
      </div>

      {/* Contextual Notices: Background Approximation Warning or OCR Review Bar */}
      {appearance === 'reconstruct' && !reviewingCandidates && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-1.5 text-xs text-amber-900 flex items-center gap-2 shrink-0">
          <AlertTriangle className="w-3.5 h-3.5 text-amber-700 shrink-0" aria-hidden="true" />
          <span>
            Background Approximation samples surrounding pixels for visual neatness only. For strict confidential redaction, prefer opaque White, Black, or Custom solid fill.
          </span>
        </div>
      )}

      {reviewingCandidates && (
        <div className="bg-[#091E3A]/5 border-b border-[#091E3A]/20 px-4 py-2 flex flex-wrap items-center justify-between gap-3 shrink-0">
          <div className="text-xs text-[#091E3A]">
            <strong>Text Detection Review:</strong>{' '}
            <span className="tabular-nums">
              {currentPage.textCandidates.filter((c) => c.selected).length} of{' '}
              {currentPage.textCandidates.length}
            </span>{' '}
            detected regions selected for permanent removal. Click any highlighted region on the page to keep logos, stamps, or signatures untouched.
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() =>
                updateCurrentPage((p) => ({
                  ...p,
                  textCandidates: p.textCandidates.map((c) => ({ ...c, selected: true })),
                }))
              }
              className="px-2.5 py-1 text-xs font-medium text-[#091E3A] bg-white border border-slate-300 rounded hover:bg-slate-50 whitespace-nowrap"
            >
              Select All
            </button>
            <button
              type="button"
              onClick={() =>
                updateCurrentPage((p) => ({
                  ...p,
                  textCandidates: p.textCandidates.map((c) => ({ ...c, selected: false })),
                }))
              }
              className="px-2.5 py-1 text-xs font-medium text-[#091E3A] bg-white border border-slate-300 rounded hover:bg-slate-50 whitespace-nowrap"
            >
              Deselect All
            </button>
            <button
              type="button"
              onClick={() => setReviewingCandidates(false)}
              className="px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 whitespace-nowrap"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={handleApplyTextErase}
              className="inline-flex items-center gap-1 px-3 py-1 text-xs font-semibold text-white bg-[#9B1C24] hover:bg-[#7F151C] rounded whitespace-nowrap"
            >
              <Check className="w-3.5 h-3.5" aria-hidden="true" />
              Apply Permanent Erase
            </button>
          </div>
        </div>
      )}

      {statusNotice && !reviewingCandidates && (
        <div className="bg-slate-50 border-b border-slate-200 px-4 py-1.5 text-xs text-slate-700 flex items-center justify-between gap-4 shrink-0">
          <span>{statusNotice}</span>
          <div className="flex items-center gap-3 shrink-0">
            {currentPage.redactedRegions.length > 0 && toolMode !== 'restore' && (
              <button
                type="button"
                onClick={() => {
                  setToolMode('restore');
                  setStatusNotice(
                    'Restore Text Cursor active — hover over any erased text spot to peek at it live; click or drag to restore it cleanly.'
                  );
                }}
                className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold text-[#091E3A] bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded whitespace-nowrap"
              >
                <Eye className="w-3 h-3" aria-hidden="true" />
                Restore Cursor
              </button>
            )}
            <button
              type="button"
              onClick={() => setStatusNotice(null)}
              className="text-slate-500 hover:text-slate-900 shrink-0"
            >
              Dismiss
            </button>
          </div>
        </div>
      )}

      {/* Main Split Workspace: Left Navigator/Structure Rail + Center Interactive Canvas */}
      <div className="flex flex-1 min-h-0">
        {/* Left Rail */}
        <aside className="w-72 bg-white border-r border-slate-200 flex flex-col min-h-0 shrink-0">
          <div className="p-3.5 border-b border-slate-200 space-y-1">
            <div className="text-xs font-semibold text-slate-900 truncate" title={session.fileName}>
              {session.fileName}
            </div>
            <div className="text-xs text-slate-500 tabular-nums">
              {session.format.toUpperCase()} · {session.pageCount} page(s) ·{' '}
              {currentPage.width}×{currentPage.height}px
            </div>
          </div>

          <div className="flex-1 overflow-y-auto divide-y divide-slate-200">
            {/* Loaded Source Files (Delete any added file cleanly) */}
            {(() => {
              const sourceFiles = summarizeSessionSourceFiles(session);
              return (
                <div className="p-3.5 space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-700">
                      <FileText className="w-3.5 h-3.5" aria-hidden="true" />
                      Added Files ({sourceFiles.length})
                    </div>
                  </div>
                  <div className="space-y-1.5">
                    {sourceFiles.map((sf) => (
                      <div
                        key={sf.sourceFileId}
                        className="flex items-center justify-between gap-2 px-2 py-1.5 rounded border border-slate-200 bg-slate-50 text-xs"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="truncate font-medium text-slate-800" title={sf.sourceFileName}>
                            {sf.sourceFileName}
                          </div>
                          <div className="text-[10px] text-slate-500 uppercase tabular-nums">
                            {sf.sourceFormat} · {sf.pageIndices.length} {sf.sourceCategory === 'image' ? 'img' : 'p'}
                          </div>
                        </div>
                        <button
                          type="button"
                          onClick={() =>
                            handleRemoveSourceFile(sf.sourceFileId, sf.sourceFileName, sf.pageIndices)
                          }
                          title={`Remove ${sf.sourceFileName}`}
                          aria-label={`Remove file ${sf.sourceFileName}`}
                          className="p-1 rounded text-slate-500 hover:text-red-700 hover:bg-red-50 transition-colors shrink-0"
                        >
                          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              );
            })()}

            {/* Page / Image Batch Navigator */}
            <div className="p-3.5 space-y-2.5">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-700">
                  <Layers className="w-3.5 h-3.5" aria-hidden="true" />
                  Pages / Images ({session.pages.length})
                </div>
                {onAppendFiles && (
                  <>
                    <input
                      ref={appendInputRef}
                      type="file"
                      multiple
                      className="hidden"
                      accept=".jpg,.jpeg,.png,.tif,.tiff,.bmp,.webp,.pdf,.docx,.xlsx,.pptx"
                      onChange={(e) => {
                        if (e.target.files && e.target.files.length > 0) {
                          onAppendFiles(e.target.files);
                          e.target.value = '';
                        }
                      }}
                    />
                    <button
                      type="button"
                      onClick={() => appendInputRef.current?.click()}
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#091E3A] bg-slate-100 hover:bg-slate-200 rounded border border-slate-300 whitespace-nowrap"
                      title="Add more photos or documents to this session"
                    >
                      <Plus className="w-3 h-3" aria-hidden="true" />
                      Add More
                    </button>
                  </>
                )}
              </div>

              {session.pages.length > 1 && (
                <div className="flex flex-wrap items-center justify-between gap-1.5 text-[11px] bg-slate-50 border border-slate-200 rounded p-1.5">
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedPageIndices(new Set(session.pages.map((_, i) => i)));
                        setBatchEraseScope('selected');
                      }}
                      className="px-1.5 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 font-medium"
                    >
                      Select All
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedPageIndices(new Set());
                        if (batchEraseScope === 'selected') setBatchEraseScope('current');
                      }}
                      className="px-1.5 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 font-medium"
                    >
                      Clear
                    </button>
                  </div>
                  <button
                    type="button"
                    disabled={isDetectingText}
                    onClick={() =>
                      runBatchEraseAllText(selectedPageIndices.size > 0 ? 'selected' : 'all')
                    }
                    className="px-2 py-0.5 rounded bg-amber-100 hover:bg-amber-200 border border-amber-300 text-slate-900 font-semibold whitespace-nowrap disabled:opacity-50"
                  >
                    {selectedPageIndices.size > 0
                      ? `Erase Selected (${selectedPageIndices.size})`
                      : `Erase All (${session.pages.length})`}
                  </button>
                </div>
              )}

              <div className="space-y-1.5">
                {session.pages.map((p, idx) => {
                  const isChecked = selectedPageIndices.has(idx);
                  return (
                    <div
                      key={p.index}
                      className={`w-full px-2 py-2 rounded-md border text-xs transition-colors flex items-center gap-1.5 ${
                        idx === activePageIdx
                          ? 'border-[#091E3A] bg-[#091E3A]/10 text-[#091E3A] font-semibold'
                          : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {session.pages.length > 1 && (
                        <input
                          type="checkbox"
                          checked={isChecked}
                          aria-label={`Select ${p.label} for batch erase`}
                          onChange={(e) => {
                            const checked = e.target.checked;
                            setSelectedPageIndices((prev) => {
                              const next = new Set(prev);
                              if (checked) next.add(idx);
                              else next.delete(idx);
                              if (next.size > 0) setBatchEraseScope('selected');
                              else if (batchEraseScope === 'selected') setBatchEraseScope('current');
                              return next;
                            });
                          }}
                          className="accent-[#091E3A] h-3.5 w-3.5 shrink-0 cursor-pointer"
                        />
                      )}
                      <button
                        type="button"
                        onClick={() => setActivePageIdx(idx)}
                        className="flex-1 min-w-0 text-left flex items-center justify-between gap-2"
                      >
                        <span className="truncate">{p.label}</span>
                        <span className="font-mono tabular-nums text-[11px] text-slate-500 shrink-0">
                          {p.redactedRegions.length > 0 ? `${p.redactedRegions.length} edits` : 'Clean'}
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleRemovePage(idx, p.label)}
                        title={`Remove ${p.label}`}
                        aria-label={`Remove ${p.label}`}
                        className="p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-50 transition-colors shrink-0"
                      >
                        <X className="w-3.5 h-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Hidden Privacy Findings */}
            <div className="p-3.5 space-y-2.5">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-700">
                  <ShieldAlert className="w-3.5 h-3.5 text-amber-700" aria-hidden="true" />
                  Hidden Content Audit
                </div>
              </div>
              <label className="flex items-center justify-between gap-2 text-xs text-slate-700 cursor-pointer bg-slate-50 p-2 rounded border border-slate-200">
                <span>Purge hidden data on export</span>
                <input
                  type="checkbox"
                  checked={session.purgeHiddenContentOnExport}
                  onChange={(e) =>
                    onUpdateSession({
                      ...session,
                      purgeHiddenContentOnExport: e.target.checked,
                    })
                  }
                  className="accent-[#091E3A] h-3.5 w-3.5"
                />
              </label>
              {session.hiddenFindings.length === 0 ? (
                <p className="text-xs text-slate-500">No hidden Office/PDF artifacts flagged.</p>
              ) : (
                <ul className="space-y-2 text-xs">
                  {session.hiddenFindings.map((f) => (
                    <li key={f.id} className="p-2 rounded bg-slate-50 border border-slate-200 space-y-0.5">
                      <div className="font-medium text-slate-900">{f.location}</div>
                      <div className="text-slate-600 leading-snug">{f.description}</div>
                    </li>
                  ))}
                </ul>
              )}
            </div>

            {/* Native Office Element Controls (when DOCX/XLSX/PPTX) */}
            {(currentPage.nativeParagraphs?.length ||
              currentPage.nativeTables?.length ||
              currentPage.nativeSlideShapes?.length) && (
              <div className="p-3.5 space-y-2.5">
                <div className="text-xs font-semibold text-slate-700">
                  Native Elements (Click to Redact)
                </div>

                {currentPage.nativeParagraphs?.map((para) =>
                  para.text.trim() ? (
                    <button
                      key={para.id}
                      type="button"
                      onClick={() => toggleNativeParagraph(para.id)}
                      className={`w-full text-left p-2 rounded border text-xs transition-colors ${
                        para.redacted
                          ? 'border-red-300 bg-red-50 text-red-900 line-through'
                          : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {para.text.slice(0, 72)}
                    </button>
                  ) : null
                )}

                {currentPage.nativeTables?.map((tbl) => (
                  <div key={tbl.id} className="space-y-1">
                    <div className="text-[11px] font-medium text-slate-500">
                      Table ({tbl.rows}×{tbl.cols})
                    </div>
                    {tbl.cells
                      .filter((c) => c.text.trim() || c.formula)
                      .map((cell) => (
                        <button
                          key={`${cell.row}:${cell.col}`}
                          type="button"
                          onClick={() => toggleNativeCell(tbl.id, cell.row, cell.col)}
                          className={`w-full text-left px-2 py-1.5 rounded border text-xs transition-colors ${
                            cell.redacted
                              ? 'border-red-300 bg-red-50 text-red-900 line-through'
                              : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                          }`}
                        >
                          <span className="font-mono text-[11px] text-slate-400 mr-1.5">
                            R{cell.row + 1}C{cell.col + 1}
                          </span>
                          {cell.text || `=${cell.formula}`}
                        </button>
                      ))}
                  </div>
                ))}

                {currentPage.nativeSlideShapes?.map((sh) => {
                  const text = sh.paragraphs.map((p) => p.text).filter(Boolean).join(' ');
                  if (!text) return null;
                  return (
                    <button
                      key={sh.id}
                      type="button"
                      onClick={() => toggleNativeShape(sh.id)}
                      className={`w-full text-left p-2 rounded border text-xs transition-colors ${
                        sh.redacted
                          ? 'border-red-300 bg-red-50 text-red-900 line-through'
                          : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {text.slice(0, 80)}
                    </button>
                  );
                })}
              </div>
            )}

            {/* Format Limitations Disclosure */}
            {session.limitations.length > 0 && (
              <div className="p-3.5 space-y-1.5 text-xs text-slate-600">
                <div className="font-semibold text-slate-700">Processing Scope</div>
                {session.limitations.map((lim, i) => (
                  <p key={i} className="leading-relaxed">
                    {lim}
                  </p>
                ))}
              </div>
            )}
          </div>
        </aside>

        {/* Center Document Canvas Viewport */}
        <div className="flex-1 flex flex-col min-w-0 min-h-0">
          {/* Zoom & Coordinate Readout Bar */}
          <div className="bg-slate-50 border-b border-slate-200 px-4 py-1.5 flex items-center justify-between text-xs text-slate-600 shrink-0">
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => setZoom((z) => Math.max(0.25, Math.round((z - 0.15) * 100) / 100))}
                className="p-1 rounded hover:bg-slate-200"
                title="Zoom Out"
                aria-label="Zoom out"
              >
                <ZoomOut className="w-3.5 h-3.5" />
              </button>
              <span className="font-mono tabular-nums w-12 text-center">
                {Math.round(zoom * 100)}%
              </span>
              <button
                type="button"
                onClick={() => setZoom((z) => Math.min(4.0, Math.round((z + 0.15) * 100) / 100))}
                className="p-1 rounded hover:bg-slate-200"
                title="Zoom In"
                aria-label="Zoom in"
              >
                <ZoomIn className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={handleFitToViewport}
                className="px-2 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100 ml-1"
              >
                Fit
              </button>
              <button
                type="button"
                onClick={() => {
                  setZoom(1.0);
                  setPanOffset({ x: 0, y: 0 });
                }}
                className="px-2 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100"
              >
                100%
              </button>
            </div>

            <div className="flex items-center gap-4 text-[11px] text-slate-500">
              {toolMode === 'restore' ? (
                <span className="text-[#091E3A] font-semibold">
                  Restore Cursor Active · Hover erased spots to reveal hidden text; click/drag to restore
                </span>
              ) : brushTargetMode === 'text_only' ? (
                <span className="text-emerald-800 font-medium">
                  {maskIndexingState === 'indexing'
                    ? 'Indexing English & Nepali text regions...'
                    : 'Text-Only Guard Ready · Shapes, borders & images protected'}
                </span>
              ) : (
                <span>Erase Anything Mode · All pixels under brush erased</span>
              )}
              <span ref={cursorReadoutRef} className="font-mono tabular-nums">
                Hold Space or select Pan to move canvas
              </span>
            </div>
          </div>

          {/* Interactive Canvas Stage */}
          <div
            ref={viewportRef}
            onWheel={(e) => {
              if (e.ctrlKey || e.metaKey) {
                e.preventDefault();
                const delta = e.deltaY < 0 ? 0.1 : -0.1;
                setZoom((z) => Math.max(0.25, Math.min(4.0, Math.round((z + delta) * 100) / 100)));
              }
            }}
            className="flex-1 overflow-hidden canvas-backdrop relative flex items-center justify-center select-none"
          >
            <div
              ref={stageTransformRef}
              style={{
                transform: `translate(${panOffset.x}px, ${panOffset.y}px) scale(${zoom})`,
                transformOrigin: 'center center',
                willChange: 'transform',
              }}
              className="relative shadow-lg bg-white"
            >
              <canvas
                ref={canvasRef}
                onPointerDown={handlePointerDown}
                onPointerMove={handlePointerMove}
                onPointerUp={finalizeStroke}
                onPointerCancel={finalizeStroke}
                onPointerLeave={() => {
                  cursorDocPosRef.current = null;
                  updateCursorReadout(null);
                  scheduleOverlayDraw();
                  if (isDrawingRef.current) finalizeStroke();
                }}
                style={{
                  touchAction: 'none',
                  cursor:
                    toolMode === 'pan' || spacePressed
                      ? 'grab'
                      : reviewingCandidates
                        ? 'pointer'
                        : toolMode === 'restore'
                          ? 'none'
                          : 'crosshair',
                }}
                className="block"
              />
              <canvas
                ref={overlayCanvasRef}
                className="absolute inset-0 pointer-events-none"
              />
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
