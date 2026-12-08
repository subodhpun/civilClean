import {
  DocumentCategory,
  DocumentPage,
  DocumentSession,
  HiddenArtifactFinding,
  SupportedDocumentFormat,
} from '../../types/document';
import { classifyDocument } from './fileClassifier';
import { importImageDocument } from './imageImporter';
import { importPdfDocument } from './pdfImporter';
import { importDocxDocument } from './docxProcessor';
import { importXlsxDocument } from './xlsxProcessor';
import { importPptxDocument } from './pptxProcessor';

export interface SessionSourceFileSummary {
  sourceFileId: string;
  sourceFileName: string;
  sourceFormat: SupportedDocumentFormat;
  sourceCategory: DocumentCategory;
  pageIndices: number[];
  hasNativeBuffer: boolean;
}

export function stampSessionProvenance(session: DocumentSession): DocumentSession {
  const pages = session.pages.map((pg, idx) => ({
    ...pg,
    index: idx,
    sourceFileId: pg.sourceFileId || session.id,
    sourceFileName: pg.sourceFileName || session.fileName,
    sourceFormat: pg.sourceFormat || session.format,
    sourceCategory: pg.sourceCategory || session.category,
    sourcePageIndex: pg.sourcePageIndex ?? pg.index,
    sourceBufferBase64: pg.sourceBufferBase64 ?? session.originalBufferBase64,
  }));
  return {
    ...session,
    pages,
    pageCount: pages.length,
  };
}

export function summarizeSessionSourceFiles(session: DocumentSession): SessionSourceFileSummary[] {
  const byId = new Map<string, SessionSourceFileSummary>();
  session.pages.forEach((pg, idx) => {
    const id = pg.sourceFileId || session.id;
    const existing = byId.get(id);
    if (existing) {
      existing.pageIndices.push(idx);
      if (pg.sourceBufferBase64) existing.hasNativeBuffer = true;
    } else {
      byId.set(id, {
        sourceFileId: id,
        sourceFileName: pg.sourceFileName || session.fileName,
        sourceFormat: pg.sourceFormat || session.format,
        sourceCategory: pg.sourceCategory || session.category,
        pageIndices: [idx],
        hasNativeBuffer: Boolean(pg.sourceBufferBase64 || session.originalBufferBase64),
      });
    }
  });
  return Array.from(byId.values());
}

export async function loadDocumentFromBytes(
  fileName: string,
  bytes: Uint8Array
): Promise<DocumentSession> {
  const classified = classifyDocument(fileName, bytes);

  let session: DocumentSession;
  switch (classified.category) {
    case 'image':
      session = await importImageDocument(fileName, classified.format, classified.mimeType, bytes);
      break;
    case 'pdf':
      session = await importPdfDocument(fileName, bytes);
      break;
    case 'docx':
      session = await importDocxDocument(fileName, bytes);
      break;
    case 'xlsx':
      session = await importXlsxDocument(fileName, bytes);
      break;
    case 'pptx':
      session = await importPptxDocument(fileName, bytes);
      break;
    default:
      throw new Error(`Unsupported document category: ${classified.category}`);
  }

  return stampSessionProvenance(session);
}

export async function loadDocumentFromFile(file: File): Promise<DocumentSession> {
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  return loadDocumentFromBytes(file.name, bytes);
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function extractCleanInnerLabel(pg: DocumentPage, fallbackIndex: number): string {
  const srcName = pg.sourceFileName;
  if (srcName && pg.label) {
    const wrappedRe = new RegExp(`^\\d+\\.\\s*${escapeRegExp(srcName)}\\s*\\((.+)\\)$`);
    const m = pg.label.match(wrappedRe);
    if (m && m[1]) return m[1];
    const bareRe = new RegExp(`^\\d+\\.\\s*${escapeRegExp(srcName)}$`);
    if (bareRe.test(pg.label)) {
      return `Page ${(pg.sourcePageIndex ?? fallbackIndex) + 1}`;
    }
  }
  return pg.label || `Page ${(pg.sourcePageIndex ?? fallbackIndex) + 1}`;
}

function finalizeNormalizedSession(
  baseSession: DocumentSession,
  rawPages: DocumentPage[],
  rawFindings: HiddenArtifactFinding[],
  limitations?: string[],
  labelPrefix?: string
): DocumentSession {
  const sourceCounts = new Map<string, number>();
  for (const pg of rawPages) {
    const sid = pg.sourceFileId || baseSession.id;
    sourceCounts.set(sid, (sourceCounts.get(sid) || 0) + 1);
  }

  const distinctSourceIds = Array.from(sourceCounts.keys());
  const isSingleFile = distinctSourceIds.length === 1;

  const normalizedPages: DocumentPage[] = rawPages.map((pg, idx) => {
    const sid = pg.sourceFileId || baseSession.id;
    const sName = pg.sourceFileName || baseSession.fileName;
    const innerLabel = extractCleanInnerLabel(pg, idx);
    const totalInSource = sourceCounts.get(sid) || 1;

    let label: string;
    if (isSingleFile) {
      label = totalInSource === 1 ? sName : innerLabel;
    } else {
      label =
        totalInSource === 1
          ? `${idx + 1}. ${sName}`
          : `${idx + 1}. ${sName} (${innerLabel})`;
    }

    return {
      ...pg,
      index: idx,
      label,
      textCandidates: pg.textCandidates.map((tc) => ({
        ...tc,
        pageIndex: idx,
      })),
      redactedRegions: pg.redactedRegions.map((rr) => ({
        ...rr,
        pageIndex: idx,
      })),
    };
  });

  const remainingFileNames = new Set(
    normalizedPages.map((p) => p.sourceFileName).filter(Boolean) as string[]
  );
  const filteredFindings = rawFindings.filter((f) => {
    const sep = f.location.indexOf(' — ');
    if (sep > 0) {
      const prefixName = f.location.slice(0, sep);
      return remainingFileNames.has(prefixName);
    }
    return true;
  });

  if (isSingleFile) {
    const first = normalizedPages[0];
    return {
      ...baseSession,
      fileName: first.sourceFileName || baseSession.fileName,
      format: first.sourceFormat || baseSession.format,
      category: first.sourceCategory || baseSession.category,
      originalBufferBase64: first.sourceBufferBase64 ?? baseSession.originalBufferBase64,
      updatedAt: Date.now(),
      pages: normalizedPages,
      hiddenFindings: filteredFindings,
      limitations: limitations ?? baseSession.limitations,
      pageCount: normalizedPages.length,
    };
  }

  const allImages = normalizedPages.every((p) => p.sourceCategory === 'image');
  const firstFile = normalizedPages[0]?.sourceFileName || baseSession.fileName;
  const firstFormat = normalizedPages[0]?.sourceFormat || 'png';
  const extraCount = distinctSourceIds.length - 1;
  const batchName =
    labelPrefix ||
    (allImages
      ? `${firstFile} (+${extraCount} image${extraCount === 1 ? '' : 's'})`
      : `${firstFile} (+${extraCount} file${extraCount === 1 ? '' : 's'})`);

  return {
    ...baseSession,
    fileName: batchName,
    format: allImages ? firstFormat : 'pdf',
    category: allImages ? 'image' : 'pdf',
    originalBufferBase64: undefined,
    updatedAt: Date.now(),
    pages: normalizedPages,
    hiddenFindings: filteredFindings,
    limitations: limitations ?? baseSession.limitations,
    pageCount: normalizedPages.length,
  };
}

function mergeSessionsIntoBatch(sessions: DocumentSession[], labelPrefix?: string): DocumentSession {
  if (sessions.length === 0) {
    throw new Error('No valid files provided.');
  }
  if (sessions.length === 1) {
    return stampSessionProvenance(sessions[0]);
  }

  const stampedSessions = sessions.map(stampSessionProvenance);
  const combinedPages: DocumentPage[] = [];
  const findingsMap = new Map<string, HiddenArtifactFinding>();
  const limitationsSet = new Set<string>();

  for (const sess of stampedSessions) {
    for (const pg of sess.pages) {
      combinedPages.push(pg);
    }

    for (const f of sess.hiddenFindings) {
      findingsMap.set(`${sess.fileName}:${f.id}`, {
        ...f,
        id: `${sess.id.slice(0, 6)}-${f.id}`,
        location: `${sess.fileName} — ${f.location}`,
      });
    }
    for (const lim of sess.limitations) {
      limitationsSet.add(lim);
    }
  }

  const skeleton: DocumentSession = {
    id: crypto.randomUUID(),
    fileName: stampedSessions[0].fileName,
    format: stampedSessions[0].format,
    category: stampedSessions[0].category,
    importedAt: Date.now(),
    updatedAt: Date.now(),
    pages: [],
    hiddenFindings: [],
    limitations: [],
    purgeHiddenContentOnExport: true,
    pageCount: 0,
  };

  return finalizeNormalizedSession(
    skeleton,
    combinedPages,
    Array.from(findingsMap.values()),
    [
      `Multi-file batch session combining ${stampedSessions.length} file(s) across ${combinedPages.length} page(s)/image(s). Use page checkboxes in the left rail to erase text across all or selected items at once.`,
      ...Array.from(limitationsSet),
    ],
    labelPrefix
  );
}

export async function loadMultipleDocumentsFromEntries(
  entries: Array<{ fileName: string; bytes: Uint8Array }>
): Promise<DocumentSession> {
  if (entries.length === 0) {
    throw new Error('Select at least one document or image file.');
  }
  if (entries.length === 1) {
    return loadDocumentFromBytes(entries[0].fileName, entries[0].bytes);
  }
  const sessions: DocumentSession[] = [];
  for (const entry of entries) {
    const sess = await loadDocumentFromBytes(entry.fileName, entry.bytes);
    sessions.push(sess);
  }
  return mergeSessionsIntoBatch(sessions);
}

export async function loadMultipleDocumentsFromFiles(files: File[]): Promise<DocumentSession> {
  if (files.length === 0) {
    throw new Error('Select at least one document or image file.');
  }
  if (files.length === 1) {
    return loadDocumentFromFile(files[0]);
  }
  const entries = await Promise.all(
    files.map(async (f) => ({
      fileName: f.name,
      bytes: new Uint8Array(await f.arrayBuffer()),
    }))
  );
  return loadMultipleDocumentsFromEntries(entries);
}

export async function appendFilesToSession(
  existing: DocumentSession,
  files: File[]
): Promise<DocumentSession> {
  if (files.length === 0) return existing;
  const stampedExisting = stampSessionProvenance(existing);
  const addedSessions: DocumentSession[] = [];
  for (const f of files) {
    addedSessions.push(await loadDocumentFromFile(f));
  }

  const nextPages: DocumentPage[] = [...stampedExisting.pages];
  const nextFindings = [...stampedExisting.hiddenFindings];
  const limitationsSet = new Set<string>(stampedExisting.limitations);

  for (const sess of addedSessions) {
    for (const pg of sess.pages) {
      nextPages.push(pg);
    }
    for (const f of sess.hiddenFindings) {
      nextFindings.push({
        ...f,
        id: `${sess.id.slice(0, 6)}-${f.id}`,
        location: `${sess.fileName} — ${f.location}`,
      });
    }
    for (const lim of sess.limitations) {
      limitationsSet.add(lim);
    }
  }

  return finalizeNormalizedSession(
    stampedExisting,
    nextPages,
    nextFindings,
    Array.from(limitationsSet)
  );
}

/**
 * Removes specific 0-based page/image indices from a session.
 * Returns null if all pages/images were removed.
 */
export function removePagesFromSession(
  session: DocumentSession,
  indicesToRemove: number[]
): DocumentSession | null {
  const stamped = stampSessionProvenance(session);
  const removeSet = new Set(indicesToRemove);
  const remaining = stamped.pages.filter((_, idx) => !removeSet.has(idx));
  if (remaining.length === 0) {
    return null;
  }
  return finalizeNormalizedSession(stamped, remaining, stamped.hiddenFindings);
}

/**
 * Removes all pages/images belonging to a specific imported sourceFileId.
 * Returns null if no pages/images remain in the session.
 */
export function removeSourceFileFromSession(
  session: DocumentSession,
  sourceFileId: string
): DocumentSession | null {
  const stamped = stampSessionProvenance(session);
  const remaining = stamped.pages.filter((pg) => pg.sourceFileId !== sourceFileId);
  if (remaining.length === 0) {
    return null;
  }
  return finalizeNormalizedSession(stamped, remaining, stamped.hiddenFindings);
}
