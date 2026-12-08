import { DocumentCategory, SupportedDocumentFormat } from '../../types/document';

export interface ClassificationResult {
  format: SupportedDocumentFormat;
  category: DocumentCategory;
  mimeType: string;
}

const EXTENSION_MAP: Record<string, ClassificationResult> = {
  jpg: { format: 'jpg', category: 'image', mimeType: 'image/jpeg' },
  jpeg: { format: 'jpg', category: 'image', mimeType: 'image/jpeg' },
  png: { format: 'png', category: 'image', mimeType: 'image/png' },
  tif: { format: 'tiff', category: 'image', mimeType: 'image/tiff' },
  tiff: { format: 'tiff', category: 'image', mimeType: 'image/tiff' },
  bmp: { format: 'bmp', category: 'image', mimeType: 'image/bmp' },
  webp: { format: 'webp', category: 'image', mimeType: 'image/webp' },
  pdf: { format: 'pdf', category: 'pdf', mimeType: 'application/pdf' },
  docx: {
    format: 'docx',
    category: 'docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  xlsx: {
    format: 'xlsx',
    category: 'xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  pptx: {
    format: 'pptx',
    category: 'pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
};

function matchesPrefix(bytes: Uint8Array, prefix: number[]): boolean {
  if (bytes.length < prefix.length) return false;
  return prefix.every((b, idx) => bytes[idx] === b);
}

/**
 * Classifies an imported file by verifying both file extension and binary magic bytes
 * to prevent spoofed extensions or corrupted empty payloads.
 */
export function classifyDocument(fileName: string, bytes: Uint8Array): ClassificationResult {
  if (!bytes || bytes.length < 4) {
    throw new Error('The selected file is empty or too small to be a valid document.');
  }

  const ext = fileName.split('.').pop()?.toLowerCase() || '';
  const extMatch = EXTENSION_MAP[ext];

  // Check binary signatures
  const isPdf = matchesPrefix(bytes, [0x25, 0x50, 0x44, 0x46]); // %PDF
  const isPng = matchesPrefix(bytes, [0x89, 0x50, 0x4e, 0x47]);
  const isJpg = matchesPrefix(bytes, [0xff, 0xd8, 0xff]);
  const isBmp = matchesPrefix(bytes, [0x42, 0x4d]); // BM
  const isTiff =
    matchesPrefix(bytes, [0x49, 0x49, 0x2a, 0x00]) || // II*
    matchesPrefix(bytes, [0x4d, 0x4d, 0x00, 0x2a]); // MM*
  const isWebp =
    matchesPrefix(bytes, [0x52, 0x49, 0x46, 0x46]) &&
    bytes.length >= 12 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50;
  const isZip = matchesPrefix(bytes, [0x50, 0x4b, 0x03, 0x04]) || matchesPrefix(bytes, [0x50, 0x4b, 0x05, 0x06]);

  if (isPdf) return EXTENSION_MAP.pdf;
  if (isPng) return EXTENSION_MAP.png;
  if (isJpg) return EXTENSION_MAP.jpg;
  if (isTiff) return EXTENSION_MAP.tiff;
  if (isBmp) return EXTENSION_MAP.bmp;
  if (isWebp) return EXTENSION_MAP.webp;

  if (isZip && extMatch && (extMatch.category === 'docx' || extMatch.category === 'xlsx' || extMatch.category === 'pptx')) {
    return extMatch;
  }

  if (!extMatch) {
    throw new Error(
      `Unsupported file format ".${ext || 'unknown'}". Supported formats: JPG, PNG, TIFF, BMP, WebP, PDF, DOCX, XLSX, PPTX.`
    );
  }

  throw new Error(
    `File "${fileName}" does not match the binary signature for .${ext.toUpperCase()}. The file may be corrupted or mislabeled.`
  );
}

export function arrayBufferToBase64(buffer: ArrayBuffer | Uint8Array): string {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export function base64ToUint8Array(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}
