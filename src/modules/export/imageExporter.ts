import UTIF from 'utif';
import { SupportedDocumentFormat } from '../../types/document';

export type RasterExportFormat = 'png' | 'jpg' | 'tiff' | 'webp';

export function dataUrlToBytes(dataUrl: string): Uint8Array {
  const base64 = dataUrl.split(',')[1] || '';
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes;
}

export function mapSourceFormatToRaster(fmt?: SupportedDocumentFormat): RasterExportFormat {
  if (!fmt) return 'png';
  const f = fmt.toLowerCase();
  if (f === 'jpg' || f === 'jpeg') return 'jpg';
  if (f === 'tif' || f === 'tiff') return 'tiff';
  if (f === 'webp') return 'webp';
  return 'png';
}

export function getRasterMimeAndExt(targetFormat: RasterExportFormat): { ext: string; mimeType: string } {
  switch (targetFormat) {
    case 'jpg':
      return { ext: 'jpg', mimeType: 'image/jpeg' };
    case 'tiff':
      return { ext: 'tiff', mimeType: 'image/tiff' };
    case 'webp':
      return { ext: 'webp', mimeType: 'image/webp' };
    case 'png':
    default:
      return { ext: 'png', mimeType: 'image/png' };
  }
}

async function loadCanvasFromDataUrl(dataUrl: string): Promise<HTMLCanvasElement> {
  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error('Failed to load sanitized page buffer for export.'));
    el.src = dataUrl;
  });
  const canvas = document.createElement('canvas');
  canvas.width = img.naturalWidth;
  canvas.height = img.naturalHeight;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Canvas 2D context unavailable.');
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(img, 0, 0);
  return canvas;
}

/**
 * Exports a clean raster image (PNG, JPEG, WEBP, or TIFF) with zero EXIF/XMP/IPTC metadata.
 */
export async function exportSanitizedImage(
  pageDataUrl: string,
  targetFormat: RasterExportFormat
): Promise<Uint8Array> {
  const canvas = await loadCanvasFromDataUrl(pageDataUrl);

  if (targetFormat === 'png') {
    const cleanPngUrl = canvas.toDataURL('image/png');
    return dataUrlToBytes(cleanPngUrl);
  }

  if (targetFormat === 'jpg') {
    const cleanJpgUrl = canvas.toDataURL('image/jpeg', 0.94);
    return dataUrlToBytes(cleanJpgUrl);
  }

  if (targetFormat === 'webp') {
    const cleanWebpUrl = canvas.toDataURL('image/webp', 0.94);
    if (cleanWebpUrl.startsWith('data:image/webp')) {
      return dataUrlToBytes(cleanWebpUrl);
    }
    return dataUrlToBytes(canvas.toDataURL('image/png'));
  }

  const ctx = canvas.getContext('2d')!;
  const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
  const tiffBuffer = UTIF.encodeImage(imgData.data, canvas.width, canvas.height);
  return new Uint8Array(tiffBuffer);
}
