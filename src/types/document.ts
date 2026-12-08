export type SupportedDocumentFormat =
  | 'jpg'
  | 'png'
  | 'tiff'
  | 'bmp'
  | 'webp'
  | 'pdf'
  | 'docx'
  | 'xlsx'
  | 'pptx';

export type DocumentCategory = 'image' | 'pdf' | 'docx' | 'xlsx' | 'pptx';

export type EraseAppearance = 'white' | 'black' | 'custom' | 'reconstruct';

export type VerificationStatus =
  | 'verified_safe'
  | 'verification_incomplete'
  | 'verification_failed';

export interface BoundingBox {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface TextCandidate {
  id: string;
  pageIndex: number;
  text: string;
  confidence: number;
  source: 'native_pdf' | 'ocr_eng' | 'ocr_nep' | 'cv_layout' | 'native_office';
  bbox: BoundingBox;
  selected: boolean;
  nativeElementId?: string;
}

export interface RedactedRegionRecord {
  id: string;
  pageIndex: number;
  bbox: BoundingBox;
  method: 'manual_brush' | 'full_text_erase' | 'native_element';
  appearance: EraseAppearance;
  timestamp: number;
}

export interface HiddenArtifactFinding {
  id: string;
  type:
    | 'comments'
    | 'tracked_changes'
    | 'hidden_sheet'
    | 'hidden_rows_cols'
    | 'metadata'
    | 'speaker_notes'
    | 'hidden_text'
    | 'embedded_media'
    | 'pdf_text_layer';
  location: string;
  description: string;
  severity: 'high' | 'medium' | 'low';
  purged: boolean;
}

export interface NativeTableStructure {
  id: string;
  rows: number;
  cols: number;
  bbox?: BoundingBox;
  cells: Array<{
    row: number;
    col: number;
    rowSpan?: number;
    colSpan?: number;
    text: string;
    formula?: string;
    redacted: boolean;
    hasBorder: boolean;
    align?: 'left' | 'center' | 'right';
    bgColor?: string;
  }>;
}

export interface NativeParagraphElement {
  id: string;
  text: string;
  style?: string;
  fontSizePt?: number;
  bold?: boolean;
  align?: 'left' | 'center' | 'right' | 'justify';
  redacted: boolean;
  isHeaderOrFooter?: boolean;
}

export interface NativeSlideShape {
  id: string;
  kind: 'textbox' | 'table' | 'image' | 'shape';
  bbox: BoundingBox;
  paragraphs: NativeParagraphElement[];
  table?: NativeTableStructure;
  fillColor?: string;
  strokeColor?: string;
  redacted: boolean;
}

export interface DocumentPage {
  index: number;
  label: string;
  width: number;
  height: number;
  physicalWidthPt?: number;
  physicalHeightPt?: number;
  isScanned?: boolean;
  /** Current permanently baked RGBA pixel buffer (width * height * 4) */
  currentDataUrl: string;
  /** Original pixel buffer kept in session memory for Reset Page ONLY — NEVER exported */
  originalDataUrl: string;
  /** Per-page volatile undo stack — NEVER exported */
  undoStack: string[];
  /** Per-page volatile redo stack — NEVER exported */
  redoStack: string[];
  /** Candidate text boxes found via native extraction / OCR / CV */
  textCandidates: TextCandidate[];
  /** Applied redaction regions (only coordinates + method, never erased text) */
  redactedRegions: RedactedRegionRecord[];
  /** Native Office/PDF structure if available */
  nativeParagraphs?: NativeParagraphElement[];
  nativeTables?: NativeTableStructure[];
  nativeSlideShapes?: NativeSlideShape[];
  /** Explicit worksheet index when a large XLSX sheet paginates across multiple DocumentPages */
  nativeSheetIndex?: number;
  /** Origin file provenance for per-file deletion and matching-format export */
  sourceFileId?: string;
  sourceFileName?: string;
  sourceFormat?: SupportedDocumentFormat;
  sourceCategory?: DocumentCategory;
  sourcePageIndex?: number;
  sourceBufferBase64?: string;
  /** Tracks removed strings strictly in volatile memory so PrivacyVerifier can prove they are absent from exports */
  removedStringsForVerification: string[];
}

export interface DocumentSession {
  id: string;
  fileName: string;
  format: SupportedDocumentFormat;
  category: DocumentCategory;
  importedAt: number;
  updatedAt: number;
  pages: DocumentPage[];
  hiddenFindings: HiddenArtifactFinding[];
  limitations: string[];
  /** Raw original binary kept only in local session memory for native Office re-serialization; stripped/cloned on export */
  originalBufferBase64?: string;
  /** Native Office flags */
  purgeHiddenContentOnExport: boolean;
  /** Optional custom metadata summary (sanitized keys only) */
  pageCount: number;
}

export interface PrivacyCheckItem {
  id: string;
  label: string;
  passed: boolean;
  severity: 'critical' | 'warning' | 'info';
  details: string;
}

export interface PrivacyVerificationReport {
  status: VerificationStatus;
  verifiedAt: number;
  checks: PrivacyCheckItem[];
  blockedReasons: string[];
  warnings: string[];
  packageSha256?: string;
}

export type BrushTargetMode = 'text_only' | 'erase_anything';

export interface AppSettings {
  offlineAirGappedMode: boolean;
  defaultBrushSize: number;
  defaultBrushTarget: BrushTargetMode;
  defaultEraseAppearance: EraseAppearance;
  defaultCustomColor: string;
  ocrLanguage: 'eng' | 'nep' | 'eng+nep';
  autoPurgeHiddenOfficeData: boolean;
}

export interface ReconstructionResult {
  targetFormat: 'docx_html' | 'xlsx_csv' | 'markdown_blueprint';
  title: string;
  content: string;
  notes: string[];
  generatedAt: number;
}
