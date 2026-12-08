import JSZip from 'jszip';
import { DocumentSession, PrivacyVerificationReport } from '../../types/document';
import { dataUrlToBytes } from './imageExporter';
import { extractSanitizedStructure, SanitizedDocumentStructure } from './structureExtractor';
import { verifyExportPrivacy } from './privacyVerifier';

export interface AiPackageBuildResult {
  zipBytes: Uint8Array;
  manifest: Record<string, unknown>;
  structure: SanitizedDocumentStructure;
  reconstructionPrompt: string;
  verificationReport: PrivacyVerificationReport;
}

async function sha256Hex(bytes: Uint8Array): Promise<string> {
  if (typeof crypto !== 'undefined' && crypto.subtle) {
    const hashBuf = await crypto.subtle.digest('SHA-256', new Uint8Array(bytes));
    return Array.from(new Uint8Array(hashBuf))
      .map((b) => b.toString(16).padStart(2, '0'))
      .join('');
  }
  return 'sha256-unavailable';
}

function buildAiInstructions(structure: SanitizedDocumentStructure): string {
  return `# AI DOCUMENT RECONSTRUCTION INSTRUCTIONS

You are receiving a **sanitized government-office document package**. Sensitive information has been permanently redacted by the operator prior to export.

## Strict Reconstruction Rules
1. **Do NOT invent, guess, or hallucinate missing text** inside any blanked or \`[REDACTED]\` region.
2. Leave erased regions clearly blank or marked as \`[REDACTED]\` in the reconstructed output.
3. Faithfully preserve the original layout geometry, page dimensions, table rows/columns, merged cells, borders, alignment, and section hierarchy defined in \`structure/document_structure.json\` and shown in \`sanitized_pages/*.png\`.
4. Recreate the document in an editable structure (Word-compatible HTML/DOCX layout, Excel-compatible tabular CSV/XLSX layout, or structured Markdown) matching the source category: \`${structure.documentCategory}\`.

## Included Layout Summary
- Pages / Sheets / Slides: ${structure.pageCount}
- Source Format: ${structure.sourceFormat.toUpperCase()}
- Tables detected across pages: ${structure.pages.reduce((s, p) => s + p.tables.length, 0)}
- Redacted regions marked: ${structure.pages.reduce((s, p) => s + p.redactedRegions.length, 0)}

Inspect \`structure/document_structure.json\` alongside the cleaned page images in \`sanitized_pages/\` before generating the editable reconstruction.
`;
}

/**
 * Generates the sanitized AI-Ready Package ZIP, including cleaned page images,
 * non-sensitive layout structure JSON, manifest with SHA-256 digests, AI instructions,
 * and an independently verified Privacy Verification Report.
 */
export async function buildAiReadyPackage(
  session: DocumentSession,
  options?: {
    exportedPdfBytes?: Uint8Array;
    exportedOfficeBytes?: Uint8Array;
  }
): Promise<AiPackageBuildResult> {
  const zip = new JSZip();
  const structure = extractSanitizedStructure(session);
  const reconstructionPrompt = buildAiInstructions(structure);

  const pageDigests: Array<{ file: string; sha256: string; width: number; height: number }> = [];

  for (let i = 0; i < session.pages.length; i++) {
    const page = session.pages[i];
    if (page.currentDataUrl) {
      const pngBytes = dataUrlToBytes(page.currentDataUrl);
      const fileName = `sanitized_pages/page_${String(i + 1).padStart(3, '0')}.png`;
      zip.file(fileName, pngBytes);
      pageDigests.push({
        file: fileName,
        sha256: await sha256Hex(pngBytes),
        width: page.width,
        height: page.height,
      });
    }
  }

  if (options?.exportedPdfBytes) {
    zip.file('sanitized_document/sanitized_output.pdf', options.exportedPdfBytes);
  }
  if (options?.exportedOfficeBytes) {
    zip.file(`sanitized_document/sanitized_output.${session.format}`, options.exportedOfficeBytes);
  }

  const structureJson = JSON.stringify(structure, null, 2);
  zip.file('structure/document_structure.json', structureJson);
  zip.file('AI_RECONSTRUCTION_PROMPT.md', reconstructionPrompt);

  const manifest = {
    packageFormat: 'civicredact-ai-package-v1',
    createdAt: new Date().toISOString(),
    sourceCategory: session.category,
    sourceFormat: session.format,
    pageCount: session.pages.length,
    sanitizedPages: pageDigests,
    containsOriginalUnredactedDocument: false,
    containsUndoHistory: false,
    hiddenContentPurged: session.purgeHiddenContentOnExport,
  };
  zip.file('manifest.json', JSON.stringify(manifest, null, 2));

  // Generate preliminary ZIP to audit all entries
  const preVerifyZip = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const verificationReport = await verifyExportPrivacy({
    session,
    exportedPdfBytes: options?.exportedPdfBytes,
    exportedOfficeBytes: options?.exportedOfficeBytes,
    aiPackageZipBytes: preVerifyZip,
  });
  verificationReport.packageSha256 = await sha256Hex(preVerifyZip);

  zip.file('verification_report.json', JSON.stringify(verificationReport, null, 2));
  const finalZipBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

  return {
    zipBytes: finalZipBytes,
    manifest,
    structure,
    reconstructionPrompt,
    verificationReport,
  };
}
