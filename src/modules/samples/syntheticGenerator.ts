import JSZip from 'jszip';
import { PDFDocument, rgb, StandardFonts } from 'pdf-lib';

export interface SyntheticSampleSpec {
  id: string;
  title: string;
  fileName: string;
  formatLabel: string;
  description: string;
  highlights: string[];
  generate: () => Promise<Uint8Array>;
}

/**
 * Generates a synthetic valid .docx containing paragraphs, a bordered table,
 * review comments, tracked deletions, and author metadata (strictly dummy data).
 */
export async function generateSyntheticDocx(): Promise<Uint8Array> {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
</Relationships>`
  );

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>MUNICIPALITY OF SUNRISE VALLEY — SYNTHETIC SAMPLE</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>Department of Public Works — Grant Review Memorandum (Dummy Data)</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Applicant Name: Jordan K. Sampleton (Fictional Citizen ID: SV-009482-DUMMY)</w:t></w:r>
      <w:del w:id="1" w:author="Clerk_Internal" w:date="2026-01-12T09:00:00Z">
        <w:r><w:delText>CONFIDENTIAL_PREVIOUS_DRAFT_TOKEN_991</w:delText></w:r>
      </w:del>
    </w:p>
    <w:p>
      <w:r><w:t>Parcel Address: 412 Birchwood Civic Lane, Ward 04</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6"/>
          <w:bottom w:val="single" w:sz="6"/>
          <w:left w:val="single" w:sz="6"/>
          <w:right w:val="single" w:sz="6"/>
          <w:insideH w:val="single" w:sz="4"/>
          <w:insideV w:val="single" w:sz="4"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:t>Field Label</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:t>Submitted Value</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="E2E8F0"/></w:tcPr><w:p><w:r><w:t>Verification Note</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Reference Number</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>GRANT-2082-0041</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Public Registry</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Contact Phone</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>+00-555-0148-DUMMY</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Redact Before AI</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`
  );

  zip.file(
    'word/comments.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Deputy_Reviewer_Dummy" w:date="2026-02-01T10:00:00Z">
    <w:p><w:r><w:t>INTERNAL_COMMENT_DO_NOT_EXPORT_TO_AI</w:t></w:r></w:p>
  </w:comment>
</w:comments>`
  );

  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Confidential Dummy Grant Draft</dc:title>
  <dc:creator>Internal Clerk Officer Sample</dc:creator>
</cp:coreProperties>`
  );

  return zip.generateAsync({ type: 'uint8array' });
}

/**
 * Generates a synthetic valid .xlsx workbook with merged cells, formulas,
 * sharedStrings, a veryHidden worksheet, and cell comments.
 */
export async function generateSyntheticXlsx(): Promise<Uint8Array> {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="District_Budget_2082" sheetId="1" r:id="rId1"/>
    <sheet name="Hidden_ID_Register" sheetId="2" state="veryHidden" r:id="rId2"/>
  </sheets>
</workbook>`
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`
  );

  const strings = [
    'DISTRICT INFRASTRUCTURE LEDGER (SYNTHETIC)',
    'Line Item',
    'Officer Name (Redact)',
    'Allocated Amount',
    'Rural Bridge Maintenance',
    'Alex M. Dummy',
    'Total Allocation',
    'SECRET_HIDDEN_SHEET_SSN_0001',
  ];

  zip.file(
    'xl/sharedStrings.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">
  ${strings.map((s) => `<si><t>${s}</t></si>`).join('\n  ')}
</sst>`
  );

  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="28" customWidth="1"/>
    <col min="2" max="2" width="24" customWidth="1"/>
    <col min="3" max="3" width="20" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c></row>
    <row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" t="s"><v>2</v></c><c r="C2" t="s"><v>3</v></c></row>
    <row r="3"><c r="A3" t="s"><v>4</v></c><c r="B3" t="s"><v>5</v></c><c r="C3"><v>450000</v></c></row>
    <row r="4"><c r="A4" t="s"><v>6</v></c><c r="C4"><f>SUM(C3:C3)</f><v>450000</v></c></row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>
</worksheet>`
  );

  zip.file(
    'xl/worksheets/sheet2.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>7</v></c></row>
  </sheetData>
</worksheet>`
  );

  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:creator>Finance Officer Dummy</dc:creator>
</cp:coreProperties>`
  );

  return zip.generateAsync({ type: 'uint8array' });
}

/**
 * Generates a synthetic valid .pptx presentation with 2 slides and presenter notes.
 */
export async function generateSyntheticPptx(): Promise<Uint8Array> {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );

  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500"/>
</p:presentation>`
  );

  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`
  );

  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree>
    <p:sp>
      <p:spPr><a:xfrm><a:off x="571500" y="457200"/><a:ext cx="8001000" cy="914400"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>PUBLIC INFRASTRUCTURE BRIEFING — SAMPLE SLIDE</a:t></a:r></a:p></p:txBody>
    </p:sp>
    <p:sp>
      <p:spPr><a:xfrm><a:off x="571500" y="1600200"/><a:ext cx="8001000" cy="1828800"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Lead Inspector: Priya S. Fictional (Badge ID: INS-8821-DUMMY)</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:sld>`
  );

  zip.file(
    'ppt/notesSlides/notesSlide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree><p:sp><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>PRIVATE_SPEAKER_NOTE_SECRET_TOKEN_774</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>
</p:notes>`
  );

  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:creator>Presentation_Author_Dummy</dc:creator>
</cp:coreProperties>`
  );

  return zip.generateAsync({ type: 'uint8array' });
}

/**
 * Generates a synthetic 2-page native text PDF with borders, table grid, seal emblem,
 * and dummy confidential fields for testing PDF redaction & flattening.
 */
export async function generateSyntheticPdf(): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle('Synthetic Municipal Permit Record');
  pdfDoc.setAuthor('Internal Records Clerk Dummy');

  const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const regFont = await pdfDoc.embedFont(StandardFonts.Helvetica);

  const page1 = pdfDoc.addPage([612, 792]);
  // Outer border frame
  page1.drawRectangle({
    x: 36,
    y: 36,
    width: 540,
    height: 720,
    borderColor: rgb(0.15, 0.25, 0.45),
    borderWidth: 2,
  });

  // Header band
  page1.drawRectangle({
    x: 38,
    y: 684,
    width: 536,
    height: 70,
    color: rgb(0.93, 0.95, 0.98),
  });

  // Official geometric seal circle (non-text graphic to preserve!)
  page1.drawCircle({
    x: 82,
    y: 719,
    size: 22,
    borderColor: rgb(0.7, 0.15, 0.15),
    borderWidth: 2,
  });

  page1.drawText('OFFICE OF CIVIC PERMITS — SAMPLE RECORD', {
    x: 120,
    y: 724,
    size: 15,
    font: boldFont,
    color: rgb(0.08, 0.12, 0.25),
  });
  page1.drawText('Synthetic Test Document (Non-Confidential Dummy Data)', {
    x: 120,
    y: 702,
    size: 10,
    font: regFont,
    color: rgb(0.3, 0.35, 0.45),
  });

  // Table rows
  const rows = [
    ['Applicant Full Name', 'Taylor R. Sample (DUMMY)'],
    ['National / Civic ID', 'CIVIC-9904-1182-TEST'],
    ['Registered Address', '782 Cedar Plaza, Ward 07'],
    ['Permit Category', 'Commercial Building Renovation'],
  ];

  let y = 610;
  for (const [k, v] of rows) {
    page1.drawRectangle({ x: 54, y, width: 200, height: 32, borderColor: rgb(0.4, 0.45, 0.55), borderWidth: 1 });
    page1.drawRectangle({ x: 254, y, width: 304, height: 32, borderColor: rgb(0.4, 0.45, 0.55), borderWidth: 1 });
    page1.drawText(k, { x: 64, y: y + 11, size: 10, font: boldFont, color: rgb(0.1, 0.15, 0.25) });
    page1.drawText(v, { x: 264, y: y + 11, size: 10, font: regFont, color: rgb(0.05, 0.05, 0.05) });
    y -= 32;
  }

  const page2 = pdfDoc.addPage([612, 792]);
  page2.drawRectangle({
    x: 36,
    y: 36,
    width: 540,
    height: 720,
    borderColor: rgb(0.15, 0.25, 0.45),
    borderWidth: 2,
  });
  page2.drawText('PAGE 2 — INSPECTION VERIFICATION ATTACHMENT', {
    x: 60,
    y: 710,
    size: 13,
    font: boldFont,
    color: rgb(0.1, 0.15, 0.25),
  });
  page2.drawText('Inspector Remarks: Approved subject to structural boundary verification.', {
    x: 60,
    y: 675,
    size: 10,
    font: regFont,
    color: rgb(0.1, 0.1, 0.1),
  });

  return pdfDoc.save();
}

/**
 * Renders a synthetic scanned bilingual English + Nepali form PNG containing
 * double borders, a red circular stamp seal, colored header box, and table grid.
 */
export async function generateSyntheticBilingualScanPng(): Promise<Uint8Array> {
  const width = 960;
  const height = 1240;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d')!;

  // Paper background
  ctx.fillStyle = '#FDFCF8';
  ctx.fillRect(0, 0, width, height);

  // Double decorative frame border (must be preserved during Erase All Text!)
  ctx.strokeStyle = '#1E3A8A';
  ctx.lineWidth = 4;
  ctx.strokeRect(32, 32, width - 64, height - 64);
  ctx.lineWidth = 1.5;
  ctx.strokeRect(42, 42, width - 84, height - 84);

  // Colored header band
  ctx.fillStyle = '#EFF6FF';
  ctx.fillRect(46, 46, width - 92, 130);

  // Official circular seal emblem (red stamp graphic to preserve!)
  ctx.save();
  ctx.strokeStyle = '#B91C1C';
  ctx.lineWidth = 3;
  ctx.beginPath();
  ctx.arc(128, 112, 42, 0, Math.PI * 2);
  ctx.stroke();
  ctx.lineWidth = 1.5;
  ctx.beginPath();
  ctx.arc(128, 112, 30, 0, Math.PI * 2);
  ctx.stroke();
  ctx.restore();

  // Bilingual Header Text
  ctx.fillStyle = '#0F172A';
  ctx.font = 'bold 26px "Noto Sans Devanagari", "Public Sans", sans-serif';
  ctx.fillText('स्थानीय प्रशासन कार्यालय — नमुना फारम', 200, 96);
  ctx.font = 'bold 20px "Public Sans", sans-serif';
  ctx.fillText('LOCAL ADMINISTRATIVE OFFICE — SYNTHETIC BILINGUAL FORM', 200, 134);
  ctx.font = '14px "Public Sans", sans-serif';
  ctx.fillStyle = '#475569';
  ctx.fillText('Dummy Sample Data Only · Form Code: NP-EN-2082', 200, 160);

  // Table with borders
  const tableX = 76;
  const tableY = 230;
  const col1W = 320;
  const col2W = 488;
  const rowH = 56;
  const rows: Array<[string, string]> = [
    ['आवेदकको नाम / Applicant Name', 'राम बहादुर नमुना / Ram B. Sample'],
    ['नागरिकता नं / Citizenship No.', '२७-०१-७८-००४१२ (DUMMY-412)'],
    ['ठेगाना / Residential Address', 'वडा नं ०४, ललितपुर / Ward 04, Lalitpur'],
    ['सम्पर्क फोन / Contact Phone', '+९७७-०१-५५५०१२३ (DUMMY)'],
    ['प्रयोजन / Application Purpose', 'नागरिक सेवा प्रमाणपत्र नवीकरण / Renewal'],
  ];

  rows.forEach(([label, val], idx) => {
    const ry = tableY + idx * rowH;
    ctx.fillStyle = idx % 2 === 0 ? '#F8FAFC' : '#FFFFFF';
    ctx.fillRect(tableX, ry, col1W + col2W, rowH);
    ctx.strokeStyle = '#334155';
    ctx.lineWidth = 1.5;
    ctx.strokeRect(tableX, ry, col1W, rowH);
    ctx.strokeRect(tableX + col1W, ry, col2W, rowH);

    ctx.fillStyle = '#1E293B';
    ctx.font = 'bold 16px "Noto Sans Devanagari", "Public Sans", sans-serif';
    ctx.fillText(label, tableX + 14, ry + 34);

    ctx.fillStyle = '#0F172A';
    ctx.font = '16px "Noto Sans Devanagari", "Public Sans", sans-serif';
    ctx.fillText(val, tableX + col1W + 14, ry + 34);
  });

  // Signature box & official stamp graphic at bottom right (non-text visual!)
  ctx.strokeStyle = '#1E3A8A';
  ctx.lineWidth = 2;
  ctx.strokeRect(620, 920, 240, 140);
  ctx.strokeStyle = '#DC2626';
  ctx.beginPath();
  ctx.arc(740, 985, 36, 0, Math.PI * 2);
  ctx.stroke();

  ctx.fillStyle = '#0F172A';
  ctx.font = '15px "Public Sans", sans-serif';
  ctx.fillText('Authorized Officer Stamp', 655, 1046);

  const dataUrl = canvas.toDataURL('image/png');
  const b64 = dataUrl.split(',')[1];
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

export const SYNTHETIC_SAMPLES: SyntheticSampleSpec[] = [
  {
    id: 'sample-bilingual-scan',
    title: 'Bilingual Nepali & English Scan',
    fileName: 'Nepali_English_Permit_Scan_Sample.png',
    formatLabel: 'PNG Scan',
    description: 'Bilingual Devanagari + English table form with official red seal emblem and double frame borders.',
    highlights: ['Nepali + English OCR', 'Border & seal preservation', 'Manual brush test'],
    generate: generateSyntheticBilingualScanPng,
  },
  {
    id: 'sample-pdf',
    title: 'Multi-Page Municipal Permit PDF',
    fileName: 'Civic_Permit_Certificate_Sample.pdf',
    formatLabel: 'Native PDF (2 pp)',
    description: '2-page native text PDF with geometric seal, bordered table, and PDF Info metadata.',
    highlights: ['Native text layer audit', '2-page navigation', 'Flattened sanitized PDF export'],
    generate: generateSyntheticPdf,
  },
  {
    id: 'sample-docx',
    title: 'Grant Review Memorandum DOCX',
    fileName: 'Municipal_Grant_Application_Sample.docx',
    formatLabel: 'Word (.docx)',
    description: 'Native Word document containing a 3-column table, review comments, tracked deletion, and author properties.',
    highlights: ['Comments & tracked changes', 'Native table cell redaction', 'DocProps scrub'],
    generate: generateSyntheticDocx,
  },
  {
    id: 'sample-xlsx',
    title: 'District Budget Ledger XLSX',
    fileName: 'District_Payroll_Budget_Sample.xlsx',
    formatLabel: 'Excel (.xlsx)',
    description: 'Workbook with merged cells, SUM formula, sharedStrings pool, and a veryHidden worksheet.',
    highlights: ['VeryHidden sheet detection', 'SharedStrings wipe', 'Formula preservation'],
    generate: generateSyntheticXlsx,
  },
  {
    id: 'sample-pptx',
    title: 'Infrastructure Briefing PPTX',
    fileName: 'Public_Infrastructure_Brief_Sample.pptx',
    formatLabel: 'PowerPoint (.pptx)',
    description: 'Slide deck with positioned text boxes and confidential presenter speaker notes.',
    highlights: ['Speaker notes scrub', 'Shape layout preservation', 'Native XML export'],
    generate: generateSyntheticPptx,
  },
];
