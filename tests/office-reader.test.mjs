import assert from "node:assert/strict";
import { mkdtempSync, rmSync, writeFileSync, readdirSync } from "node:fs";
import { cpus, tmpdir } from "node:os";
import { chmodSync } from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import test from "node:test";
import { deflateRawSync } from "node:zlib";

const require = createRequire(import.meta.url);
const esbuild = require("esbuild");

const tmpRoot = mkdtempSync(path.join(tmpdir(), "office-reader-test-"));
const cacheDir = path.join(tmpRoot, "cache");
process.env.PASEO_OFFICE_READER_CACHE_DIR = cacheDir;

const bundlePath = path.join(tmpRoot, "server-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/handlers.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: bundlePath,
  external: ["@getpaseo/plugin*"],
});

const toolsBundlePath = path.join(tmpRoot, "tools-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/tools.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: toolsBundlePath,
});

const viewModeBundlePath = path.join(tmpRoot, "view-mode-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("shared/view-mode.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: viewModeBundlePath,
});
const viewMode = await import(viewModeBundlePath);

const pdfBundlePath = path.join(tmpRoot, "pdf-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/pdf-renderer.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: pdfBundlePath,
});

const handlers = await import(bundlePath);
const msComBundlePath = path.join(tmpRoot, "ms-com-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/ms-office-com.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: msComBundlePath,
});

const scrollMathBundlePath = path.join(tmpRoot, "scroll-math-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("client/scroll-math.ts")],
  bundle: true,
  platform: "neutral",
  format: "esm",
  outfile: scrollMathBundlePath,
});

const tools = await import(toolsBundlePath);
const scrollMath = await import(scrollMathBundlePath);
const pdfRenderer = await import(pdfBundlePath);
const msCom = await import(msComBundlePath);

const renderLimitsBundlePath = path.join(tmpRoot, "render-limits-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("shared/render-limits.ts")],
  bundle: true,
  platform: "neutral",
  format: "esm",
  outfile: renderLimitsBundlePath,
});
const renderLimits = await import(renderLimitsBundlePath);

const converterBundlePath = path.join(tmpRoot, "converter-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/converter.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: converterBundlePath,
});
const converter = await import(converterBundlePath);

const zipBundlePath = path.join(tmpRoot, "zip-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/zip.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: zipBundlePath,
});
const excelBundlePath = path.join(tmpRoot, "excel-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/excel-parser.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: excelBundlePath,
});
const fallbackBundlePath = path.join(tmpRoot, "fallback-bundle.mjs");
await esbuild.build({
  entryPoints: [path.resolve("server/fallback-extractor.ts")],
  bundle: true,
  platform: "node",
  format: "esm",
  outfile: fallbackBundlePath,
});

const zipMod = await import(zipBundlePath);
const excelParser = await import(excelBundlePath);
const fallbackExtractor = await import(fallbackBundlePath);

// Minimal pure-Node ZIP builder for synthetic .docx / .pptx / .xlsx fixtures
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function buildZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const [name, content] of entries) {
    const nameBuf = Buffer.from(name, "utf8");
    const raw = Buffer.isBuffer(content) ? content : Buffer.from(content, "utf8");
    const comp = deflateRawSync(raw);
    const crc = crc32(raw);

    const local = Buffer.alloc(30 + nameBuf.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(comp.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    nameBuf.copy(local, 30);

    localParts.push(local, comp);

    const cd = Buffer.alloc(46 + nameBuf.length);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(0x0800, 8);
    cd.writeUInt16LE(8, 10);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(comp.length, 20);
    cd.writeUInt32LE(raw.length, 24);
    cd.writeUInt16LE(nameBuf.length, 28);
    cd.writeUInt32LE(offset, 42);
    nameBuf.copy(cd, 46);

    centralParts.push(cd);
    offset += local.length + comp.length;
  }

  const cdBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);

  return Buffer.concat([...localParts, cdBuf, eocd]);
}

function buildZipWithSpoofedSizes(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const [name, content, spoofedUncompressedSize] of entries) {
    const nameBuf = Buffer.from(name, "utf8");
    const raw = Buffer.isBuffer(content) ? content : Buffer.from(content, "utf8");
    const comp = deflateRawSync(raw);
    const crc = crc32(raw);
    const declaredSize = spoofedUncompressedSize ?? raw.length;

    const local = Buffer.alloc(30 + nameBuf.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(comp.length, 18);
    local.writeUInt32LE(declaredSize, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    nameBuf.copy(local, 30);

    localParts.push(local, comp);

    const cd = Buffer.alloc(46 + nameBuf.length);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(0x0800, 8);
    cd.writeUInt16LE(8, 10);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(comp.length, 20);
    cd.writeUInt32LE(declaredSize, 24);
    cd.writeUInt16LE(nameBuf.length, 28);
    cd.writeUInt32LE(offset, 42);
    nameBuf.copy(cd, 46);

    centralParts.push(cd);
    offset += local.length + comp.length;
  }

  const cdBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);

  return Buffer.concat([...localParts, cdBuf, eocd]);
}

function createSampleDocx(filePath, headingText, bodyText) {
  const zip = buildZip([
    [
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      </Types>`,
    ],
    [
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>`,
    ],
    [
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${headingText}</w:t></w:r></w:p>
          <w:p><w:r><w:t>${bodyText}</w:t></w:r></w:p>
          <w:p><w:r><w:br w:type="page"/></w:r></w:p>
          <w:p><w:r><w:t>Second page content for prefetch test.</w:t></w:r></w:p>
        </w:body>
      </w:document>`,
    ],
  ]);
  writeFileSync(filePath, zip);
}

function createSamplePptx(filePath) {
  const zip = buildZip([
    [
      "ppt/slides/slide1.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <p:cSld><p:spTree><p:sp><p:txBody>
          <a:p><a:r><a:t>Quarter 4 Summary</a:t></a:r></a:p>
          <a:p><a:r><a:t>Revenue grew 28% YoY</a:t></a:r></a:p>
        </p:txBody></p:sp></p:spTree></p:cSld>
      </p:sld>`,
    ],
  ]);
  writeFileSync(filePath, zip);
}

function createSampleXlsx(filePath) {
  const zip = buildZip([
    [
      "xl/workbook.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheets>
          <sheet name="Metrics" sheetId="1" r:id="rId1"/>
          <sheet name="Notes" sheetId="2" r:id="rId2"/>
        </sheets>
      </workbook>`,
    ],
    [
      "xl/_rels/workbook.xml.rels",
      `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
      </Relationships>`,
    ],
    [
      "xl/sharedStrings.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <si><t>Metric</t></si>
        <si><t>Value</t></si>
        <si><t>Latency</t></si>
      </sst>`,
    ],
    [
      "xl/worksheets/sheet1.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cols><col min="1" max="2" width="18"/></cols>
        <sheetData>
          <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
          <row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>12.5</v></c></row>
        </sheetData>
      </worksheet>`,
    ],
    [
      "xl/worksheets/sheet2.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1" t="inlineStr"><is><t>Hello Sheet 2</t></is></c></row>
        </sheetData>
      </worksheet>`,
    ],
  ]);
  writeFileSync(filePath, zip);
}

test.after(() => {
  rmSync(tmpRoot, { recursive: true, force: true });
});

test("1. Native Excel (.xlsx) ZIP+XML parsing & sheet switching", async () => {
  const xlsxPath = path.join(tmpRoot, "sample.xlsx");
  createSampleXlsx(xlsxPath);

  const doc = await handlers.handleOpenDocument({ path: xlsxPath });
  assert.equal(doc.mode, "excel");
  assert.equal(doc.sheets.length, 2);
  assert.equal(doc.sheets[0].name, "Metrics");
  assert.equal(doc.sheetData.rows[0][0], "Metric");
  assert.equal(doc.sheetData.rows[1][0], "Latency");
  assert.equal(doc.sheetData.rows[1][1], "12.5");

  const sheet2 = await handlers.handleGetSheet({
    docId: doc.docId,
    sheetIndex: 1,
    rowOffset: 0,
    rowLimit: 50,
  });
  assert.equal(sheet2.name, "Notes");
  assert.equal(sheet2.rows[0][0], "Hello Sheet 2");
});

test("2. LibreOffice docx->pdf conversion, disk cache hit, pdftoppm render & background prefetch hit", async () => {
  const docxPath = path.join(tmpRoot, "sample.docx");
  createSampleDocx(docxPath, "Office Reader Test", "Inline test paragraph on page 1.");

  const first = await handlers.handleOpenDocument({ path: docxPath });
  assert.equal(first.mode, "pdf");
  assert.equal(first.fallback, false);
  assert.equal(first.cacheHit, false);
  assert.equal(first.pageCount, 2);

  // Verify disk cache file exists
  const cachedFiles = readdirSync(cacheDir).filter((f) => f.endsWith(".pdf"));
  assert.equal(cachedFiles.length >= 1, true);

  // Second open must hit disk cache
  const second = await handlers.handleOpenDocument({ path: docxPath });
  assert.equal(second.mode, "pdf");
  assert.equal(second.cacheHit, true);

  // Render page 1 with prefetch=true
  pdfRenderer.clearPdfPageCache();
  const page1 = await handlers.handleRenderPage({
    docId: second.docId,
    page: 1,
    dpi: 120,
    prefetch: true,
  });
  assert.equal(page1.cacheHit, false);
  assert.equal(typeof first.pdfSizeBytes, "number");
  assert.equal(first.pdfSizeBytes > 0, true);
  assert.equal(
    page1.dataUri.startsWith("data:image/webp;base64,") ||
      page1.dataUri.startsWith("data:image/jpeg;base64,"),
    true,
  );

  // Wait briefly for background prefetch of page 2 to finish
  await new Promise((r) => setTimeout(r, 600));
  const page2 = await handlers.handleRenderPage({
    docId: second.docId,
    page: 2,
    dpi: 120,
    prefetch: false,
  });
  assert.equal(page2.cacheHit, true);

  // Search PDF text
  const search = await handlers.handleSearchPdf({ docId: second.docId, query: "prefetch" });
  assert.equal(search.matches.length >= 1, true);
  assert.equal(search.matches[0].page, 2);
});

test("3. Concurrent LibreOffice isolation (no profile lock crash)", async () => {
  const docxA = path.join(tmpRoot, "concurrentA.docx");
  const docxB = path.join(tmpRoot, "concurrentB.docx");
  createSampleDocx(docxA, "Doc A", "Parallel conversion A.");
  createSampleDocx(docxB, "Doc B", "Parallel conversion B.");

  const [resA, resB] = await Promise.all([
    handlers.handleOpenDocument({ path: docxA }),
    handlers.handleOpenDocument({ path: docxB }),
  ]);

  assert.equal(resA.mode, "pdf");
  assert.equal(resB.mode, "pdf");
  assert.equal(resA.pageCount, 2);
  assert.equal(resB.pageCount, 2);
});

test("5. pdftotext -bbox-layout text layer extraction, valid coordinates & LRU cache", async () => {
  const docxPath = path.join(tmpRoot, "text-layer.docx");
  createSampleDocx(docxPath, "Text Layer Heading", "Selectable words with spaces &amp; entities.");

  const doc = await handlers.handleOpenDocument({ path: docxPath });
  assert.equal(doc.mode, "pdf");

  pdfRenderer.clearPdfTextLayerCache();
  assert.equal(pdfRenderer.getPdfTextLayerCacheSize(), 0);

  const layer1 = await handlers.handleGetPageTextLayer({ docId: doc.docId, page: 1 });
  assert.equal(layer1.page, 1);
  assert.equal(layer1.widthPt > 0, true);
  assert.equal(layer1.heightPt > 0, true);
  assert.equal(layer1.lines.length >= 2, true);

  const allWords = layer1.lines.flatMap((l) => l.words);
  assert.equal(allWords.length >= 6, true);
  const joined = layer1.lines.map((l) => l.words.map((w) => w.text).join(" ")).join("\n");
  assert.match(joined, /Text Layer Heading/);
  assert.match(joined, /Selectable words with spaces & entities\./);

  for (const w of allWords) {
    assert.equal(w.xMin >= 0 && w.xMin <= w.xMax && w.xMax <= layer1.widthPt + 1, true);
    assert.equal(w.yMin >= 0 && w.yMin <= w.yMax && w.yMax <= layer1.heightPt + 1, true);
    assert.equal(w.text.length > 0, true);
  }

  const layer1Cached = await handlers.handleGetPageTextLayer({ docId: doc.docId, page: 1 });
  assert.equal(layer1Cached.lines.length, layer1.lines.length);

  const parsedSample = pdfRenderer.parseBboxLayoutXml(
    "<page width=\"612\" height=\"792\"><line xMin=\"10\" yMin=\"20\" xMax=\"100\" yMax=\"34\"><word xMin=\"10\" yMin=\"20\" xMax=\"50\" yMax=\"34\">A &amp; B</word></line></page>",
    1,
    612,
    792,
  );
  assert.equal(parsedSample.lines[0].words[0].text, "A & B");
});

test("4. Graceful fallback & lightweight preview when soffice is missing/fails", async () => {
  const docxFb = path.join(tmpRoot, "fallback.docx");
  const pptxFb = path.join(tmpRoot, "fallback.pptx");
  createSampleDocx(docxFb, "Fallback Heading", "Fallback body text.");
  createSamplePptx(pptxFb);

  const prevSoffice = process.env.PASEO_OFFICE_READER_SOFFICE;
  process.env.PASEO_OFFICE_READER_SOFFICE = "/nonexistent/soffice-missing";
  tools.resetToolProbeCache();

  try {
    const docxRes = await handlers.handleOpenDocument({ path: docxFb });
    assert.equal(docxRes.mode, "fallback");
    assert.equal(docxRes.fallback, true);
    assert.match(docxRes.fallbackReason, /LibreOffice|soffice/);
    assert.equal(docxRes.sections.some((s) => s.type === "heading" && s.text === "Fallback Heading"), true);
    assert.equal(docxRes.sections.some((s) => s.type === "paragraph" && s.text === "Fallback body text."), true);

    const pptxRes = await handlers.handleOpenDocument({ path: pptxFb });
    assert.equal(pptxRes.mode, "fallback");
    assert.equal(pptxRes.fallback, true);
    assert.equal(pptxRes.sections.some((s) => s.type === "slide" && s.text?.includes("Revenue grew 28% YoY")), true);
  } finally {
    if (prevSoffice === undefined) delete process.env.PASEO_OFFICE_READER_SOFFICE;
    else process.env.PASEO_OFFICE_READER_SOFFICE = prevSoffice;
    tools.resetToolProbeCache();
  }
});


test("6. Cross-platform binary candidate resolution & env overrides", () => {
  assert.deepEqual(tools.getSofficeCandidates("linux", {}), ["soffice"]);
  assert.deepEqual(tools.getSofficeCandidates("darwin", {}), [
    "soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
  ]);
  assert.deepEqual(tools.getSofficeCandidates("win32", {}), [
    "soffice",
    "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
    "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
  ]);
  assert.deepEqual(
    tools.getSofficeCandidates("darwin", { OFFICE_READER_SOFFICE: "/custom/bin/soffice" }),
    ["/custom/bin/soffice"],
  );

  assert.deepEqual(tools.getPopplerCandidates("pdftoppm", "linux", {}), ["pdftoppm"]);
  assert.deepEqual(tools.getPopplerCandidates("pdftoppm", "darwin", {}), [
    "pdftoppm",
    "/opt/homebrew/bin/pdftoppm",
    "/usr/local/bin/pdftoppm",
  ]);
  assert.deepEqual(
    tools.getPopplerCandidates("pdftotext", "darwin", { OFFICE_READER_POPPLER_DIR: "/opt/poppler/bin" }),
    ["/opt/poppler/bin/pdftotext"],
  );
  assert.deepEqual(
    tools.getPopplerCandidates("pdfinfo", "win32", { OFFICE_READER_POPPLER_DIR: "C:\\poppler\\bin" }),
    ["C:\\poppler\\bin\\pdfinfo.exe"],
  );
});

test("7. Windows MS Office COM PowerShell script & non-Windows guard", async () => {
  assert.equal(msCom.getMsOfficeComKind("report.docx"), "word");
  assert.equal(msCom.getMsOfficeComKind("legacy.doc"), "word");
  assert.equal(msCom.getMsOfficeComKind("deck.pptx"), "powerpoint");
  assert.equal(msCom.getMsOfficeComKind("deck.ppt"), "powerpoint");
  assert.equal(msCom.getMsOfficeComKind("sheet.xlsx"), null);

  const wordScript = msCom.buildMsOfficeComScript("word");
  assert.match(wordScript, /Word\.Application/);
  assert.match(wordScript, /ExportAsFixedFormat/);
  assert.match(wordScript, /finally/);
  assert.match(wordScript, /ReleaseComObject/);
  assert.match(wordScript, /\.Quit/);

  const pptScript = msCom.buildMsOfficeComScript("powerpoint");
  assert.match(pptScript, /PowerPoint\.Application/);
  assert.match(pptScript, /SaveAs/);
  assert.match(pptScript, /finally/);
  assert.match(pptScript, /ReleaseComObject/);
  assert.match(pptScript, /\.Quit/);

  if (process.platform !== "win32") {
    const res = await msCom.convertWithMsOfficeCom("a.docx", "a.pdf", 5000);
    assert.equal(res.ok, false);
    assert.match(res.reason, /only available on Windows/);
  }
});


test("8. Cross-platform scroll math: buildPageRects & computeScrollWindow", () => {
  const pages = Array.from({ length: 21 }, (_, idx) => ({
    page: idx + 1,
    displayHeight: 500,
  }));

  // Partial onLayout measurements + fallback estimates
  const measured = new Map([
    [1, { y: 0, height: 540 }],
    [2, { y: 540, height: 540 }],
    [11, { y: 5400, height: 540 }],
  ]);
  const rects = scrollMath.buildPageRects(pages, measured, 10);
  assert.equal(rects.length, 21);
  assert.deepEqual(rects[0], { page: 1, y: 10, height: 540 });
  assert.deepEqual(rects[10], { page: 11, y: 5410, height: 540 });
  assert.equal(rects[2].y, 1090); // fallback continues from page 2 bottom (10 + 540 + 540)

  // Full uniform measurements for 21 pages (each 540px, paddingTop = 10)
  const fullMeasured = new Map(
    pages.map((p) => [p.page, { y: (p.page - 1) * 540, height: 540 }]),
  );
  const fullRects = scrollMath.buildPageRects(pages, fullMeasured, 10);

  // At top / negative iOS overscroll
  const topState = scrollMath.computeScrollWindow(-40, 680, fullRects, 2);
  assert.equal(topState.currentPage, 1);
  assert.equal(topState.visibleRange.min, 1);
  assert.ok(topState.prefetchRange.max >= 4);

  // Scrolled to page 11 on mobile (page 11 is at y = 5410..5950)
  const page11State = scrollMath.computeScrollWindow(5340, 680, fullRects, 2);
  assert.equal(page11State.currentPage, 11);
  assert.equal(page11State.visibleRange.min, 10);
  assert.equal(page11State.visibleRange.max, 12);
  // Buffer [5340 - 680, 5340 + 1360] = [4660, 6700] covers pages 9..13 (plus radius 2 => 8..14)
  assert.ok(page11State.prefetchRange.min <= 9);
  assert.ok(page11State.prefetchRange.max >= 13);

  // Zoomed-in tall page (pageHeight 1400 > viewportHeight 680)
  const tallRects = [
    { page: 1, y: 10, height: 1400 },
    { page: 2, y: 1410, height: 1400 },
    { page: 3, y: 2810, height: 1400 },
  ];
  // Still mostly on page 1 (overlap 410 vs 270)
  assert.equal(scrollMath.computeScrollWindow(1000, 680, tallRects, 2).currentPage, 1);
  // Crossed midpoint onto page 2 (overlap 190 vs 490)
  assert.equal(scrollMath.computeScrollWindow(1220, 680, tallRects, 2).currentPage, 2);

  // Viewport not yet measured fallback
  const unmeasuredState = scrollMath.computeScrollWindow(500, 0, fullRects, 2);
  assert.equal(unmeasuredState.currentPage, 1);
  assert.deepEqual(unmeasuredState.prefetchRange, { min: 1, max: 3 });
});


test("9. Bounded ZIP decompression limits (file size, entry count, entry size, total size, spoofed header bomb)", async () => {
  // 9a. File size limit enforced before reading
  const smallZipPath = path.join(tmpRoot, "limit-file.zip");
  writeFileSync(smallZipPath, buildZip([["a.txt", "hello world".repeat(30)]]));
  assert.throws(
    () => zipMod.openZipFile(smallZipPath, { maxFileBytes: 64 }),
    (err) => err instanceof zipMod.ArchiveLimitError && err.kind === "file_size",
  );

  // 9b. Entry count limit enforced
  const manyEntriesPath = path.join(tmpRoot, "limit-entries.zip");
  writeFileSync(
    manyEntriesPath,
    buildZip([
      ["1.txt", "a"],
      ["2.txt", "b"],
      ["3.txt", "c"],
      ["4.txt", "d"],
    ]),
  );
  assert.throws(
    () => zipMod.openZipFile(manyEntriesPath, { maxEntries: 3 }),
    (err) => err instanceof zipMod.ArchiveLimitError && err.kind === "entry_count",
  );

  // 9c. Single entry size limit enforced even when ZIP header lies about uncompressedSize (maxOutputLength)
  const spoofedBombPath = path.join(tmpRoot, "spoofed-bomb.zip");
  const bombPayload = Buffer.alloc(64 * 1024, 0x41);
  writeFileSync(spoofedBombPath, buildZipWithSpoofedSizes([["bomb.xml", bombPayload, 16]]));
  const bombZip = zipMod.openZipFile(spoofedBombPath, { maxEntryBytes: 1024, maxTotalBytes: 4096 });
  assert.throws(
    () => bombZip.readEntryBuffer("bomb.xml"),
    (err) => err instanceof zipMod.ArchiveLimitError && err.kind === "entry_size",
  );
  assert.equal(bombZip.getExpandedBytes(), 0);

  // 9d. Cumulative document total size limit stops before decompressing remaining entries
  const cumulativePath = path.join(tmpRoot, "cumulative.zip");
  writeFileSync(
    cumulativePath,
    buildZipWithSpoofedSizes([
      ["e1.txt", Buffer.alloc(600, 0x41), 10],
      ["e2.txt", Buffer.alloc(600, 0x42), 10],
      ["e3.txt", Buffer.alloc(600, 0x43), 10],
    ]),
  );
  const cumZip = zipMod.openZipFile(cumulativePath, { maxEntryBytes: 1000, maxTotalBytes: 1300 });
  assert.equal(cumZip.readEntryBuffer("e1.txt").length, 600);
  assert.equal(cumZip.readEntryBuffer("e2.txt").length, 600);
  assert.throws(
    () => cumZip.readEntryBuffer("e3.txt"),
    (err) => err instanceof zipMod.ArchiveLimitError && err.kind === "total_size",
  );
  assert.equal(cumZip.getExpandedBytes(), 1200);
});

test("10. Excel, Word, and PowerPoint paths return clean preview error on ZIP limit exceedance", async () => {
  // 10a. Custom limits on parseXlsxWorkbook & extractFallbackPreview
  const sampleXlsx = path.join(tmpRoot, "limit-sample.xlsx");
  createSampleXlsx(sampleXlsx);
  await assert.rejects(
    () => excelParser.parseXlsxWorkbook(sampleXlsx, { maxEntryBytes: 50 }),
    (err) => err?.name === "ArchiveLimitError" && err?.kind === "entry_size",
  );

  const sampleDocx = path.join(tmpRoot, "limit-sample.docx");
  createSampleDocx(sampleDocx, "Title", "Body ".repeat(100));
  const docxFb = await fallbackExtractor.extractFallbackPreview(sampleDocx, "docx", { maxTotalBytes: 100 });
  assert.equal(docxFb.sections[0].type, "note");
  assert.match(docxFb.sections[0].text, /安全解析上限/);
  assert.ok(docxFb.limitError);

  const samplePptx = path.join(tmpRoot, "limit-sample.pptx");
  createSamplePptx(samplePptx);
  const pptxFb = await fallbackExtractor.extractFallbackPreview(samplePptx, "pptx", { maxEntryBytes: 50 });
  assert.equal(pptxFb.sections[0].type, "note");
  assert.match(pptxFb.sections[0].text, /安全解析上限/);
  assert.ok(pptxFb.limitError);

  // 10b. End-to-end handleOpenDocument with real >20 MiB spoofed-header .xlsx ZIP bomb (~21 KiB on disk)
  const bombXlsxPath = path.join(tmpRoot, "bomb.xlsx");
  const hugeXml = `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>${"A".repeat(21 * 1024 * 1024)}</t></si></sst>`;
  const bombXlsxBuf = buildZipWithSpoofedSizes([
    [
      "xl/workbook.xml",
      `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="S1" sheetId="1"/></sheets></workbook>`,
      undefined,
    ],
    ["xl/sharedStrings.xml", hugeXml, 32],
  ]);
  writeFileSync(bombXlsxPath, bombXlsxBuf);

  const xlsxRes = await handlers.handleOpenDocument({ path: bombXlsxPath });
  assert.equal(xlsxRes.mode, "fallback");
  assert.equal(xlsxRes.fallback, true);
  assert.match(xlsxRes.fallbackReason, /安全解析上限/);
  assert.equal(xlsxRes.sections[0].type, "note");
  assert.match(xlsxRes.sections[0].text, /20\.0 MiB|上限/);

  // 10c. End-to-end handleOpenDocument with >20 MiB spoofed-header .docx & .pptx fallback bombs
  const bombDocxPath = path.join(tmpRoot, "bomb.docx");
  writeFileSync(
    bombDocxPath,
    buildZipWithSpoofedSizes([
      ["word/document.xml", `<w:document><w:body><w:p><w:r><w:t>${"B".repeat(21 * 1024 * 1024)}</w:t></w:r></w:p></w:body></w:document>`, 32],
    ]),
  );
  const bombPptxPath = path.join(tmpRoot, "bomb.pptx");
  writeFileSync(
    bombPptxPath,
    buildZipWithSpoofedSizes([
      ["ppt/slides/slide1.xml", `<p:sld><a:p><a:r><a:t>${"C".repeat(21 * 1024 * 1024)}</a:t></a:r></a:p></p:sld>`, 32],
    ]),
  );

  const prevSoffice = process.env.PASEO_OFFICE_READER_SOFFICE;
  process.env.PASEO_OFFICE_READER_SOFFICE = "/nonexistent/soffice-missing";
  tools.resetToolProbeCache();
  try {
    const docxRes = await handlers.handleOpenDocument({ path: bombDocxPath });
    assert.equal(docxRes.mode, "fallback");
    assert.equal(docxRes.fallback, true);
    assert.match(docxRes.fallbackReason, /安全解析上限/);
    assert.equal(docxRes.sections[0].type, "note");
    assert.match(docxRes.sections[0].text, /安全解析上限/);

    const pptxRes = await handlers.handleOpenDocument({ path: bombPptxPath });
    assert.equal(pptxRes.mode, "fallback");
    assert.equal(pptxRes.fallback, true);
    assert.match(pptxRes.fallbackReason, /安全解析上限/);
    assert.equal(pptxRes.sections[0].type, "note");
    assert.match(pptxRes.sections[0].text, /安全解析上限/);
  } finally {
    if (prevSoffice === undefined) delete process.env.PASEO_OFFICE_READER_SOFFICE;
    else process.env.PASEO_OFFICE_READER_SOFFICE = prevSoffice;
    tools.resetToolProbeCache();
  }
});

test("11. Dynamic DPI calculation, JPEG quality & client render request scheduler", async () => {
  // Mobile portrait (compact / <= 480px): base 96..108, scales with zoom, capped at 220
  const mobile360 = scrollMath.computeTargetDpi(360, 1.0, true);
  assert.equal(mobile360 >= 96 && mobile360 <= 108, true, `expected 96..108, got ${mobile360}`);
  const mobile480 = scrollMath.computeTargetDpi(480, 1.0, false);
  assert.equal(mobile480 >= 96 && mobile480 <= 108, true, `expected 96..108, got ${mobile480}`);

  // Desktop (> 480px, non-compact): base 132..144, capped at 220 at 200% zoom
  const desktop520 = scrollMath.computeTargetDpi(520, 1.0, false);
  assert.equal(desktop520 >= 132 && desktop520 <= 144, true, `expected 132..144, got ${desktop520}`);
  const desktop860 = scrollMath.computeTargetDpi(860, 1.0, false);
  assert.equal(desktop860 >= 132 && desktop860 <= 144, true, `expected 132..144, got ${desktop860}`);
  const desktopZoom2x = scrollMath.computeTargetDpi(860, 2.0, false);
  assert.equal(desktopZoom2x, 220);

  // JPEG quality tuning: 78 normally, 82 for high-DPI >= 180
  assert.equal(pdfRenderer.jpegQualityForDpi(100), 78);
  assert.equal(pdfRenderer.jpegQualityForDpi(144), 78);
  assert.equal(pdfRenderer.jpegQualityForDpi(180), 82);
  assert.equal(pdfRenderer.jpegQualityForDpi(220), 82);

  // Client render scheduler: max 3 concurrent, priority 0 ahead of priority 1, cancel unstarted
  const scheduler = scrollMath.createRenderRequestScheduler(3);
  let active = 0;
  let peakActive = 0;
  const startedOrder = [];
  const resolvers = new Map();

  const makeTask = (name, priority) =>
    scheduler.schedule(name, priority, () => {
      active++;
      peakActive = Math.max(peakActive, active);
      startedOrder.push(name);
      return new Promise((resolve) => {
        resolvers.set(name, () => {
          active--;
          resolve(name);
        });
      });
    });

  // Fill 3 active slots
  const t1 = makeTask("t1", 1);
  const t2 = makeTask("t2", 1);
  const t3 = makeTask("t3", 1);
  // Queue low-priority tasks + 1 cancelled + 1 high-priority task
  const t4 = makeTask("t4-low", 1);
  const t5 = makeTask("t5-cancelled", 1);
  const t6 = makeTask("t6-high", 0);

  assert.equal(scheduler.getStats().active, 3);
  assert.equal(scheduler.getStats().queued, 3);

  // Cancel t5 before it starts
  t5.cancel();
  await assert.rejects(() => t5.promise, /Cancelled render request/);
  assert.equal(scheduler.getStats().queued, 2);

  // Finish t1..t3 -> t6-high must start before t4-low
  resolvers.get("t1")();
  resolvers.get("t2")();
  resolvers.get("t3")();
  await Promise.all([t1.promise, t2.promise, t3.promise]);
  await new Promise((r) => setTimeout(r, 10));

  assert.equal(peakActive <= 3, true);
  assert.equal(startedOrder[3], "t6-high");
  assert.equal(startedOrder[4], "t4-low");

  resolvers.get("t6-high")();
  resolvers.get("t4-low")();
  await Promise.all([t6.promise, t4.promise]);
});

test("12. Server render queue: 4-way concurrency, priority preemption & stale prefetch trimming", async () => {
  const expectedMax = Math.min(4, Math.max(2, cpus().length));
  assert.equal(pdfRenderer.MAX_CONCURRENT_RENDERS, expectedMax);
  assert.equal(pdfRenderer.MAX_QUEUED_PREFETCH_JOBS, 6);

  // Mock slow pdftoppm script so we can deterministically inspect the queue
  const mockPdftoppm = path.join(tmpRoot, "mock-pdftoppm.sh");
  writeFileSync(
    mockPdftoppm,
    "#!/usr/bin/env bash\nsleep 0.25\nprintf \xff\xd8\xff\xd9\n",
  );
  chmodSync(mockPdftoppm, 0o755);

  const prevPdftoppm = process.env.PASEO_OFFICE_READER_PDFTOPPM;
  process.env.PASEO_OFFICE_READER_PDFTOPPM = mockPdftoppm;
  tools.resetToolProbeCache();
  pdfRenderer.clearPdfPageCache();

  try {
    const pages = Array.from({ length: 20 }, (_, i) => ({
      page: i + 1,
      widthPt: 595.28,
      heightPt: 841.89,
    }));
    const docKey = "queue-test-doc";
    const fakePdf = path.join(tmpRoot, "queue-test.pdf");

    // Occupy all active worker slots (MAX_CONCURRENT_RENDERS)
    const activePromises = [];
    for (let p = 1; p <= expectedMax; p++) {
      activePromises.push(pdfRenderer.renderPdfPage(docKey, fakePdf, pages, p, 104, false));
    }

    // Enqueue 9 prefetch jobs across pages 6, 10, 14 -> should be trimmed to <= 6
    pdfRenderer.schedulePrefetch(docKey, fakePdf, pages, 6, 104);  // queues 7, 8, 5
    pdfRenderer.schedulePrefetch(docKey, fakePdf, pages, 10, 104); // queues 11, 12, 9
    pdfRenderer.schedulePrefetch(docKey, fakePdf, pages, 14, 104); // queues 15, 16, 13

    // Enqueue a high-priority interactive render for page 20 -> must jump ahead of all prefetch jobs
    const highPromise = pdfRenderer.renderPdfPage(docKey, fakePdf, pages, 20, 104, false);

    const snap = pdfRenderer.getRenderQueueSnapshot();
    assert.equal(snap.activeWorkers, expectedMax);
    assert.equal(snap.queuedHighCount, 1);
    assert.equal(snap.queuedKeys[0], `${docKey}|20|104`);
    assert.equal(snap.queuedPrefetchCount <= 6, true, `expected <= 6 prefetch jobs, got ${snap.queuedPrefetchCount}`);

    const highRes = await highPromise;
    assert.equal(highRes.page, 20);
    await Promise.allSettled(activePromises);
    // Allow remaining queued mock renders to drain cleanly before restoring env
    await new Promise((r) => setTimeout(r, 800));
  } finally {
    if (prevPdftoppm === undefined) delete process.env.PASEO_OFFICE_READER_PDFTOPPM;
    else process.env.PASEO_OFFICE_READER_PDFTOPPM = prevPdftoppm;
    tools.resetToolProbeCache();
    pdfRenderer.clearPdfPageCache();
  }
});


test("13. Initial parallel warmup (pages 1..4) & 4-way client render scheduler", async () => {
  const mockPdftoppm = path.join(tmpRoot, "mock-pdftoppm-warmup.sh");
  writeFileSync(
    mockPdftoppm,
    "#!/usr/bin/env bash\nsleep 0.05\nprintf \xff\xd8\xff\xd9\n",
  );
  chmodSync(mockPdftoppm, 0o755);

  const prevPdftoppm = process.env.PASEO_OFFICE_READER_PDFTOPPM;
  process.env.PASEO_OFFICE_READER_PDFTOPPM = mockPdftoppm;
  tools.resetToolProbeCache();
  pdfRenderer.clearPdfPageCache();

  try {
    const pages = Array.from({ length: 6 }, (_, i) => ({
      page: i + 1,
      widthPt: 595.28,
      heightPt: 841.89,
    }));
    const docKey = "warmup-test-doc";
    const fakePdf = path.join(tmpRoot, "warmup-test.pdf");

    // Non-blocking warmup of first 4 pages at default DPI 144
    pdfRenderer.scheduleInitialWarmup(docKey, fakePdf, pages);
    await new Promise((r) => setTimeout(r, 350));

    for (let pNum = 1; pNum <= 4; pNum++) {
      const res = await pdfRenderer.renderPdfPage(docKey, fakePdf, pages, pNum, 144, false);
      assert.equal(res.cacheHit, true, `expected page ${pNum} to be warmed up in cache`);
    }
    const page5 = await pdfRenderer.renderPdfPage(docKey, fakePdf, pages, 5, 144, false);
    assert.equal(page5.cacheHit, false);
  } finally {
    if (prevPdftoppm === undefined) delete process.env.PASEO_OFFICE_READER_PDFTOPPM;
    else process.env.PASEO_OFFICE_READER_PDFTOPPM = prevPdftoppm;
    tools.resetToolProbeCache();
    pdfRenderer.clearPdfPageCache();
  }

  // 4-way client scheduler: priority 0 preempts 1 and 2
  const scheduler4 = scrollMath.createRenderRequestScheduler(4);
  assert.equal(scheduler4.getStats().maxConcurrent, 4);
  const order = [];
  const resolvers = new Map();
  const make = (name, prio) =>
    scheduler4.schedule(name, prio, () => {
      order.push(name);
      return new Promise((resolve) => resolvers.set(name, resolve));
    });

  const a1 = make("a1", 2);
  const a2 = make("a2", 2);
  const a3 = make("a3", 2);
  const a4 = make("a4", 2);
  const bLow = make("b-low", 2);
  const bMed = make("b-med", 1);
  const bHigh = make("b-high", 0);

  assert.equal(scheduler4.getStats().active, 4);
  assert.equal(scheduler4.getStats().queued, 3);

  resolvers.get("a1")("ok");
  resolvers.get("a2")("ok");
  resolvers.get("a3")("ok");
  resolvers.get("a4")("ok");
  await Promise.all([a1.promise, a2.promise, a3.promise, a4.promise]);
  await new Promise((r) => setTimeout(r, 10));

  assert.equal(order[4], "b-high");
  assert.equal(order[5], "b-med");
  assert.equal(order[6], "b-low");

  resolvers.get("b-high")("ok");
  resolvers.get("b-med")("ok");
  resolvers.get("b-low")("ok");
  await Promise.all([bHigh.promise, bMed.promise, bLow.promise]);
});


test("14. Dual-track routing pure function resolveViewMode (platform x format x 5 MiB x manual toggle)", () => {
  const MAX = viewMode.VECTOR_PDF_MAX_BYTES;
  assert.equal(MAX, 5 * 1024 * 1024);

  // A1: Native PDF <= 5 MiB on iOS/Web/Desktop with file.url() -> vector (file-url)
  for (const platform of ["web", "ios", "macos", "windows"]) {
    const dec = viewMode.resolveViewMode({
      sourceFormat: "pdf",
      pdfSizeBytes: MAX,
      platform,
      hasFileUrl: true,
      supportsBlobUrl: platform === "web",
    });
    assert.equal(dec.mode, "vector");
    assert.equal(dec.canUseVector, true);
    assert.equal(dec.vectorSource, "file-url");
  }

  // A1 fallback on web when file.url() unavailable -> blob-rpc
  const webNoFileUrl = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: 1024,
    platform: "web",
    hasFileUrl: false,
    supportsBlobUrl: true,
  });
  assert.equal(webNoFileUrl.mode, "vector");
  assert.equal(webNoFileUrl.vectorSource, "blob-rpc");

  // A2: Office docx/pptx <= 5 MiB on web -> vector (blob-rpc)
  const webDocx = viewMode.resolveViewMode({
    sourceFormat: "docx",
    pdfSizeBytes: 250_000,
    platform: "web",
    hasFileUrl: true,
    supportsBlobUrl: true,
  });
  assert.equal(webDocx.mode, "vector");
  assert.equal(webDocx.vectorSource, "blob-rpc");

  // iPad/iOS viewing Office docx/pptx -> Track B paged (DocumentFrame RN does not take blob:)
  const iosDocx = viewMode.resolveViewMode({
    sourceFormat: "docx",
    pdfSizeBytes: 250_000,
    platform: "ios",
    hasFileUrl: true,
    supportsBlobUrl: false,
  });
  assert.equal(iosDocx.mode, "paged");
  assert.equal(iosDocx.canUseVector, false);

  // Android -> always Track B paged
  const androidPdf = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: 100_000,
    platform: "android",
    hasFileUrl: true,
    supportsBlobUrl: false,
  });
  assert.equal(androidPdf.mode, "paged");
  assert.equal(androidPdf.canUseVector, false);

  // Over 5 MiB -> always Track B paged
  const hugePdf = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: MAX + 1,
    platform: "web",
    hasFileUrl: true,
    supportsBlobUrl: true,
  });
  assert.equal(hugePdf.mode, "paged");
  assert.equal(hugePdf.canUseVector, false);

  // Manual toggle to paged keeps canUseVector=true
  const manualPaged = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: 100_000,
    platform: "web",
    hasFileUrl: true,
    supportsBlobUrl: true,
    preferredMode: "paged",
  });
  assert.equal(manualPaged.mode, "paged");
  assert.equal(manualPaged.canUseVector, true);

  // Vector failure auto-fallback
  const failed = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: 100_000,
    platform: "web",
    hasFileUrl: true,
    supportsBlobUrl: true,
    vectorFailed: true,
  });
  assert.equal(failed.mode, "paged");
  assert.equal(failed.canUseVector, false);
});

test("15. getDocumentPdf RPC: returns <=5 MiB PDF, rejects >5 MiB PDF, rejects non-PDF/unknown docId", async () => {
  const docxPath = path.join(tmpRoot, "vector-rpc.docx");
  createSampleDocx(docxPath, "Vector RPC Test", "Small PDF for blob RPC.");
  const opened = await handlers.handleOpenDocument({ path: docxPath });
  assert.equal(opened.mode, "pdf");

  const pdfRes = await handlers.handleGetDocumentPdf({ docId: opened.docId });
  assert.equal(pdfRes.mimeType, "application/pdf");
  assert.equal(pdfRes.sizeBytes, opened.pdfSizeBytes);
  const decoded = Buffer.from(pdfRes.base64, "base64");
  assert.equal(decoded.subarray(0, 4).toString("ascii"), "%PDF");

  // Unregistered docId must be rejected (no arbitrary path access)
  await assert.rejects(
    () => handlers.handleGetDocumentPdf({ docId: "nonexistent-doc-id" }),
    /文档会话已过期或不存在/,
  );

  // Non-PDF (Excel) docId must be rejected
  const xlsxPath = path.join(tmpRoot, "vector-reject.xlsx");
  createSampleXlsx(xlsxPath);
  const openedXlsx = await handlers.handleOpenDocument({ path: xlsxPath });
  assert.equal(openedXlsx.mode, "excel");
  await assert.rejects(
    () => handlers.handleGetDocumentPdf({ docId: openedXlsx.docId }),
    /不是 PDF 渲染模式/,
  );

  // Over 5 MiB PDF must be rejected before reading into memory
  const oversizedPdf = path.join(tmpRoot, "oversized.pdf");
  const bigBuf = Buffer.alloc(viewMode.VECTOR_PDF_MAX_BYTES + 1024, 0x20);
  Buffer.from("%PDF-1.4\n1 0 obj\n<<>>\nendobj\ntrailer\n<<>>\n%%EOF\n").copy(bigBuf, 0);
  // Use a real cached PDF header+body padded over 5 MiB so pdfinfo accepts it
  const realCached = readdirSync(cacheDir).find((f) => f.endsWith(".pdf"));
  assert.ok(realCached, "expected a cached pdf");
  const { readFileSync } = await import("node:fs");
  const realBytes = readFileSync(path.join(cacheDir, realCached));
  const padded = Buffer.concat([realBytes, Buffer.alloc(viewMode.VECTOR_PDF_MAX_BYTES + 1024 - realBytes.length, 0x0a)]);
  writeFileSync(oversizedPdf, padded);

  const openedBig = await handlers.handleOpenDocument({ path: oversizedPdf });
  assert.equal(openedBig.mode, "pdf");
  assert.equal(openedBig.pdfSizeBytes > viewMode.VECTOR_PDF_MAX_BYTES, true);
  await assert.rejects(
    () => handlers.handleGetDocumentPdf({ docId: openedBig.docId }),
    /超出矢量直传上限/,
  );
});

test("16. WebP rendering & seamless JPEG fallback + empty search guard", async () => {
  const docxPath = path.join(tmpRoot, "webp-fallback.docx");
  createSampleDocx(docxPath, "WebP Test", "Testing WebP and JPEG fallback.");
  const opened = await handlers.handleOpenDocument({ path: docxPath });
  assert.equal(opened.mode, "pdf");

  const prevCwebp = process.env.PASEO_OFFICE_READER_CWEBP;
  try {
    // 1) With cwebp disabled -> seamless JPEG fallback
    process.env.PASEO_OFFICE_READER_CWEBP = "none";
    const jpgRes = await handlers.handleRenderPage({
      docId: opened.docId,
      page: 1,
      dpi: 96,
      prefetch: false,
    });
    assert.equal(jpgRes.dataUri.startsWith("data:image/jpeg;base64,"), true);

    // 2) With failing cwebp binary -> runtime fallback to JPEG
    const badCwebp = path.join(tmpRoot, "bad-cwebp.sh");
    writeFileSync(badCwebp, "#!/bin/sh\nexit 1\n");
    chmodSync(badCwebp, 0o755);
    process.env.PASEO_OFFICE_READER_CWEBP = badCwebp;
    const jpgFallbackRes = await handlers.handleRenderPage({
      docId: opened.docId,
      page: 2,
      dpi: 96,
      prefetch: false,
    });
    assert.equal(jpgFallbackRes.dataUri.startsWith("data:image/jpeg;base64,"), true);

    // 3) Empty search query guard (no infinite loop)
    const emptySearch = await handlers.handleSearchPdf({ docId: opened.docId, query: "" });
    assert.equal(emptySearch.totalMatches, 0);
    assert.deepEqual(emptySearch.matches, []);
  } finally {
    if (prevCwebp === undefined) delete process.env.PASEO_OFFICE_READER_CWEBP;
    else process.env.PASEO_OFFICE_READER_CWEBP = prevCwebp;
  }
});

test("17. computeZoomAnchoredScrollOffset keeps viewport center anchored on zoom in/out and boundaries", () => {
  const pages1x = Array.from({ length: 10 }, (_, i) => ({ page: i + 1, displayHeight: 1000 }));
  const pages2x = Array.from({ length: 10 }, (_, i) => ({ page: i + 1, displayHeight: 2000 }));
  const oldRects = scrollMath.buildPageRects(pages1x, new Map(), 20);
  const newRects = scrollMath.buildPageRects(pages2x, new Map(), 20);
  const viewportHeight = 800;

  // Center on page 5 middle: oldRect[4] is page 5
  const p5Old = oldRects[4];
  const oldOffset = p5Old.y + p5Old.height * 0.5 - viewportHeight / 2;
  const zoomedInOffset = scrollMath.computeZoomAnchoredScrollOffset({
    oldRects,
    newRects,
    oldOffset,
    viewportHeight,
    contentPaddingBottom: 20,
  });

  // After 2x zoom, viewport center must still land at ~0.5 of page 5
  const p5New = newRects[4];
  const newCenterY = zoomedInOffset + viewportHeight / 2;
  const newRatio = (newCenterY - p5New.y) / p5New.height;
  assert.ok(Math.abs(newRatio - 0.5) < 0.01, `Expected ratio ~0.5, got ${newRatio}`);

  // Zoom back out from zoomedInOffset -> restores oldOffset
  const zoomedOutOffset = scrollMath.computeZoomAnchoredScrollOffset({
    oldRects: newRects,
    newRects: oldRects,
    oldOffset: zoomedInOffset,
    viewportHeight,
    contentPaddingBottom: 20,
  });
  assert.ok(Math.abs(zoomedOutOffset - oldOffset) < 2, `Expected ~${oldOffset}, got ${zoomedOutOffset}`);

  // Top boundary clamp (>= 0)
  const topOffset = scrollMath.computeZoomAnchoredScrollOffset({
    oldRects,
    newRects,
    oldOffset: 0,
    viewportHeight,
    contentPaddingBottom: 20,
  });
  assert.ok(topOffset >= 0);

  // Bottom boundary clamp (<= maxScroll)
  const oldLast = oldRects[oldRects.length - 1];
  const oldMax = oldLast.y + oldLast.height + 20 - viewportHeight;
  const bottomOffset = scrollMath.computeZoomAnchoredScrollOffset({
    oldRects,
    newRects,
    oldOffset: oldMax,
    viewportHeight,
    contentPaddingBottom: 20,
  });
  const newLast = newRects[newRects.length - 1];
  const newMax = newLast.y + newLast.height + 20 - viewportHeight;
  assert.ok(bottomOffset <= newMax + 0.01 && bottomOffset > oldMax);
});

test("18. Pinch & trackpad wheel zoom math clamps to [0.5, 3.0]", () => {
  assert.equal(scrollMath.computePinchZoom(1.0, 100, 150), 1.5);
  assert.equal(scrollMath.computePinchZoom(2.0, 100, 200), 3.0); // clamped at MAX_ZOOM=3.0
  assert.equal(scrollMath.computePinchZoom(0.75, 100, 40), 0.5); // clamped at MIN_ZOOM=0.5
  assert.equal(scrollMath.computePinchZoom(1.25, 0, 100), 1.25); // invalid distance guard

  // Negative deltaY (pinch out on trackpad) zooms in; positive deltaY zooms out
  assert.ok(scrollMath.computeWheelZoom(1.0, -40) > 1.0);
  assert.ok(scrollMath.computeWheelZoom(1.0, 40) < 1.0);
  assert.equal(scrollMath.computeWheelZoom(3.0, -80), 3.0);
  assert.equal(scrollMath.computeWheelZoom(0.5, 80), 0.5);
});

test("19. Manual vector mode supports Word/PPT/PDF up to 25 MiB across platforms + allowLarge RPC", async () => {
  const AUTO_MAX = viewMode.VECTOR_PDF_MAX_BYTES;
  const MANUAL_MAX = viewMode.MANUAL_VECTOR_PDF_MAX_BYTES;
  assert.equal(AUTO_MAX, 5 * 1024 * 1024);
  assert.equal(MANUAL_MAX, 25 * 1024 * 1024);

  // 10 MiB PDF: auto -> paged, manual vector -> vector (file-url / blob-rpc)
  const auto10m = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: 10 * 1024 * 1024,
    platform: "web",
    hasFileUrl: true,
    supportsBlobUrl: true,
    preferredMode: "auto",
  });
  assert.equal(auto10m.mode, "paged");
  assert.equal(auto10m.canForceVector, true);

  const manual10m = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: 10 * 1024 * 1024,
    platform: "web",
    hasFileUrl: true,
    supportsBlobUrl: true,
    preferredMode: "vector",
  });
  assert.equal(manual10m.mode, "vector");
  assert.equal(manual10m.vectorSource, "file-url");

  // iPad App viewing Word/PPT: auto stays paged, manual vector -> file-url (QuickLook), never data-uri-rpc
  for (const fmt of ["docx", "pptx"]) {
    const iosAuto = viewMode.resolveViewMode({
      sourceFormat: fmt,
      pdfSizeBytes: 2 * 1024 * 1024,
      platform: "ios",
      hasFileUrl: true,
      supportsBlobUrl: false,
      preferredMode: "auto",
    });
    assert.equal(iosAuto.mode, "paged");
    assert.equal(iosAuto.canForceVector, true);

    const iosManual = viewMode.resolveViewMode({
      sourceFormat: fmt,
      pdfSizeBytes: 8 * 1024 * 1024,
      platform: "ios",
      hasFileUrl: true,
      supportsBlobUrl: false,
      preferredMode: "vector",
    });
    assert.equal(iosManual.mode, "vector");
    assert.equal(iosManual.vectorSource, "file-url");

    const iosManualNoUrl = viewMode.resolveViewMode({
      sourceFormat: fmt,
      pdfSizeBytes: 8 * 1024 * 1024,
      platform: "ios",
      hasFileUrl: false,
      supportsBlobUrl: false,
      preferredMode: "vector",
    });
    assert.equal(iosManualNoUrl.mode, "paged");
    assert.equal(iosManualNoUrl.canForceVector, false);
    assert.equal(iosManualNoUrl.vectorSource, null);
  }

  // Android -> never allows manual vector (canForceVector = false, falls back to paged)
  for (const fmt of ["pdf", "docx", "pptx"]) {
    const androidManual = viewMode.resolveViewMode({
      sourceFormat: fmt,
      pdfSizeBytes: 1024 * 1024,
      platform: "android",
      hasFileUrl: true,
      supportsBlobUrl: false,
      preferredMode: "vector",
    });
    assert.equal(androidManual.mode, "paged");
    assert.equal(androidManual.canForceVector, false);
    assert.equal(androidManual.vectorSource, null);
  }

  // Invariant: data-uri-rpc is completely removed across all platform x format x preferredMode combos
  for (const platform of ["web", "ios", "android", "macos", "windows"]) {
    for (const sourceFormat of ["pdf", "docx", "pptx"]) {
      for (const preferredMode of ["auto", "vector", "paged"]) {
        for (const hasFileUrl of [true, false]) {
          for (const supportsBlobUrl of [true, false]) {
            const dec = viewMode.resolveViewMode({
              sourceFormat,
              pdfSizeBytes: 2 * 1024 * 1024,
              platform,
              hasFileUrl,
              supportsBlobUrl,
              preferredMode,
            });
            assert.notEqual(dec.vectorSource, "data-uri-rpc");
          }
        }
      }
    }
  }

  // Over 25 MiB -> rejected even in manual vector mode
  const manual26m = viewMode.resolveViewMode({
    sourceFormat: "pdf",
    pdfSizeBytes: MANUAL_MAX + 1,
    platform: "web",
    hasFileUrl: true,
    supportsBlobUrl: true,
    preferredMode: "vector",
  });
  assert.equal(manual26m.mode, "paged");
  assert.equal(manual26m.canForceVector, false);

  // Server handleGetDocumentPdf with allowLarge=true accepts 6 MiB PDF, rejects > 25 MiB
  const { readFileSync } = await import("node:fs");
  const realCached = readdirSync(cacheDir).find((f) => f.endsWith(".pdf"));
  assert.ok(realCached);
  const realBytes = readFileSync(path.join(cacheDir, realCached));
  const sixMibPdf = path.join(tmpRoot, "six-mib.pdf");
  const padded6m = Buffer.concat([realBytes, Buffer.alloc(6 * 1024 * 1024 - realBytes.length, 0x0a)]);
  writeFileSync(sixMibPdf, padded6m);

  const opened6m = await handlers.handleOpenDocument({ path: sixMibPdf });
  assert.equal(opened6m.mode, "pdf");
  await assert.rejects(
    () => handlers.handleGetDocumentPdf({ docId: opened6m.docId }),
    /超出矢量直传上限/,
  );
  const largeRes = await handlers.handleGetDocumentPdf({ docId: opened6m.docId, allowLarge: true });
  assert.equal(largeRes.mimeType, "application/pdf");
  assert.equal(largeRes.sizeBytes, padded6m.length);
});


test("20. Dual pixel caps computeSafeRenderDpi protects large-format maps & skinny pages without hurting A4", () => {
  // Normal A4 (595.28 x 841.89 pt) at 144 DPI desktop -> unaffected (144 DPI)
  const a4Dpi = renderLimits.computeSafeRenderDpi({
    widthPt: 595.28,
    heightPt: 841.89,
    requestedDpi: 144,
    ...renderLimits.DESKTOP_STAGE2_LIMITS,
  });
  assert.equal(a4Dpi, 144);

  // 825x550mm board-game map (2338.58 x 1559.06 pt) -> capped to 29 DPI preview, 63 mobile, 73 desktop
  const mapPreviewDpi = renderLimits.computeSafeRenderDpi({
    widthPt: 2338.58,
    heightPt: 1559.06,
    requestedDpi: 54,
    ...renderLimits.PREVIEW_LIMITS,
  });
  assert.equal(mapPreviewDpi, 29);

  const mapMobileDpi = renderLimits.computeSafeRenderDpi({
    widthPt: 2338.58,
    heightPt: 1559.06,
    requestedDpi: 180,
    ...renderLimits.MOBILE_STAGE2_LIMITS,
  });
  assert.equal(mapMobileDpi, 63);

  const mapDesktopDpi = renderLimits.computeSafeRenderDpi({
    widthPt: 2338.58,
    heightPt: 1559.06,
    requestedDpi: 220,
    ...renderLimits.DESKTOP_STAGE2_LIMITS,
  });
  assert.equal(mapDesktopDpi, 73);

  // Ultra-tall skinny banner (200 x 4000 pt) -> single-side capped at maxDimPx
  const skinnyDpi = renderLimits.computeSafeRenderDpi({
    widthPt: 200,
    heightPt: 4000,
    requestedDpi: 150,
    ...renderLimits.DESKTOP_STAGE2_LIMITS,
  });
  assert.ok(skinnyDpi <= Math.floor(2400 / (4000 / 72)));
  assert.ok(Math.round((4000 / 72) * skinnyDpi) <= 2400);

  // scroll-math integration with pageDim
  assert.equal(scrollMath.computeTargetDpi(860, 1.0, false, { widthPt: 2338.58, heightPt: 1559.06 }), 73);
  assert.equal(scrollMath.computePreviewDpi({ widthPt: 2338.58, heightPt: 1559.06 }), 29);
});

test("21. handleRenderPageRegion crops & renders synthetic large-format PDF within region pixel caps", async () => {
  const bigPdfPath = path.join(tmpRoot, "synthetic-825x550.pdf");
  const pdfContent = `%PDF-1.4
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj
3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 2338.58 1559.06] >> endobj
xref
0 4
0000000000 65535 f 
0000000009 00000 n 
0000000058 00000 n 
0000000115 00000 n 
trailer << /Size 4 /Root 1 0 R >>
startxref
198
%%EOF
`;
  writeFileSync(bigPdfPath, pdfContent, "utf8");

  const opened = await handlers.handleOpenDocument({ path: bigPdfPath });
  assert.equal(opened.mode, "pdf");

  // Full page render on server is capped to <= 73 DPI
  const fullPage = await handlers.handleRenderPage({
    docId: opened.docId,
    page: 1,
    dpi: 220,
    prefetch: false,
  });
  assert.ok(fullPage.dpi <= 73);

  // Region render on center 1/9th at targetWidthPx=1400
  const region = await handlers.handleRenderPageRegion({
    docId: opened.docId,
    page: 1,
    xNorm: 0.33,
    yNorm: 0.33,
    wNorm: 0.34,
    hNorm: 0.34,
    targetWidthPx: 1400,
  });
  assert.ok(region.dataUrl.startsWith("data:image/webp;base64,") || region.dataUrl.startsWith("data:image/jpeg;base64,"));
  assert.ok(region.width <= 1600 && region.height <= 1600);
  assert.ok(region.width * region.height <= 2_000_000);
  assert.ok(region.dpi > fullPage.dpi);
  assert.ok(region.xNorm >= 0 && region.yNorm >= 0 && region.wNorm > 0 && region.hNorm > 0);
});

test("22. parsePdfInfoOutput swaps /Rotate 90/270 dimensions and lazy-inspects >40 page PDFs", () => {
  const rotSample = [
    "Pages:           3",
    "Encrypted:       no",
    "Page    1 size:  600 x 800 pts",
    "Page    1 rot:   90",
    "Page    2 size:  600 x 800 pts",
    "Page    2 rot:   270",
    "Page    3 size:  600 x 800 pts",
    "Page    3 rot:   180",
  ].join("\n");

  const metaRot = pdfRenderer.parsePdfInfoOutput(rotSample);
  assert.equal(metaRot.pageCount, 3);
  assert.deepEqual(metaRot.pages[0], { page: 1, widthPt: 800, heightPt: 600 });
  assert.deepEqual(metaRot.pages[1], { page: 2, widthPt: 800, heightPt: 600 });
  assert.deepEqual(metaRot.pages[2], { page: 3, widthPt: 600, heightPt: 800 });

  // >40 pages: only first 30 pages use per-page sizes, pages 31..500 fall back to page 1 dims
  const lines = ["Pages:           500", "Page size:       595.28 x 841.89 pts"];
  for (let i = 1; i <= 40; i++) {
    lines.push(`Page    ${i} size:  ${i === 1 ? "700 x 900" : "500 x 700"} pts`);
    lines.push(`Page    ${i} rot:   0`);
  }
  const meta500 = pdfRenderer.parsePdfInfoOutput(lines.join("\n"));
  assert.equal(meta500.pageCount, 500);
  assert.equal(meta500.pages.length, 500);
  assert.deepEqual(meta500.pages[0], { page: 1, widthPt: 700, heightPt: 900 });
  assert.deepEqual(meta500.pages[29], { page: 30, widthPt: 500, heightPt: 700 });
  assert.deepEqual(meta500.pages[30], { page: 31, widthPt: 700, heightPt: 900 });
  assert.deepEqual(meta500.pages[499], { page: 500, widthPt: 700, heightPt: 900 });
});

test("23. Encrypted PDF errors are detected and formatted as friendly Chinese message", () => {
  assert.equal(pdfRenderer.isPdfPasswordError("Command Line Error: Incorrect password"), true);
  assert.equal(pdfRenderer.isPdfPasswordError("normal render error"), false);

  const formatted = pdfRenderer.formatPdfError(new Error("pdfinfo failed: Incorrect password"));
  assert.match(formatted.message, /已加密受密码保护/);

  assert.throws(
    () => pdfRenderer.parsePdfInfoOutput("Encrypted:       yes\n"),
    /已加密受密码保护/,
  );
});

test("24. LibreOffice isolated UserInstallation args & computeVisiblePageRegion math", () => {
  const args = converter.buildLibreOfficeConvertArgs("/tmp/lo-prof-123", "pdf", "/tmp/out", "/tmp/a.docx");
  assert.ok(args.some((a) => a.startsWith("-env:UserInstallation=file://") && a.includes("lo-prof-123")));

  const reg = scrollMath.computeVisiblePageRegion({
    scrollX: 400,
    scrollY: 300,
    viewportWidth: 800,
    viewportHeight: 600,
    pageLeftX: 16,
    pageTopY: 20,
    displayWidth: 2000,
    displayHeight: 1500,
    overscan: 0.1,
  });
  assert.ok(reg !== null);
  assert.ok(reg.xNorm >= 0 && reg.yNorm >= 0 && reg.xNorm + reg.wNorm <= 1 && reg.yNorm + reg.hNorm <= 1);
  assert.ok(reg.wNorm > 0.4 && reg.wNorm < 0.6);
});

test("25. buildMsOfficeComScript disables macros (AutomationSecurity = 3) before opening in Word and PowerPoint", async () => {
  const { buildMsOfficeComScript } = await import("../server/ms-office-com.ts");
  for (const [kind, secLine, openToken] of [
    ["word", "$word.AutomationSecurity = 3", "$word.Documents.Open("],
    ["powerpoint", "$ppt.AutomationSecurity = 3", "$ppt.Presentations.Open("],
  ]) {
    const script = buildMsOfficeComScript(kind);
    const secIdx = script.indexOf(secLine);
    const openIdx = script.indexOf(openToken);
    assert.ok(secIdx !== -1, `${kind}: missing ${secLine}`);
    assert.ok(openIdx !== -1, `${kind}: missing ${openToken}`);
    assert.ok(secIdx < openIdx, `${kind}: AutomationSecurity must be set before Open()`);
  }
});

test("26. Excel xl/styles.xml parsing: fonts, solid fills, numFmts, alignment, mergeCells and deduplicated style palette", async () => {
  const styledPath = path.join(tmpRoot, "styled.xlsx");
  const zip = buildZip([
    [
      "xl/workbook.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheets>
          <sheet name="Report" sheetId="1" r:id="rId1"/>
        </sheets>
      </workbook>`,
    ],
    [
      "xl/_rels/workbook.xml.rels",
      `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
      </Relationships>`,
    ],
    [
      "xl/sharedStrings.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <si><t>Quarterly Summary</t></si>
        <si><t>Growth</t></si>
        <si><t>Revenue</t></si>
        <si><t>Date</t></si>
      </sst>`,
    ],
    [
      "xl/styles.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <numFmts count="2">
          <numFmt numFmtId="164" formatCode="0.0%"/>
          <numFmt numFmtId="165" formatCode="#,##0.#"/>
        </numFmts>
        <fonts count="4">
          <font><sz val="11"/><color theme="1"/></font>
          <font><b/><color rgb="FF1F4E79"/></font>
          <font><i/><b val="0"/><color rgb="FFC00000"/></font>
          <font><b/></font>
        </fonts>
        <fills count="3">
          <fill><patternFill patternType="none"/></fill>
          <fill><patternFill patternType="gray125"/></fill>
          <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill>
        </fills>
        <cellXfs count="6">
          <xf numFmtId="0" fontId="0" fillId="0"/>
          <xf numFmtId="0" fontId="1" fillId="2" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>
          <xf numFmtId="164" fontId="2" fillId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right"/></xf>
          <xf numFmtId="165" fontId="3" fillId="0" applyFont="1"/>
          <xf numFmtId="14" fontId="0" fillId="0"/>
          <xf numFmtId="0" fontId="1" fillId="2" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>
        </cellXfs>
      </styleSheet>`,
    ],
    [
      "xl/worksheets/sheet1.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <mergeCells count="1">
          <mergeCell ref="A1:C1"/>
        </mergeCells>
        <sheetData>
          <row r="1"><c r="A1" t="s" s="1"><v>0</v></c></row>
          <row r="2">
            <c r="A2" t="s" s="5"><v>1</v></c>
            <c r="B2" t="s" s="1"><v>2</v></c>
            <c r="C2" t="s" s="1"><v>3</v></c>
          </row>
          <row r="3">
            <c r="A3" s="2"><v>0.156</v></c>
            <c r="B3" s="3"><v>1234567.8</v></c>
            <c r="C3" s="4"><v>45678</v></c>
          </row>
        </sheetData>
      </worksheet>`,
    ],
  ]);
  writeFileSync(styledPath, zip);

  const doc = await handlers.handleOpenDocument({ path: styledPath });
  assert.equal(doc.mode, "excel");
  const sd = doc.sheetData;

  assert.deepEqual(sd.merges, [{ sRow: 0, sCol: 0, eRow: 0, eCol: 2 }]);
  assert.equal(sd.rows[0][0], "Quarterly Summary");
  assert.equal(sd.rows[2][0], "15.6%");
  assert.equal(sd.rows[2][1], "1,234,567.8");
  assert.equal(sd.rows[2][2], "2025-01-21");

  assert.ok(sd.rawRows);
  assert.equal(sd.rawRows[2][0], "0.156");
  assert.equal(sd.rawRows[2][1], "1234567.8");
  assert.equal(sd.rawRows[2][2], "45678");
  assert.equal(sd.rawRows[0][0], null);

  assert.ok(sd.styles);
  assert.ok(sd.styleRows);
  assert.equal(sd.styleRows[0][0], sd.styleRows[1][0]);
  assert.equal(sd.styleRows[1][0], sd.styleRows[1][1]);
  assert.equal(sd.styles.length, 3);

  const headerStyle = sd.styles[sd.styleRows[0][0]];
  assert.deepEqual(headerStyle, { b: true, fg: "#1F4E79", bg: "#FFF2CC", align: "center" });

  const pctStyle = sd.styles[sd.styleRows[2][0]];
  assert.deepEqual(pctStyle, { i: true, fg: "#C00000", align: "right" });

  const numStyle = sd.styles[sd.styleRows[2][1]];
  assert.deepEqual(numStyle, { b: true });

  assert.equal(sd.styleRows[2][2], null);
});

test("27. Excel parser degrades gracefully when xl/styles.xml is missing or malformed", async () => {
  const corruptPath = path.join(tmpRoot, "corrupt-styles.xlsx");
  const zip = buildZip([
    [
      "xl/workbook.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
      </workbook>`,
    ],
    [
      "xl/_rels/workbook.xml.rels",
      `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
      </Relationships>`,
    ],
    [
      "xl/styles.xml",
      `<styleSheet><broken-unclosed-xml<<<`,
    ],
    [
      "xl/worksheets/sheet1.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1" t="inlineStr" s="99"><is><t>Fallback</t></is></c><c r="B1" s="3"><v>42.5</v></c></row>
        </sheetData>
      </worksheet>`,
    ],
  ]);
  writeFileSync(corruptPath, zip);

  const doc = await handlers.handleOpenDocument({ path: corruptPath });
  assert.equal(doc.mode, "excel");
  assert.equal(doc.fallback, false);
  assert.equal(doc.sheetData.rows[0][0], "Fallback");
  assert.equal(doc.sheetData.rows[0][1], "42.5");
  assert.equal(doc.sheetData.styles, undefined);
  assert.equal(doc.sheetData.styleRows, undefined);
});


test("28. Excel parser enforces workbook cell, coordinate, and merge expansion budgets before allocating grids", async () => {
  const makeXlsx = (sheets) => {
    const sheetTags = sheets
      .map((s, idx) => `<sheet name="${s.name}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`)
      .join("");
    const relTags = sheets
      .map(
        (_s, idx) =>
          `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`,
      )
      .join("");
    const entries = [
      [
        "xl/workbook.xml",
        `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheetTags}</sheets></workbook>`,
      ],
      [
        "xl/_rels/workbook.xml.rels",
        `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relTags}</Relationships>`,
      ],
    ];
    sheets.forEach((s, idx) => {
      entries.push([`xl/worksheets/sheet${idx + 1}.xml`, s.xml]);
    });
    return buildZip(entries);
  };

  // 28a. Sparse coordinate bomb: tiny .xlsx with single cell at XFD1048576
  const sparseBombPath = path.join(tmpRoot, "sparse-bomb.xlsx");
  writeFileSync(
    sparseBombPath,
    makeXlsx([
      {
        name: "Bomb",
        xml: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1048576"><c r="XFD1048576"><v>1</v></c></row></sheetData></worksheet>`,
      },
    ]),
  );

  const t0 = Date.now();
  await assert.rejects(
    () => excelParser.parseXlsxWorkbook(sparseBombPath),
    (err) => err instanceof excelParser.WorkbookLimitError && (err.kind === "sheet_rows" || err.kind === "sheet_cols"),
  );
  const sparseDoc = await handlers.handleOpenDocument({ path: sparseBombPath });
  const elapsedMs = Date.now() - t0;
  assert.equal(sparseDoc.mode, "fallback");
  assert.equal(sparseDoc.fallback, true);
  assert.match(sparseDoc.fallbackReason, /表格超出安全解析上限/);
  assert.ok(elapsedMs < 1000, `Expected millisecond rejection, got ${elapsedMs}ms`);

  // 28b. Huge mergeCell A1:Z100000 and merge_expansion budget A1:OZ1000 (416 * 1000 = 416,000 > 200,000)
  const hugeMergePath = path.join(tmpRoot, "huge-merge.xlsx");
  writeFileSync(
    hugeMergePath,
    makeXlsx([
      {
        name: "MergeBomb",
        xml: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><mergeCells count="1"><mergeCell ref="A1:Z100000"/></mergeCells><sheetData><row r="1"><c r="A1"><v>hi</v></c></row></sheetData></worksheet>`,
      },
    ]),
  );
  await assert.rejects(
    () => excelParser.parseXlsxWorkbook(hugeMergePath),
    (err) => err instanceof excelParser.WorkbookLimitError && err.kind === "sheet_rows",
  );
  const mergeDoc = await handlers.handleOpenDocument({ path: hugeMergePath });
  assert.equal(mergeDoc.mode, "fallback");
  assert.equal(mergeDoc.fallback, true);
  assert.match(mergeDoc.fallbackReason, /表格超出安全解析上限/);

  const mergeBudgetPath = path.join(tmpRoot, "merge-budget.xlsx");
  writeFileSync(
    mergeBudgetPath,
    makeXlsx([
      {
        name: "MergeBudget",
        xml: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><mergeCells count="1"><mergeCell ref="A1:OZ1000"/></mergeCells><sheetData><row r="1"><c r="A1"><v>hi</v></c></row></sheetData></worksheet>`,
      },
    ]),
  );
  await assert.rejects(
    () => excelParser.parseXlsxWorkbook(mergeBudgetPath),
    (err) => err instanceof excelParser.WorkbookLimitError && err.kind === "merge_expansion",
  );

  // 28c. Multi-sheet cumulative workbook cell budget (> 1,000,000 cells across sheets)
  // SH is col 502 (<= 512), row 1000 (<= 50,000) => 502,000 cells per sheet; 2 sheets = 1,004,000 > 1,000,000
  const multiSheetBombPath = path.join(tmpRoot, "multi-sheet-budget.xlsx");
  writeFileSync(
    multiSheetBombPath,
    makeXlsx([
      {
        name: "S1",
        xml: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1000"><c r="SH1000"><v>1</v></c></row></sheetData></worksheet>`,
      },
      {
        name: "S2",
        xml: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1000"><c r="SH1000"><v>2</v></c></row></sheetData></worksheet>`,
      },
    ]),
  );
  await assert.rejects(
    () => excelParser.parseXlsxWorkbook(multiSheetBombPath),
    (err) =>
      err instanceof excelParser.WorkbookLimitError &&
      err.kind === "workbook_cells" &&
      err.sheetName === "S2" &&
      err.limit === excelParser.EXCEL_LIMITS.maxWorkbookCells,
  );
  const multiDoc = await handlers.handleOpenDocument({ path: multiSheetBombPath });
  assert.equal(multiDoc.mode, "fallback");
  assert.equal(multiDoc.fallback, true);
  assert.match(multiDoc.fallbackReason, /表格超出安全解析上限/);
});
