import { createHash } from "node:crypto";
import { readFile, stat } from "node:fs/promises";
import path from "node:path";
import type { OpenDocumentResult, PageDimension, SheetWindow } from "../shared/contracts";
import { MANUAL_VECTOR_PDF_MAX_BYTES, VECTOR_PDF_MAX_BYTES } from "../shared/view-mode";
import { convertWithLibreOffice, getCacheStats } from "./converter";
import { WorkbookLimitError, parseXlsxWorkbook, sliceSheetWindow, type ParsedWorkbook } from "./excel-parser";
import { extractFallbackPreview } from "./fallback-extractor";
import { getPdfPageText, getPdfPageTextLayer, inspectPdf, renderPdfPage, renderPdfPageRegion, scheduleInitialWarmup, searchPdfText } from "./pdf-renderer";
import { probeToolchain } from "./tools";
import { ArchiveLimitError } from "./zip";

type RegisteredDoc =
  | {
      kind: "pdf";
      docId: string;
      pdfPath: string;
      pages: PageDimension[];
    }
  | {
      kind: "excel";
      docId: string;
      workbook: ParsedWorkbook;
    };

const MAX_DOCS = 64;
const docRegistry = new Map<string, RegisteredDoc>();

function registerDoc(doc: RegisteredDoc): void {
  if (docRegistry.has(doc.docId)) {
    docRegistry.delete(doc.docId);
  } else if (docRegistry.size >= MAX_DOCS) {
    const oldest = docRegistry.keys().next().value;
    if (oldest !== undefined) docRegistry.delete(oldest);
  }
  docRegistry.set(doc.docId, doc);
}

function getDoc(docId: string): RegisteredDoc {
  const doc = docRegistry.get(docId);
  if (!doc) {
    throw new Error(`文档会话已过期或不存在 (${docId.slice(0, 8)})，请重新打开文件`);
  }
  docRegistry.delete(docId);
  docRegistry.set(docId, doc);
  return doc;
}

export async function handleOpenDocument(input: { path: string }): Promise<OpenDocumentResult> {
  const startedAt = Date.now();
  const resolvedPath = path.resolve(input.path);
  const st = await stat(resolvedPath).catch(() => null);
  if (!st || !st.isFile()) {
    throw new Error(`文件不存在或不可读: ${resolvedPath}`);
  }

  const ext = path.extname(resolvedPath).slice(1).toLowerCase();
  const docId = createHash("sha256")
    .update(`${resolvedPath}|${st.size}|${st.mtimeMs}|${ext}`)
    .digest("hex")
    .slice(0, 24);

  if (ext === "pdf") {
    const tools = await probeToolchain();
    if (!tools.pdfinfo.available || !tools.pdftoppm.available) {
      return {
        mode: "fallback",
        docId,
        sourceFormat: "pdf",
        fallback: true,
        fallbackReason: "Poppler (pdfinfo / pdftoppm) 不可用",
        title: path.basename(resolvedPath),
        sections: [{ type: "note", text: "系统缺少 Poppler 工具 (pdfinfo / pdftoppm)，无法渲染 PDF 页面。" }],
        truncated: false,
        parseMs: Date.now() - startedAt,
      };
    }

    const meta = await inspectPdf(resolvedPath);
    registerDoc({ kind: "pdf", docId, pdfPath: resolvedPath, pages: meta.pages });
    scheduleInitialWarmup(docId, resolvedPath, meta.pages);
    return {
      mode: "pdf",
      docId,
      pageCount: meta.pageCount,
      pages: meta.pages,
      pdfSizeBytes: st.size,
      sourceFormat: "pdf",
      cacheHit: true,
      convertMs: Date.now() - startedAt,
      fallback: false,
    };
  }

  if (ext === "xlsx") {
    try {
      const workbook = await parseXlsxWorkbook(resolvedPath);
      registerDoc({ kind: "excel", docId, workbook });
      return {
        mode: "excel",
        docId,
        sheets: workbook.summaries,
        activeSheetIndex: 0,
        sheetData: sliceSheetWindow(workbook, 0, 0, 200),
        sourceFormat: "xlsx",
        cacheHit: false,
        parseMs: Date.now() - startedAt,
        fallback: false,
      };
    } catch (xlsxErr) {
      if (xlsxErr instanceof ArchiveLimitError || xlsxErr instanceof WorkbookLimitError) {
        return {
          mode: "fallback",
          docId,
          sourceFormat: "xlsx",
          fallback: true,
          fallbackReason: `表格超出安全解析上限 (${xlsxErr.message})`,
          title: path.basename(resolvedPath),
          sections: [{ type: "note", text: `无法预览 .xlsx 文件：${xlsxErr.message}` }],
          truncated: false,
          parseMs: Date.now() - startedAt,
        };
      }
      const msg = xlsxErr instanceof Error ? xlsxErr.message : String(xlsxErr);
      const conv = await convertWithLibreOffice(resolvedPath, "pdf");
      if (conv.ok) {
        const tools = await probeToolchain();
        if (tools.pdfinfo.available && tools.pdftoppm.available) {
          const [meta, pdfStat] = await Promise.all([
            inspectPdf(conv.outputPath),
            stat(conv.outputPath).catch(() => null),
          ]);
          registerDoc({ kind: "pdf", docId, pdfPath: conv.outputPath, pages: meta.pages });
          scheduleInitialWarmup(docId, conv.outputPath, meta.pages);
          return {
            mode: "pdf",
            docId,
            pageCount: meta.pageCount,
            pages: meta.pages,
            pdfSizeBytes: pdfStat?.size ?? 0,
            sourceFormat: "xlsx",
            cacheHit: conv.cacheHit,
            convertMs: Date.now() - startedAt,
            fallback: false,
          };
        }
      }
      return {
        mode: "fallback",
        docId,
        sourceFormat: "xlsx",
        fallback: true,
        fallbackReason: `原生表格解析失败 (${msg})`,
        title: path.basename(resolvedPath),
        sections: [{ type: "note", text: `无法解析 .xlsx 文件: ${msg}` }],
        truncated: false,
        parseMs: Date.now() - startedAt,
      };
    }
  }

  if (ext === "xls") {
    const conv = await convertWithLibreOffice(resolvedPath, "xlsx");
    if (conv.ok) {
      try {
        const workbook = await parseXlsxWorkbook(conv.outputPath);
        registerDoc({ kind: "excel", docId, workbook });
        return {
          mode: "excel",
          docId,
          sheets: workbook.summaries,
          activeSheetIndex: 0,
          sheetData: sliceSheetWindow(workbook, 0, 0, 200),
          sourceFormat: "xls",
          cacheHit: conv.cacheHit,
          parseMs: Date.now() - startedAt,
          fallback: false,
        };
      } catch (xlsErr) {
        if (xlsErr instanceof ArchiveLimitError || xlsErr instanceof WorkbookLimitError) {
          return {
            mode: "fallback",
            docId,
            sourceFormat: "xls",
            fallback: true,
            fallbackReason: `表格超出安全解析上限 (${xlsErr.message})`,
            title: path.basename(resolvedPath),
            sections: [{ type: "note", text: `无法预览 .xls 文件：${xlsErr.message}` }],
            truncated: false,
            parseMs: Date.now() - startedAt,
          };
        }
        // Fall through to PDF or lightweight fallback
      }
    }

    const reason = conv.ok ? "转换后的工作簿解析失败" : conv.reason;
    const preview = await extractFallbackPreview(resolvedPath, ext);
    return {
      mode: "fallback",
      docId,
      sourceFormat: "xls",
      fallback: true,
      fallbackReason: reason,
      title: preview.title,
      sections: preview.sections,
      truncated: preview.truncated,
      parseMs: Date.now() - startedAt,
    };
  }

  if (ext === "docx" || ext === "doc" || ext === "pptx" || ext === "ppt") {
    const conv = await convertWithLibreOffice(resolvedPath, "pdf");
    if (conv.ok) {
      const tools = await probeToolchain();
      if (tools.pdfinfo.available && tools.pdftoppm.available) {
        const [meta, pdfStat] = await Promise.all([
          inspectPdf(conv.outputPath),
          stat(conv.outputPath).catch(() => null),
        ]);
        registerDoc({ kind: "pdf", docId, pdfPath: conv.outputPath, pages: meta.pages });
        scheduleInitialWarmup(docId, conv.outputPath, meta.pages);
        return {
          mode: "pdf",
          docId,
          pageCount: meta.pageCount,
          pages: meta.pages,
          pdfSizeBytes: pdfStat?.size ?? 0,
          sourceFormat: ext,
          cacheHit: conv.cacheHit,
          convertMs: Date.now() - startedAt,
          fallback: false,
        };
      }
    }

    const preview = await extractFallbackPreview(resolvedPath, ext);
    const fallbackReason = preview.limitError
      ? `文档超出安全解析上限 (${preview.limitError})`
      : conv.ok
        ? "Poppler (pdfinfo / pdftoppm) 不可用"
        : conv.reason;
    return {
      mode: "fallback",
      docId,
      sourceFormat: ext,
      fallback: true,
      fallbackReason,
      title: preview.title,
      sections: preview.sections,
      truncated: preview.truncated,
      parseMs: Date.now() - startedAt,
    };
  }

  throw new Error(`不支持的文件格式: .${ext}`);
}

export async function handleRenderPage(input: {
  docId: string;
  page: number;
  dpi: number;
  prefetch: boolean;
}) {
  const doc = getDoc(input.docId);
  if (doc.kind !== "pdf") {
    throw new Error("当前文档不是 PDF 渲染模式");
  }
  return renderPdfPage(doc.docId, doc.pdfPath, doc.pages, input.page, input.dpi, input.prefetch);
}


export async function handleRenderPageRegion(input: {
  docId: string;
  page: number;
  xNorm: number;
  yNorm: number;
  wNorm: number;
  hNorm: number;
  targetWidthPx: number;
}) {
  const doc = getDoc(input.docId);
  if (doc.kind !== "pdf") {
    throw new Error("当前文档不是 PDF 渲染模式");
  }
  return renderPdfPageRegion(doc.docId, doc.pdfPath, doc.pages, input);
}

export async function handleGetSheet(input: {
  docId: string;
  sheetIndex: number;
  rowOffset: number;
  rowLimit: number;
}): Promise<SheetWindow> {
  const doc = getDoc(input.docId);
  if (doc.kind !== "excel") {
    throw new Error("当前文档不是 Excel 表格模式");
  }
  return sliceSheetWindow(doc.workbook, input.sheetIndex, input.rowOffset, input.rowLimit);
}

export async function handleSearchPdf(input: { docId: string; query: string }) {
  const doc = getDoc(input.docId);
  if (doc.kind !== "pdf") {
    throw new Error("当前文档不支持 PDF 全文搜索");
  }
  return searchPdfText(doc.pdfPath, input.query);
}

export async function handleGetPageText(input: { docId: string; page: number }) {
  const doc = getDoc(input.docId);
  if (doc.kind !== "pdf") {
    throw new Error("当前文档不支持 PDF 文本提取");
  }
  const text = await getPdfPageText(doc.pdfPath, input.page);
  return { page: input.page, text };
}

export async function handleGetPageTextLayer(input: { docId: string; page: number }) {
  const doc = getDoc(input.docId);
  if (doc.kind !== "pdf") {
    throw new Error("当前文档不支持 PDF 文字层提取");
  }
  return getPdfPageTextLayer(doc.docId, doc.pdfPath, doc.pages, input.page);
}

export async function handleToolStatus() {
  const [tools, cache] = await Promise.all([probeToolchain(), getCacheStats()]);
  return {
    soffice: { available: tools.soffice.available, version: tools.soffice.version },
    pdftoppm: { available: tools.pdftoppm.available, version: tools.pdftoppm.version },
    pdfinfo: { available: tools.pdfinfo.available, version: tools.pdfinfo.version },
    pdftotext: { available: tools.pdftotext.available, version: tools.pdftotext.version },
    cacheDir: cache.cacheDir,
    cacheBytes: cache.cacheBytes,
    cacheMaxBytes: cache.cacheMaxBytes,
  };
}

export async function handleGetDocumentPdf(input: { docId: string; allowLarge?: boolean }): Promise<{
  base64: string;
  sizeBytes: number;
  mimeType: "application/pdf";
}> {
  const doc = getDoc(input.docId);
  if (doc.kind !== "pdf") {
    throw new Error("当前文档不是 PDF 渲染模式");
  }
  const st = await stat(doc.pdfPath).catch(() => null);
  if (!st || !st.isFile()) {
    throw new Error("PDF 文件不存在或不可读");
  }
  const maxBytes = input.allowLarge ? MANUAL_VECTOR_PDF_MAX_BYTES : VECTOR_PDF_MAX_BYTES;
  if (st.size > maxBytes) {
    throw new Error(
      `PDF 文件体积超出矢量直传上限 (${st.size} > ${maxBytes} bytes)`,
    );
  }
  const buf = await readFile(doc.pdfPath);
  if (buf.length > maxBytes) {
    throw new Error(
      `PDF 文件体积超出矢量直传上限 (${buf.length} > ${maxBytes} bytes)`,
    );
  }
  return {
    base64: buf.toString("base64"),
    sizeBytes: buf.length,
    mimeType: "application/pdf",
  };
}
