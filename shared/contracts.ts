import { defineRpc } from "@getpaseo/plugin";
import { z } from "zod";

export const PageDimensionSchema = z.object({
  page: z.number().int().min(1),
  widthPt: z.number().positive(),
  heightPt: z.number().positive(),
});

export const TextWordSchema = z.object({
  xMin: z.number(),
  yMin: z.number(),
  xMax: z.number(),
  yMax: z.number(),
  text: z.string(),
});

export const TextLineSchema = z.object({
  xMin: z.number(),
  yMin: z.number(),
  xMax: z.number(),
  yMax: z.number(),
  words: z.array(TextWordSchema),
});

export const SheetSummarySchema = z.object({
  name: z.string(),
  index: z.number().int().min(0),
  rowCount: z.number().int().min(0),
  colCount: z.number().int().min(0),
});

export const CellMergeSchema = z.object({
  sRow: z.number().int().min(0),
  sCol: z.number().int().min(0),
  eRow: z.number().int().min(0),
  eCol: z.number().int().min(0),
});

export const CellStyleSchema = z.object({
  b: z.boolean().optional(),
  i: z.boolean().optional(),
  fg: z.string().optional(),
  bg: z.string().optional(),
  align: z.enum(["left", "center", "right"]).optional(),
});

export const SheetWindowSchema = z.object({
  name: z.string(),
  rows: z.array(z.array(z.string())),
  totalRows: z.number().int().min(0),
  totalCols: z.number().int().min(0),
  rowOffset: z.number().int().min(0),
  colWidths: z.array(z.number()),
  merges: z.array(CellMergeSchema),
  styles: z.array(CellStyleSchema).optional(),
  styleRows: z.array(z.array(z.number().int().min(0).nullable())).optional(),
  rawRows: z.array(z.array(z.string().nullable())).optional(),
});

export const FallbackSectionSchema = z.object({
  type: z.enum(["heading", "paragraph", "slide", "table", "note"]),
  title: z.string().optional(),
  text: z.string().optional(),
  rows: z.array(z.array(z.string())).optional(),
});

export const OpenDocumentResultSchema = z.discriminatedUnion("mode", [
  z.object({
    mode: z.literal("pdf"),
    docId: z.string(),
    pageCount: z.number().int().min(1),
    pages: z.array(PageDimensionSchema),
    pdfSizeBytes: z.number().int().nonnegative(),
    sourceFormat: z.string(),
    cacheHit: z.boolean(),
    convertMs: z.number(),
    fallback: z.literal(false),
  }),
  z.object({
    mode: z.literal("excel"),
    docId: z.string(),
    sheets: z.array(SheetSummarySchema),
    activeSheetIndex: z.number().int().min(0),
    sheetData: SheetWindowSchema,
    sourceFormat: z.string(),
    cacheHit: z.boolean(),
    parseMs: z.number(),
    fallback: z.boolean(),
    fallbackReason: z.string().optional(),
  }),
  z.object({
    mode: z.literal("fallback"),
    docId: z.string(),
    sourceFormat: z.string(),
    fallback: z.literal(true),
    fallbackReason: z.string(),
    title: z.string(),
    sections: z.array(FallbackSectionSchema),
    truncated: z.boolean(),
    parseMs: z.number(),
  }),
]);

export type OpenDocumentResult = z.infer<typeof OpenDocumentResultSchema>;
export type PageDimension = z.infer<typeof PageDimensionSchema>;
export type TextWord = z.infer<typeof TextWordSchema>;
export type TextLine = z.infer<typeof TextLineSchema>;
export type SheetSummary = z.infer<typeof SheetSummarySchema>;
export type CellMerge = z.infer<typeof CellMergeSchema>;
export type CellStyle = z.infer<typeof CellStyleSchema>;
export type SheetWindow = z.infer<typeof SheetWindowSchema>;
export type FallbackSection = z.infer<typeof FallbackSectionSchema>;

export const openDocumentRpc = defineRpc({
  name: "office-reader.open-document",
  input: z.object({
    path: z.string().min(1),
  }),
  output: OpenDocumentResultSchema,
});

export const renderPageRpc = defineRpc({
  name: "office-reader.render-page",
  input: z.object({
    docId: z.string().min(1),
    page: z.number().int().min(1),
    dpi: z.number().int().min(12).max(300).default(150),
    prefetch: z.boolean().default(true),
  }),
  output: z.object({
    page: z.number().int().min(1),
    dpi: z.number().int(),
    dataUri: z.string(),
    widthPt: z.number().positive(),
    heightPt: z.number().positive(),
    cacheHit: z.boolean(),
    renderMs: z.number(),
  }),
});

export const getSheetRpc = defineRpc({
  name: "office-reader.get-sheet",
  input: z.object({
    docId: z.string().min(1),
    sheetIndex: z.number().int().min(0),
    rowOffset: z.number().int().min(0).default(0),
    rowLimit: z.number().int().min(1).max(1000).default(200),
  }),
  output: SheetWindowSchema,
});

export const searchPdfRpc = defineRpc({
  name: "office-reader.search-pdf",
  input: z.object({
    docId: z.string().min(1),
    query: z.string().min(1),
  }),
  output: z.object({
    matches: z.array(
      z.object({
        page: z.number().int().min(1),
        snippet: z.string(),
      }),
    ),
    totalMatches: z.number().int().min(0),
  }),
});

export const getPageTextRpc = defineRpc({
  name: "office-reader.get-page-text",
  input: z.object({
    docId: z.string().min(1),
    page: z.number().int().min(1),
  }),
  output: z.object({
    page: z.number().int().min(1),
    text: z.string(),
  }),
});

export const getPageTextLayerRpc = defineRpc({
  name: "office-reader.get-page-text-layer",
  input: z.object({
    docId: z.string().min(1),
    page: z.number().int().min(1),
  }),
  output: z.object({
    page: z.number().int().min(1),
    widthPt: z.number().positive(),
    heightPt: z.number().positive(),
    lines: z.array(TextLineSchema),
  }),
});

export type PageTextLayer = {
  page: number;
  widthPt: number;
  heightPt: number;
  lines: TextLine[];
};

export const toolStatusRpc = defineRpc({
  name: "office-reader.tool-status",
  input: z.object({}),
  output: z.object({
    soffice: z.object({ available: z.boolean(), version: z.string().nullable() }),
    pdftoppm: z.object({ available: z.boolean(), version: z.string().nullable() }),
    pdfinfo: z.object({ available: z.boolean(), version: z.string().nullable() }),
    pdftotext: z.object({ available: z.boolean(), version: z.string().nullable() }),
    cacheDir: z.string(),
    cacheBytes: z.number(),
    cacheMaxBytes: z.number(),
  }),
});

export const getDocumentPdfRpc = defineRpc({
  name: "office-reader.get-document-pdf",
  input: z.object({
    docId: z.string().min(1),
    allowLarge: z.boolean().optional(),
  }),
  output: z.object({
    base64: z.string(),
    sizeBytes: z.number().int().nonnegative(),
    mimeType: z.literal("application/pdf"),
  }),
});

export const renderPageRegionRpc = defineRpc({
  name: "office-reader.render-page-region",
  input: z.object({
    docId: z.string().min(1),
    page: z.number().int().min(1),
    xNorm: z.number().min(0).max(1),
    yNorm: z.number().min(0).max(1),
    wNorm: z.number().gt(0).max(1),
    hNorm: z.number().gt(0).max(1),
    targetWidthPx: z.number().int().min(64).max(4096),
  }),
  output: z.object({
    dataUrl: z.string(),
    width: z.number().int().positive(),
    height: z.number().int().positive(),
    xNorm: z.number(),
    yNorm: z.number(),
    wNorm: z.number(),
    hNorm: z.number(),
    dpi: z.number().int().positive(),
  }),
});
