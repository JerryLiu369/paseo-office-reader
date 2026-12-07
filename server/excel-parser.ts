import type { CellMerge, CellStyle, SheetSummary, SheetWindow } from "../shared/contracts";
import { decodeXmlEntities, extractMatches, getXmlAttr, stripXmlTags } from "./xml";
import { openZipFile, type ZipLimits } from "./zip";

export const EXCEL_LIMITS = {
  maxWorkbookCells: 1_000_000,
  maxSheetRows: 50_000,
  maxSheetCols: 512,
  maxMergeExpansionCells: 200_000,
  maxPopulatedCells: 500_000,
} as const;

export interface WorkbookLimits {
  maxWorkbookCells?: number;
  maxSheetRows?: number;
  maxSheetCols?: number;
  maxMergeExpansionCells?: number;
  maxPopulatedCells?: number;
}

interface ResolvedWorkbookLimits {
  maxWorkbookCells: number;
  maxSheetRows: number;
  maxSheetCols: number;
  maxMergeExpansionCells: number;
  maxPopulatedCells: number;
}

export type WorkbookLimitKind =
  | "sheet_rows"
  | "sheet_cols"
  | "populated_cells"
  | "merge_expansion"
  | "workbook_cells";

export class WorkbookLimitError extends Error {
  readonly kind: WorkbookLimitKind;
  readonly limit: number;
  readonly actual: number;
  readonly sheetName?: string;

  constructor(
    message: string,
    details: { kind: WorkbookLimitKind; limit: number; actual: number; sheetName?: string },
  ) {
    super(message);
    this.name = "WorkbookLimitError";
    this.kind = details.kind;
    this.limit = details.limit;
    this.actual = details.actual;
    this.sheetName = details.sheetName;
  }
}

function resolveWorkbookLimits(limits?: WorkbookLimits): ResolvedWorkbookLimits {
  return {
    maxWorkbookCells: limits?.maxWorkbookCells ?? EXCEL_LIMITS.maxWorkbookCells,
    maxSheetRows: limits?.maxSheetRows ?? EXCEL_LIMITS.maxSheetRows,
    maxSheetCols: limits?.maxSheetCols ?? EXCEL_LIMITS.maxSheetCols,
    maxMergeExpansionCells: limits?.maxMergeExpansionCells ?? EXCEL_LIMITS.maxMergeExpansionCells,
    maxPopulatedCells: limits?.maxPopulatedCells ?? EXCEL_LIMITS.maxPopulatedCells,
  };
}

export interface ParsedSheet {
  name: string;
  rows: string[][];
  totalRows: number;
  totalCols: number;
  colWidths: number[];
  merges: CellMerge[];
  styles?: CellStyle[];
  styleRows?: (number | null)[][];
  rawRows?: (string | null)[][];
}

export interface ParsedWorkbook {
  sheets: ParsedSheet[];
  summaries: SheetSummary[];
}

const DEFAULT_THEME_COLORS = [
  "#FFFFFF", // 0: lt1
  "#000000", // 1: dk1
  "#E7E6E6", // 2: lt2
  "#44546A", // 3: dk2
  "#4472C4", // 4: accent1
  "#ED7D31", // 5: accent2
  "#A5A5A5", // 6: accent3
  "#FFC000", // 7: accent4
  "#5B9BD5", // 8: accent5
  "#70AD47", // 9: accent6
  "#0563C1", // 10: hlink
  "#954F72", // 11: folHlink
];

const INDEXED_COLORS: Record<number, string> = {
  0: "#000000",
  1: "#FFFFFF",
  2: "#FF0000",
  3: "#00FF00",
  4: "#0000FF",
  5: "#FFFF00",
  6: "#FF00FF",
  7: "#00FFFF",
  8: "#000000",
  9: "#FFFFFF",
  10: "#FF0000",
  11: "#00FF00",
  12: "#0000FF",
  13: "#FFFF00",
  14: "#FF00FF",
  15: "#00FFFF",
  16: "#800000",
  17: "#008000",
  18: "#000080",
  19: "#808000",
  20: "#800080",
  21: "#008080",
  22: "#C0C0C0",
  23: "#808080",
  24: "#9999FF",
  25: "#993366",
  26: "#FFFFCC",
  27: "#CCFFFF",
  28: "#660066",
  29: "#FF8080",
  30: "#0066CC",
  31: "#CCCCFF",
  40: "#00CCFF",
  41: "#CCFFFF",
  42: "#CCFFCC",
  43: "#FFFF99",
  44: "#99CCFF",
  45: "#FF99CC",
  46: "#CC99FF",
  47: "#FFCC99",
  48: "#3366FF",
  49: "#33CCCC",
  50: "#99CC00",
  51: "#FFCC00",
  52: "#FF9900",
  53: "#FF6600",
  54: "#666699",
  55: "#969696",
  56: "#003366",
  57: "#339966",
  58: "#003300",
  59: "#333300",
  60: "#993300",
  61: "#993366",
  62: "#333399",
  63: "#333333",
};

const BUILTIN_NUM_FMTS: Record<number, string> = {
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  14: "yyyy-mm-dd",
  15: "yyyy-mm-dd",
  16: "mm-dd",
  17: "yyyy-mm",
  18: "hh:mm",
  19: "hh:mm:ss",
  20: "hh:mm",
  21: "hh:mm:ss",
  22: "yyyy-mm-dd hh:mm",
  37: "#,##0",
  38: "#,##0",
  39: "#,##0.00",
  40: "#,##0.00",
  45: "mm:ss",
  46: "hh:mm:ss",
  47: "mm:ss",
};

function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function rgbToHex(r: number, g: number, b: number): string {
  const toHex = (v: number) => clampByte(v).toString(16).padStart(2, "0").toUpperCase();
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
}

function applyTint(hex: string, tint: number): string {
  if (!Number.isFinite(tint) || tint === 0) return hex;
  const r = Number.parseInt(hex.slice(1, 3), 16) / 255;
  const g = Number.parseInt(hex.slice(3, 5), 16) / 255;
  const b = Number.parseInt(hex.slice(5, 7), 16) / 255;

  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r:
        h = (g - b) / d + (g < b ? 6 : 0);
        break;
      case g:
        h = (b - r) / d + 2;
        break;
      case b:
        h = (r - g) / d + 4;
        break;
    }
    h /= 6;
  }

  if (tint < 0) {
    l = l * (1 + tint);
  } else {
    l = l * (1 - tint) + tint;
  }
  l = Math.max(0, Math.min(1, l));

  if (s === 0) {
    const v = l * 255;
    return rgbToHex(v, v, v);
  }

  const hue2rgb = (p: number, q: number, t: number) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };

  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return rgbToHex(
    hue2rgb(p, q, h + 1 / 3) * 255,
    hue2rgb(p, q, h) * 255,
    hue2rgb(p, q, h - 1 / 3) * 255,
  );
}

function parseThemeColors(themeXml: string | null): string[] {
  const colors = [...DEFAULT_THEME_COLORS];
  if (!themeXml) return colors;
  try {
    const clrSchemeMatch = /<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/.exec(themeXml);
    if (!clrSchemeMatch) return colors;
    const schemeBody = clrSchemeMatch[1];
    // OOXML theme index mapping: 0=lt1, 1=dk1, 2=lt2, 3=dk2, 4..9=accent1..6, 10=hlink, 11=folHlink
    const tagToIdx: Array<[string, number]> = [
      ["lt1", 0],
      ["dk1", 1],
      ["lt2", 2],
      ["dk2", 3],
      ["accent1", 4],
      ["accent2", 5],
      ["accent3", 6],
      ["accent4", 7],
      ["accent5", 8],
      ["accent6", 9],
      ["hlink", 10],
      ["folHlink", 11],
    ];
    for (const [tag, idx] of tagToIdx) {
      const tagRe = new RegExp(`<a:${tag}\\b[^>]*>([\\s\\S]*?)<\\/a:${tag}>`);
      const tm = tagRe.exec(schemeBody);
      if (!tm) continue;
      const srgb = /<a:srgbClr\b([^>]*?)\/?>/.exec(tm[1]);
      const sys = /<a:sysClr\b([^>]*?)\/?>/.exec(tm[1]);
      const hex = (srgb && getXmlAttr(srgb[1], "val")) || (sys && getXmlAttr(sys[1], "lastClr"));
      if (hex && /^[0-9a-fA-F]{6}$/.test(hex)) {
        colors[idx] = `#${hex.toUpperCase()}`;
      }
    }
  } catch {
    return [...DEFAULT_THEME_COLORS];
  }
  return colors;
}

function resolveColor(attrs: string, themeColors: string[]): string | undefined {
  if (getXmlAttr(attrs, "auto") === "1") return undefined;

  const rgb = getXmlAttr(attrs, "rgb");
  if (rgb) {
    const clean = rgb.trim().toUpperCase();
    if (/^[0-9A-F]{8}$/.test(clean)) {
      if (clean.slice(0, 2) === "00") return undefined;
      return `#${clean.slice(2)}`;
    }
    if (/^[0-9A-F]{6}$/.test(clean)) {
      return `#${clean}`;
    }
  }

  const themeAttr = getXmlAttr(attrs, "theme");
  if (themeAttr !== undefined) {
    const themeIdx = Number.parseInt(themeAttr, 10);
    if (Number.isFinite(themeIdx) && themeIdx >= 0 && themeIdx < themeColors.length) {
      const base = themeColors[themeIdx];
      const tintAttr = getXmlAttr(attrs, "tint");
      if (tintAttr !== undefined) {
        const tint = Number.parseFloat(tintAttr);
        if (Number.isFinite(tint)) {
          return applyTint(base, tint);
        }
      }
      return base;
    }
  }

  const indexedAttr = getXmlAttr(attrs, "indexed");
  if (indexedAttr !== undefined) {
    const indexed = Number.parseInt(indexedAttr, 10);
    if (Number.isFinite(indexed) && INDEXED_COLORS[indexed]) {
      return INDEXED_COLORS[indexed];
    }
  }

  return undefined;
}

interface ParsedFont {
  b?: boolean;
  i?: boolean;
  fg?: string;
}

interface ParsedXf {
  numFmtId: number;
  style: CellStyle;
}

interface ParsedStyles {
  numFmts: Map<number, string>;
  cellXfs: ParsedXf[];
}

function parseStylesXml(stylesXml: string | null, themeColors: string[]): ParsedStyles {
  const empty: ParsedStyles = { numFmts: new Map(), cellXfs: [] };
  if (!stylesXml) return empty;

  try {
    const numFmts = new Map<number, string>();
    const numFmtsBlock = /<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/.exec(stylesXml);
    if (numFmtsBlock) {
      for (const nm of extractMatches(numFmtsBlock[1], /<numFmt\b([^>]*?)\/?>/g)) {
        const idStr = getXmlAttr(nm[1], "numFmtId");
        const code = getXmlAttr(nm[1], "formatCode");
        if (idStr && code !== undefined) {
          const id = Number.parseInt(idStr, 10);
          if (Number.isFinite(id)) numFmts.set(id, code);
        }
      }
    }

    const fonts: ParsedFont[] = [];
    const fontsBlock = /<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(stylesXml);
    if (fontsBlock) {
      for (const fm of extractMatches(fontsBlock[1], /<font\b[^>]*>([\s\S]*?)<\/font>/g)) {
        const body = fm[1];
        const bMatch = /<b\b([^>]*?)\/?>/.exec(body);
        const bVal = bMatch ? getXmlAttr(bMatch[1], "val") : undefined;
        const b = Boolean(bMatch && bVal !== "0" && bVal?.toLowerCase() !== "false");

        const iMatch = /<i\b([^>]*?)\/?>/.exec(body);
        const iVal = iMatch ? getXmlAttr(iMatch[1], "val") : undefined;
        const i = Boolean(iMatch && iVal !== "0" && iVal?.toLowerCase() !== "false");

        const colorMatch = /<color\b([^>]*?)\/?>/.exec(body);
        const fg = colorMatch ? resolveColor(colorMatch[1], themeColors) : undefined;

        fonts.push({
          ...(b ? { b: true } : {}),
          ...(i ? { i: true } : {}),
          ...(fg ? { fg } : {}),
        });
      }
    }

    const fills: Array<string | undefined> = [];
    const fillsBlock = /<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(stylesXml);
    if (fillsBlock) {
      for (const fm of extractMatches(fillsBlock[1], /<fill\b[^>]*>([\s\S]*?)<\/fill>/g)) {
        const body = fm[1];
        const pfMatch = /<patternFill\b([^>]*?)(?:\/>|>([\s\S]*?)<\/patternFill>)/.exec(body);
        if (!pfMatch) {
          fills.push(undefined);
          continue;
        }
        const patternType = getXmlAttr(pfMatch[1], "patternType");
        if (!patternType || patternType === "none" || patternType === "gray125") {
          fills.push(undefined);
          continue;
        }
        if (patternType === "solid" && pfMatch[2]) {
          const fgColorMatch = /<fgColor\b([^>]*?)\/?>/.exec(pfMatch[2]);
          fills.push(fgColorMatch ? resolveColor(fgColorMatch[1], themeColors) : undefined);
        } else {
          fills.push(undefined);
        }
      }
    }

    const cellXfs: ParsedXf[] = [];
    const cellXfsBlock = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml);
    if (cellXfsBlock) {
      for (const xm of extractMatches(cellXfsBlock[1], /<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g)) {
        const attrs = xm[1];
        const body = xm[2] || "";
        const numFmtId = Number.parseInt(getXmlAttr(attrs, "numFmtId") || "0", 10) || 0;
        const fontId = Number.parseInt(getXmlAttr(attrs, "fontId") || "0", 10) || 0;
        const fillId = Number.parseInt(getXmlAttr(attrs, "fillId") || "0", 10) || 0;
        const applyFont = getXmlAttr(attrs, "applyFont");
        const applyFill = getXmlAttr(attrs, "applyFill");

        const style: CellStyle = {};
        const useFont = applyFont !== "0" && (fontId > 0 || applyFont === "1");
        if (useFont && fontId >= 0 && fontId < fonts.length) {
          const font = fonts[fontId];
          if (font.b) style.b = true;
          if (font.i) style.i = true;
          if (font.fg) style.fg = font.fg;
        }

        const useFill = applyFill !== "0" && fillId >= 0 && fillId < fills.length;
        if (useFill && fills[fillId]) {
          style.bg = fills[fillId];
        }

        const alignMatch = /<alignment\b([^>]*?)\/?>/.exec(body);
        if (alignMatch) {
          const h = getXmlAttr(alignMatch[1], "horizontal")?.toLowerCase();
          if (h === "left") style.align = "left";
          else if (h === "center" || h === "centercontinuous") style.align = "center";
          else if (h === "right") style.align = "right";
        }

        cellXfs.push({ numFmtId, style });
      }
    }

    return { numFmts, cellXfs };
  } catch {
    return empty;
  }
}

function stripFormatLiterals(code: string): { cleaned: string; currency: string } {
  let currency = "";
  let out = "";
  let inQuotes = false;
  let i = 0;
  while (i < code.length) {
    const ch = code[i];
    if (ch === "\"") {
      inQuotes = !inQuotes;
      i++;
      continue;
    }
    if (inQuotes) {
      i++;
      continue;
    }
    if (ch === "\\") {
      i += 2;
      continue;
    }
    if (ch === "_" || ch === "*") {
      i += 2;
      continue;
    }
    if (ch === "[") {
      const close = code.indexOf("]", i);
      if (close !== -1) {
        const bracket = code.slice(i + 1, close);
        if (bracket.startsWith("$")) {
          const sym = bracket.slice(1).split("-")[0];
          if (sym && !currency) currency = sym;
        }
        i = close + 1;
        continue;
      }
    }
    if (!currency && (ch === "$" || ch === "¥" || ch === "€" || ch === "£")) {
      currency = ch;
    }
    out += ch;
    i++;
  }
  return { cleaned: out, currency };
}

function formatExcelDate(serial: number, pattern: string, date1904: boolean): string {
  if (!Number.isFinite(serial) || serial < 0) return String(serial);
  const low = pattern.toLowerCase();
  const hasYear = low.includes("y");
  const hasDay = low.includes("d");
  const hasHour = low.includes("h");
  const hasSec = low.includes("s");

  const epochOffset = date1904 ? 24107 : 25569;
  const adjusted = !date1904 && serial < 60 ? serial + 1 : serial;
  const ms = Math.round((adjusted - epochOffset) * 86400000);
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return String(serial);

  const pad2 = (n: number) => String(n).padStart(2, "0");
  const yyyy = d.getUTCFullYear();
  const mm = pad2(d.getUTCMonth() + 1);
  const dd = pad2(d.getUTCDate());
  const hh = pad2(d.getUTCHours());
  const mi = pad2(d.getUTCMinutes());
  const ss = pad2(d.getUTCSeconds());

  if ((hasHour || hasSec) && !hasYear && !hasDay) {
    return hasSec ? `${hh}:${mi}:${ss}` : `${hh}:${mi}`;
  }
  const datePart = hasYear && hasDay ? `${yyyy}-${mm}-${dd}` : hasYear ? `${yyyy}-${mm}` : `${mm}-${dd}`;
  if (hasHour || hasSec) {
    return hasSec ? `${datePart} ${hh}:${mi}:${ss}` : `${datePart} ${hh}:${mi}`;
  }
  return datePart;
}

function formatNumberWithPattern(num: number, rawCode: string, date1904: boolean): string {
  const sections = rawCode.split(";");
  let section = sections[0] ?? "";
  let isNegative = num < 0;
  if (num < 0 && sections[1]) {
    section = sections[1];
    isNegative = false;
  } else if (num === 0 && sections[2]) {
    section = sections[2];
  }

  const { cleaned, currency } = stripFormatLiterals(section);
  const lower = cleaned.toLowerCase();

  const hasNumericTokens = cleaned.includes("0") || cleaned.includes("#");
  if (!hasNumericTokens && /[ydhs]/.test(lower)) {
    return formatExcelDate(num, cleaned, date1904);
  }
  if (/[yd]/.test(lower) && !cleaned.includes("%")) {
    return formatExcelDate(num, cleaned, date1904);
  }

  if (cleaned.includes("%")) {
    const pctVal = num * 100;
    const dotIdx = cleaned.indexOf(".");
    let minDec = 0;
    let maxDec = 0;
    if (dotIdx !== -1) {
      const decPart = cleaned.slice(dotIdx + 1).replace(/[^0#]/g, "");
      minDec = (decPart.match(/0/g) || []).length;
      maxDec = decPart.length;
    }
    const formatted = new Intl.NumberFormat("en-US", {
      useGrouping: cleaned.includes(","),
      minimumFractionDigits: minDec,
      maximumFractionDigits: maxDec,
    }).format(pctVal);
    return `${formatted}%`;
  }

  if (hasNumericTokens) {
    const useGrouping = /[#0],[#0]/.test(cleaned);
    const dotIdx = cleaned.indexOf(".");
    let minDec = 0;
    let maxDec = 0;
    if (dotIdx !== -1) {
      const decPart = cleaned.slice(dotIdx + 1).replace(/[^0#]/g, "");
      minDec = (decPart.match(/0/g) || []).length;
      maxDec = decPart.length;
    }
    const absVal = Math.abs(num);
    const formatted = new Intl.NumberFormat("en-US", {
      useGrouping,
      minimumFractionDigits: minDec,
      maximumFractionDigits: maxDec,
    }).format(absVal);
    const sign = num < 0 && (isNegative || section.includes("-")) ? "-" : "";
    return `${sign}${currency}${formatted}`;
  }

  return String(num);
}

function formatCellValue(
  rawVal: string,
  numFmtId: number,
  customFmts: Map<number, string>,
  date1904: boolean,
): string {
  if (rawVal === "" || numFmtId === 0) return rawVal;
  const num = Number(rawVal);
  if (!Number.isFinite(num)) return rawVal;

  const formatCode = customFmts.get(numFmtId) ?? BUILTIN_NUM_FMTS[numFmtId];
  if (!formatCode || formatCode.toLowerCase() === "general") return rawVal;

  try {
    return formatNumberWithPattern(num, formatCode, date1904);
  } catch {
    return rawVal;
  }
}

function styleKey(s: CellStyle): string {
  return `${s.b ? 1 : 0}|${s.i ? 1 : 0}|${s.fg ?? ""}|${s.bg ?? ""}|${s.align ?? ""}`;
}

function isStyleEmpty(s: CellStyle): boolean {
  return !s.b && !s.i && !s.fg && !s.bg && !s.align;
}

function estimateTextUnits(text: string): number {
  let units = 0;
  for (let i = 0; i < text.length; i++) {
    units += text.charCodeAt(i) > 0x2e7f ? 1.8 : 1;
  }
  return units;
}

function colLettersToIndex(letters: string): number {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col - 1;
}

function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
  if (!m) return null;
  return {
    col: colLettersToIndex(m[1].toUpperCase()),
    row: Number.parseInt(m[2], 10) - 1,
  };
}

function parseSharedStrings(xml: string | null): string[] {
  if (!xml) return [];
  const strings: string[] = [];
  const siMatches = extractMatches(xml, /<si\b[^>]*>([\s\S]*?)<\/si>/g);
  for (const m of siMatches) {
    const inner = m[1];
    const tMatches = extractMatches(inner, /<t\b[^>]*>([\s\S]*?)<\/t>/g);
    if (tMatches.length > 0) {
      strings.push(tMatches.map((t) => decodeXmlEntities(t[1])).join(""));
    } else {
      strings.push(stripXmlTags(inner));
    }
  }
  return strings;
}

function parseWorkbookRels(relsXml: string | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsXml) return map;
  const relMatches = extractMatches(relsXml, /<Relationship\b([^>]*?)\/?>/g);
  for (const m of relMatches) {
    const attrs = m[1];
    const id = getXmlAttr(attrs, "Id");
    const target = getXmlAttr(attrs, "Target");
    if (id && target) {
      const normalized = target.startsWith("/")
        ? target.slice(1)
        : target.startsWith("xl/")
          ? target
          : `xl/${target.replace(/^\.\//, "")}`;
      map.set(id, normalized);
    }
  }
  return map;
}

function parseSheetXml(
  name: string,
  xml: string,
  sharedStrings: string[],
  parsedStyles: ParsedStyles,
  date1904: boolean,
  limits: ResolvedWorkbookLimits,
  priorWorkbookCells: number,
): ParsedSheet {
  const explicitColWidths: number[] = [];
  for (const cm of extractMatches(xml, /<col\b([^>]*?)\/?>/g)) {
    const attrs = cm[1];
    const min = Number.parseInt(getXmlAttr(attrs, "min") || "1", 10);
    const max = Number.parseInt(getXmlAttr(attrs, "max") || String(min), 10);
    const width = Number.parseFloat(getXmlAttr(attrs, "width") || "12");
    if (Number.isFinite(min) && Number.isFinite(max) && Number.isFinite(width)) {
      const px = Math.max(64, Math.min(360, Math.round(width * 8.5)));
      for (let c = Math.max(0, min - 1); c <= max - 1 && c < limits.maxSheetCols; c++) {
        explicitColWidths[c] = px;
      }
    }
  }

  const merges: CellMerge[] = [];
  let maxRow = -1;
  let maxCol = -1;
  let mergeExpansionCells = 0;
  const mergeRe = /<mergeCell\b([^>]*?)\/?>/g;
  let mm: RegExpExecArray | null;
  while ((mm = mergeRe.exec(xml)) !== null) {
    const ref = getXmlAttr(mm[1], "ref");
    if (!ref || !ref.includes(":")) continue;
    const [a, b] = ref.split(":");
    const start = parseCellRef(a);
    const end = parseCellRef(b);
    if (!start || !end) continue;
    const r1 = Math.min(start.row, end.row);
    const r2 = Math.max(start.row, end.row);
    const c1 = Math.min(start.col, end.col);
    const c2 = Math.max(start.col, end.col);
    if (r1 < 0 || c1 < 0) continue;
    if (r2 + 1 > limits.maxSheetRows) {
      throw new WorkbookLimitError(
        `工作表 "${name}" 合并单元格行坐标 (${r2 + 1}) 超出上限 (${limits.maxSheetRows})`,
        { kind: "sheet_rows", limit: limits.maxSheetRows, actual: r2 + 1, sheetName: name },
      );
    }
    if (c2 + 1 > limits.maxSheetCols) {
      throw new WorkbookLimitError(
        `工作表 "${name}" 合并单元格列坐标 (${c2 + 1}) 超出上限 (${limits.maxSheetCols})`,
        { kind: "sheet_cols", limit: limits.maxSheetCols, actual: c2 + 1, sheetName: name },
      );
    }
    const span = (r2 - r1 + 1) * (c2 - c1 + 1);
    mergeExpansionCells += span;
    if (mergeExpansionCells > limits.maxMergeExpansionCells) {
      throw new WorkbookLimitError(
        `工作表 "${name}" 合并单元格展开规模 (${mergeExpansionCells.toLocaleString()}) 超出上限 (${limits.maxMergeExpansionCells.toLocaleString()})`,
        {
          kind: "merge_expansion",
          limit: limits.maxMergeExpansionCells,
          actual: mergeExpansionCells,
          sheetName: name,
        },
      );
    }
    merges.push({ sRow: r1, sCol: c1, eRow: r2, eCol: c2 });
    if (r2 > maxRow) maxRow = r2;
    if (c2 > maxCol) maxCol = c2;
  }

  const rowMap = new Map<number, Map<number, string>>();
  const rawMap = new Map<number, Map<number, string>>();
  const styleIdxMap = new Map<number, Map<number, number>>();

  const palette: CellStyle[] = [];
  const paletteIndex = new Map<string, number>();

  const internStyle = (style: CellStyle): number | null => {
    if (isStyleEmpty(style)) return null;
    const key = styleKey(style);
    const existing = paletteIndex.get(key);
    if (existing !== undefined) return existing;
    const idx = palette.length;
    palette.push(style);
    paletteIndex.set(key, idx);
    return idx;
  };

  let populatedCells = 0;
  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let m: RegExpExecArray | null;
  while ((m = cellRe.exec(xml)) !== null) {
    const attrs = m[1];
    const body = m[2] || "";
    const ref = getXmlAttr(attrs, "r");
    if (!ref) continue;
    const pos = parseCellRef(ref);
    if (!pos || pos.row < 0 || pos.col < 0) continue;

    if (pos.row + 1 > limits.maxSheetRows) {
      throw new WorkbookLimitError(
        `工作表 "${name}" 单元格行坐标 (${pos.row + 1}) 超出上限 (${limits.maxSheetRows})`,
        { kind: "sheet_rows", limit: limits.maxSheetRows, actual: pos.row + 1, sheetName: name },
      );
    }
    if (pos.col + 1 > limits.maxSheetCols) {
      throw new WorkbookLimitError(
        `工作表 "${name}" 单元格列坐标 (${pos.col + 1}) 超出上限 (${limits.maxSheetCols})`,
        { kind: "sheet_cols", limit: limits.maxSheetCols, actual: pos.col + 1, sheetName: name },
      );
    }

    const cellType = getXmlAttr(attrs, "t") || "";
    const sAttr = getXmlAttr(attrs, "s");
    const xfIdx = sAttr !== undefined ? Number.parseInt(sAttr, 10) : -1;
    const xf = xfIdx >= 0 && xfIdx < parsedStyles.cellXfs.length ? parsedStyles.cellXfs[xfIdx] : undefined;

    let rawValue = "";
    let displayValue = "";

    if (cellType === "inlineStr") {
      const tParts = extractMatches(body, /<t\b[^>]*>([\s\S]*?)<\/t>/g);
      rawValue = tParts.length > 0 ? tParts.map((t) => decodeXmlEntities(t[1])).join("") : stripXmlTags(body);
      displayValue = rawValue;
    } else {
      const vMatch = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body);
      const vText = vMatch ? decodeXmlEntities(vMatch[1]) : "";
      if (cellType === "s") {
        const idx = Number.parseInt(vText, 10);
        rawValue = Number.isFinite(idx) && idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : vText;
        displayValue = rawValue;
      } else if (cellType === "b") {
        rawValue = vText === "1" ? "TRUE" : "FALSE";
        displayValue = rawValue;
      } else {
        rawValue = vText;
        if (xf && xf.numFmtId > 0 && (cellType === "" || cellType === "n")) {
          displayValue = formatCellValue(rawValue, xf.numFmtId, parsedStyles.numFmts, date1904);
        } else {
          displayValue = rawValue;
        }
      }
    }

    const pIdx = xf ? internStyle(xf.style) : null;

    if (displayValue !== "" || pIdx !== null) {
      populatedCells++;
      if (populatedCells > limits.maxPopulatedCells) {
        throw new WorkbookLimitError(
          `工作表 "${name}" 非空单元格数量 (${populatedCells.toLocaleString()}) 超出上限 (${limits.maxPopulatedCells.toLocaleString()})`,
          {
            kind: "populated_cells",
            limit: limits.maxPopulatedCells,
            actual: populatedCells,
            sheetName: name,
          },
        );
      }
    }

    if (displayValue !== "") {
      let rowCells = rowMap.get(pos.row);
      if (!rowCells) {
        rowCells = new Map<number, string>();
        rowMap.set(pos.row, rowCells);
      }
      rowCells.set(pos.col, displayValue);

      if (rawValue !== displayValue) {
        let rowRaw = rawMap.get(pos.row);
        if (!rowRaw) {
          rowRaw = new Map<number, string>();
          rawMap.set(pos.row, rowRaw);
        }
        rowRaw.set(pos.col, rawValue);
      }

      if (pos.row > maxRow) maxRow = pos.row;
      if (pos.col > maxCol) maxCol = pos.col;
    }

    if (pIdx !== null) {
      let rowStyles = styleIdxMap.get(pos.row);
      if (!rowStyles) {
        rowStyles = new Map<number, number>();
        styleIdxMap.set(pos.row, rowStyles);
      }
      rowStyles.set(pos.col, pIdx);
    }
  }

  const totalRows = Math.max(0, maxRow + 1);
  const totalCols = Math.max(0, maxCol + 1);
  const sheetCells = totalRows * totalCols;
  const nextTotalWorkbookCells = priorWorkbookCells + sheetCells;
  if (nextTotalWorkbookCells > limits.maxWorkbookCells) {
    throw new WorkbookLimitError(
      `工作簿总单元格规模 (${nextTotalWorkbookCells.toLocaleString()}) 超出上限 (${limits.maxWorkbookCells.toLocaleString()})`,
      {
        kind: "workbook_cells",
        limit: limits.maxWorkbookCells,
        actual: nextTotalWorkbookCells,
        sheetName: name,
      },
    );
  }
  const rows: string[][] = [];
  const styleRows: (number | null)[][] = [];
  const rawRows: (string | null)[][] = [];
  const hasStyles = palette.length > 0;
  const hasRawOverrides = rawMap.size > 0;

  const horizMergedCells = new Set<string>();
  for (const mg of merges) {
    if (mg.eCol > mg.sCol) {
      for (let r = mg.sRow; r <= mg.eRow; r++) {
        for (let c = mg.sCol; c <= mg.eCol; c++) {
          horizMergedCells.add(`${r}:${c}`);
        }
      }
    }
  }
  const maxColUnits = new Array<number>(totalCols).fill(0);

  for (let r = 0; r < totalRows; r++) {
    const rowCells = rowMap.get(r);
    const rowArr = new Array<string>(totalCols).fill("");
    if (rowCells) {
      for (const [c, val] of rowCells.entries()) {
        rowArr[c] = val;
        if (!horizMergedCells.has(`${r}:${c}`)) {
          const u = estimateTextUnits(val);
          if (u > maxColUnits[c]) maxColUnits[c] = u;
        }
      }
    }
    rows.push(rowArr);

    if (hasStyles) {
      const rs = styleIdxMap.get(r);
      const sArr = new Array<number | null>(totalCols).fill(null);
      if (rs) {
        for (const [c, sIdx] of rs.entries()) {
          if (c < totalCols) sArr[c] = sIdx;
        }
      }
      styleRows.push(sArr);
    }

    if (hasRawOverrides) {
      const rr = rawMap.get(r);
      const rArr = new Array<string | null>(totalCols).fill(null);
      if (rr) {
        for (const [c, rawV] of rr.entries()) {
          if (c < totalCols) rArr[c] = rawV;
        }
      }
      rawRows.push(rArr);
    }
  }

  const colWidths = new Array<number>(totalCols);
  for (let c = 0; c < totalCols; c++) {
    if (explicitColWidths[c]) {
      colWidths[c] = explicitColWidths[c];
    } else if (maxColUnits[c] > 0) {
      colWidths[c] = Math.max(72, Math.min(280, Math.round(maxColUnits[c] * 7.8 + 20)));
    } else {
      colWidths[c] = 112;
    }
  }

  return {
    name,
    rows,
    totalRows,
    totalCols,
    colWidths,
    merges,
    ...(hasStyles ? { styles: palette, styleRows } : {}),
    ...(hasRawOverrides ? { rawRows } : {}),
  };
}

export async function parseXlsxWorkbook(
  filePath: string,
  limits?: ZipLimits,
  workbookLimits?: WorkbookLimits,
): Promise<ParsedWorkbook> {
  const resolvedWorkbookLimits = resolveWorkbookLimits(workbookLimits);
  const zip = openZipFile(filePath, limits);
  const workbookXml = zip.readEntryText("xl/workbook.xml");
  if (!workbookXml) {
    throw new Error("无效的 .xlsx 文件：缺少 xl/workbook.xml");
  }

  const wbPrMatch = /<workbookPr\b([^>]*?)\/?>/.exec(workbookXml);
  const date1904 = Boolean(wbPrMatch && getXmlAttr(wbPrMatch[1], "date1904") === "1");

  const sharedStrings = parseSharedStrings(zip.readEntryText("xl/sharedStrings.xml"));
  const relsMap = parseWorkbookRels(zip.readEntryText("xl/_rels/workbook.xml.rels"));

  let themeColors = [...DEFAULT_THEME_COLORS];
  try {
    themeColors = parseThemeColors(zip.readEntryText("xl/theme/theme1.xml"));
  } catch {
    themeColors = [...DEFAULT_THEME_COLORS];
  }

  let parsedStyles: ParsedStyles = { numFmts: new Map(), cellXfs: [] };
  try {
    parsedStyles = parseStylesXml(zip.readEntryText("xl/styles.xml"), themeColors);
  } catch {
    parsedStyles = { numFmts: new Map(), cellXfs: [] };
  }

  const sheetEntries: Array<{ name: string; target: string }> = [];
  for (const sm of extractMatches(workbookXml, /<sheet\b([^>]*?)\/?>/g)) {
    const attrs = sm[1];
    const name = getXmlAttr(attrs, "name") || `Sheet${sheetEntries.length + 1}`;
    const rId = getXmlAttr(attrs, "r:id") || getXmlAttr(attrs, "id");
    const target = (rId && relsMap.get(rId)) || `xl/worksheets/sheet${sheetEntries.length + 1}.xml`;
    sheetEntries.push({ name, target });
  }

  if (sheetEntries.length === 0) {
    const fallbackSheets = zip
      .listNames()
      .filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n))
      .sort();
    for (let i = 0; i < fallbackSheets.length; i++) {
      sheetEntries.push({ name: `Sheet${i + 1}`, target: fallbackSheets[i] });
    }
  }

  const sheets: ParsedSheet[] = [];
  const summaries: SheetSummary[] = [];
  let totalWorkbookCells = 0;

  for (let i = 0; i < sheetEntries.length; i++) {
    const entry = sheetEntries[i];
    const sheetXml = zip.readEntryText(entry.target);
    if (!sheetXml) continue;
    const parsed = parseSheetXml(
      entry.name,
      sheetXml,
      sharedStrings,
      parsedStyles,
      date1904,
      resolvedWorkbookLimits,
      totalWorkbookCells,
    );
    totalWorkbookCells += parsed.totalRows * parsed.totalCols;
    sheets.push(parsed);
    summaries.push({
      name: parsed.name,
      index: sheets.length - 1,
      rowCount: parsed.totalRows,
      colCount: parsed.totalCols,
    });
  }

  if (sheets.length === 0) {
    throw new Error("未在工作簿中找到可解析的工作表");
  }

  return { sheets, summaries };
}

export function sliceSheetWindow(
  workbook: ParsedWorkbook,
  sheetIndex: number,
  rowOffset = 0,
  rowLimit = 200,
): SheetWindow {
  const safeIndex = Math.max(0, Math.min(sheetIndex, workbook.sheets.length - 1));
  const sheet = workbook.sheets[safeIndex];
  const safeOffset = Math.max(0, Math.min(rowOffset, sheet.totalRows));
  const rows = sheet.rows.slice(safeOffset, safeOffset + rowLimit);
  const styleRows = sheet.styleRows ? sheet.styleRows.slice(safeOffset, safeOffset + rowLimit) : undefined;
  const slicedRaw = sheet.rawRows ? sheet.rawRows.slice(safeOffset, safeOffset + rowLimit) : undefined;
  const hasAnyRawInWindow = Boolean(slicedRaw?.some((r) => r.some((cell) => cell !== null)));

  return {
    name: sheet.name,
    rows,
    totalRows: sheet.totalRows,
    totalCols: sheet.totalCols,
    rowOffset: safeOffset,
    colWidths: sheet.colWidths,
    merges: sheet.merges,
    ...(sheet.styles && styleRows ? { styles: sheet.styles, styleRows } : {}),
    ...(hasAnyRawInWindow && slicedRaw ? { rawRows: slicedRaw } : {}),
  };
}
