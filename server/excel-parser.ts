import type { SheetSummary, SheetWindow } from "../shared/contracts";
import { decodeXmlEntities, extractMatches, getXmlAttr, stripXmlTags } from "./xml";
import { openZipFile, type ZipLimits } from "./zip";

export interface ParsedSheet {
  name: string;
  rows: string[][];
  totalRows: number;
  totalCols: number;
  colWidths: number[];
  merges: Array<{ sRow: number; sCol: number; eRow: number; eCol: number }>;
}

export interface ParsedWorkbook {
  sheets: ParsedSheet[];
  summaries: SheetSummary[];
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

function parseSheetXml(name: string, xml: string, sharedStrings: string[]): ParsedSheet {
  const colWidths: number[] = [];
  for (const cm of extractMatches(xml, /<col\b([^>]*?)\/?>/g)) {
    const attrs = cm[1];
    const min = Number.parseInt(getXmlAttr(attrs, "min") || "1", 10);
    const max = Number.parseInt(getXmlAttr(attrs, "max") || String(min), 10);
    const width = Number.parseFloat(getXmlAttr(attrs, "width") || "12");
    if (Number.isFinite(min) && Number.isFinite(max) && Number.isFinite(width)) {
      const px = Math.max(64, Math.min(360, Math.round(width * 8.5)));
      for (let c = min - 1; c <= max - 1 && c < 500; c++) {
        colWidths[c] = px;
      }
    }
  }

  const merges: Array<{ sRow: number; sCol: number; eRow: number; eCol: number }> = [];
  for (const mm of extractMatches(xml, /<mergeCell\b([^>]*?)\/?>/g)) {
    const ref = getXmlAttr(mm[1], "ref");
    if (!ref || !ref.includes(":")) continue;
    const [a, b] = ref.split(":");
    const start = parseCellRef(a);
    const end = parseCellRef(b);
    if (start && end) {
      merges.push({ sRow: start.row, sCol: start.col, eRow: end.row, eCol: end.col });
    }
  }

  const rowMap = new Map<number, Map<number, string>>();
  let maxRow = -1;
  let maxCol = -1;

  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let m: RegExpExecArray | null;
  while ((m = cellRe.exec(xml)) !== null) {
    const attrs = m[1];
    const body = m[2] || "";
    const ref = getXmlAttr(attrs, "r");
    if (!ref) continue;
    const pos = parseCellRef(ref);
    if (!pos) continue;

    const cellType = getXmlAttr(attrs, "t") || "";
    let value = "";

    if (cellType === "inlineStr") {
      const tParts = extractMatches(body, /<t\b[^>]*>([\s\S]*?)<\/t>/g);
      value = tParts.length > 0 ? tParts.map((t) => decodeXmlEntities(t[1])).join("") : stripXmlTags(body);
    } else {
      const vMatch = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body);
      const rawVal = vMatch ? decodeXmlEntities(vMatch[1]) : "";
      if (cellType === "s") {
        const idx = Number.parseInt(rawVal, 10);
        value = Number.isFinite(idx) && idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : rawVal;
      } else if (cellType === "b") {
        value = rawVal === "1" ? "TRUE" : "FALSE";
      } else {
        value = rawVal;
      }
    }

    if (value !== "") {
      let rowCells = rowMap.get(pos.row);
      if (!rowCells) {
        rowCells = new Map<number, string>();
        rowMap.set(pos.row, rowCells);
      }
      rowCells.set(pos.col, value);
      if (pos.row > maxRow) maxRow = pos.row;
      if (pos.col > maxCol) maxCol = pos.col;
    }
  }

  const totalRows = Math.max(0, maxRow + 1);
  const totalCols = Math.max(0, maxCol + 1);
  const rows: string[][] = [];

  for (let r = 0; r < totalRows; r++) {
    const rowCells = rowMap.get(r);
    const rowArr = new Array<string>(totalCols).fill("");
    if (rowCells) {
      for (const [c, val] of rowCells.entries()) {
        rowArr[c] = val;
      }
    }
    rows.push(rowArr);
  }

  for (let c = 0; c < totalCols; c++) {
    if (!colWidths[c]) colWidths[c] = 112;
  }

  return {
    name,
    rows,
    totalRows,
    totalCols,
    colWidths: colWidths.slice(0, totalCols),
    merges,
  };
}

export async function parseXlsxWorkbook(filePath: string, limits?: ZipLimits): Promise<ParsedWorkbook> {
  const zip = openZipFile(filePath, limits);
  const workbookXml = zip.readEntryText("xl/workbook.xml");
  if (!workbookXml) {
    throw new Error("无效的 .xlsx 文件：缺少 xl/workbook.xml");
  }

  const sharedStrings = parseSharedStrings(zip.readEntryText("xl/sharedStrings.xml"));
  const relsMap = parseWorkbookRels(zip.readEntryText("xl/_rels/workbook.xml.rels"));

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

  for (let i = 0; i < sheetEntries.length; i++) {
    const entry = sheetEntries[i];
    const sheetXml = zip.readEntryText(entry.target);
    if (!sheetXml) continue;
    const parsed = parseSheetXml(entry.name, sheetXml, sharedStrings);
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
  return {
    name: sheet.name,
    rows,
    totalRows: sheet.totalRows,
    totalCols: sheet.totalCols,
    rowOffset: safeOffset,
    colWidths: sheet.colWidths,
    merges: sheet.merges,
  };
}
