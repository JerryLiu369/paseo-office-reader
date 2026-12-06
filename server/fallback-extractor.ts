import { readFileSync, statSync } from "node:fs";
import path from "node:path";
import type { FallbackSection } from "../shared/contracts";
import { decodeXmlEntities, extractMatches, getXmlAttr, stripXmlTags } from "./xml";
import { ArchiveLimitError, MAX_ARCHIVE_FILE_BYTES, openZipFile, ZipArchive, type ZipLimits } from "./zip";

export interface FallbackPreview {
  title: string;
  sections: FallbackSection[];
  truncated: boolean;
  limitError?: string;
}

const MAX_SECTIONS = 400;

function extractDocxParagraphText(pXml: string): string {
  const parts: string[] = [];
  const tokenRe = /<(?:w:t|m:t|w:tab|w:br)\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:w:t|m:t)>)/g;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(pXml)) !== null) {
    const full = m[0];
    if (full.startsWith("<w:tab")) {
      parts.push("\t");
    } else if (full.startsWith("<w:br")) {
      parts.push("\n");
    } else if (m[1] !== undefined) {
      parts.push(decodeXmlEntities(m[1]));
    }
  }
  return parts.join("").trim();
}

function extractDocxSections(zip: ZipArchive): FallbackPreview {
  const docXml = zip.readEntryText("word/document.xml");
  if (!docXml) {
    return {
      title: "Word 文档轻量预览",
      sections: [{ type: "note", text: "未找到 word/document.xml" }],
      truncated: false,
    };
  }

  const sections: FallbackSection[] = [];
  let truncated = false;

  const bodyMatch = /<w:body\b[^>]*>([\s\S]*)<\/w:body>/.exec(docXml);
  const body = bodyMatch ? bodyMatch[1] : docXml;

  const blockRe = /<w:p\b[^>]*>[\s\S]*?<\/w:p>|<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g;
  let m: RegExpExecArray | null;
  while ((m = blockRe.exec(body)) !== null) {
    if (sections.length >= MAX_SECTIONS) {
      truncated = true;
      break;
    }

    const block = m[0];
    if (block.startsWith("<w:tbl")) {
      const rows: string[][] = [];
      for (const tr of extractMatches(block, /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g)) {
        const cells: string[] = [];
        for (const tc of extractMatches(tr[1], /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g)) {
          const pTexts = extractMatches(tc[1], /<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)
            .map((p) => extractDocxParagraphText(p[0]))
            .filter(Boolean);
          cells.push(pTexts.join(" / "));
        }
        if (cells.length > 0) rows.push(cells);
      }
      if (rows.length > 0) {
        sections.push({ type: "table", rows });
      }
      continue;
    }

    const text = extractDocxParagraphText(block);
    if (!text) continue;

    const pStyleMatch = /<w:pStyle\b([^>]*?)\/?>/.exec(block);
    const styleVal = pStyleMatch ? getXmlAttr(pStyleMatch[1], "w:val") || "" : "";
    const isHeading = /^(Heading|Title|Subtitle|\d+|标题)/i.test(styleVal);

    sections.push({
      type: isHeading ? "heading" : "paragraph",
      text,
    });
  }

  return {
    title: "Word 文档轻量预览",
    sections,
    truncated,
  };
}

function extractPptxSections(zip: ZipArchive): FallbackPreview {
  const slideNames = zip
    .listNames()
    .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
    .sort((a, b) => {
      const na = Number.parseInt(/slide(\d+)\.xml/i.exec(a)?.[1] || "0", 10);
      const nb = Number.parseInt(/slide(\d+)\.xml/i.exec(b)?.[1] || "0", 10);
      return na - nb;
    });

  const sections: FallbackSection[] = [];
  let truncated = false;

  for (let i = 0; i < slideNames.length; i++) {
    if (sections.length >= MAX_SECTIONS) {
      truncated = true;
      break;
    }
    const xml = zip.readEntryText(slideNames[i]);
    if (!xml) continue;
    const lines: string[] = [];
    for (const p of extractMatches(xml, /<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g)) {
      const t = extractMatches(p[1], /<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g)
        .map((m) => decodeXmlEntities(m[1]))
        .join("")
        .trim();
      if (t) lines.push(t);
    }

    sections.push({
      type: "slide",
      title: `幻灯片 ${i + 1}${lines[0] ? ` · ${lines[0].slice(0, 60)}` : ""}`,
      text: lines.join("\n") || "（空白幻灯片或仅含图片/图形）",
    });
  }

  return {
    title: "PowerPoint 轻量预览",
    sections,
    truncated,
  };
}

function extractBinaryLegacyText(filePath: string, format: string, maxFileBytes = MAX_ARCHIVE_FILE_BYTES): FallbackPreview {
  const st = statSync(filePath);
  if (st.size > maxFileBytes) {
    throw new ArchiveLimitError(
      `文档文件过大 (${(st.size / (1024 * 1024)).toFixed(1)} MiB > 上限 ${(maxFileBytes / (1024 * 1024)).toFixed(1)} MiB)`,
      { kind: "file_size", limit: maxFileBytes, actual: st.size },
    );
  }
  const buf = readFileSync(filePath);
  const utf16Runs = buf
    .toString("utf16le")
    .match(/[\u4e00-\u9fffA-Za-z0-9，。！？、；：“”‘’（）().,:;!?%+\-_/ ]{6,}/g);
  const asciiRuns = buf
    .toString("latin1")
    .match(/[A-Za-z0-9.,:;!?()\[\]\-_/ ]{12,}/g);

  const combined = [...(utf16Runs || []), ...(asciiRuns || [])]
    .map((s) => s.replace(/\s+/g, " ").trim())
    .filter((s) => s.length >= 6);

  const deduped = Array.from(new Set(combined)).slice(0, 120);
  const sections: FallbackSection[] =
    deduped.length > 0
      ? deduped.map((text) => ({ type: "paragraph" as const, text }))
      : [{ type: "note", text: `未能从旧版二进制 .${format} 中提取可读文本，请安装 LibreOffice 以获得完整渲染。` }];

  return {
    title: `${format.toUpperCase()} 二进制轻量预览`,
    sections,
    truncated: combined.length > 120,
  };
}

export async function extractFallbackPreview(
  filePath: string,
  ext: string,
  limits?: ZipLimits,
): Promise<FallbackPreview> {
  const format = ext.toLowerCase().replace(/^\./, "") || path.extname(filePath).slice(1).toLowerCase();
  try {
    if (format === "docx") {
      const zip = openZipFile(filePath, limits);
      return extractDocxSections(zip);
    }
    if (format === "pptx") {
      const zip = openZipFile(filePath, limits);
      return extractPptxSections(zip);
    }
    if (format === "doc" || format === "ppt") {
      return extractBinaryLegacyText(filePath, format, limits?.maxFileBytes ?? MAX_ARCHIVE_FILE_BYTES);
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (err instanceof ArchiveLimitError) {
      return {
        title: `${format.toUpperCase()} 轻量预览`,
        sections: [{ type: "note", text: `文档超出安全解析上限，已中止预览: ${msg}` }],
        truncated: false,
        limitError: msg,
      };
    }
    return {
      title: `${format.toUpperCase()} 轻量预览`,
      sections: [{ type: "note", text: `轻量解析失败: ${msg}` }],
      truncated: false,
    };
  }

  return {
    title: `${format.toUpperCase()} 轻量预览`,
    sections: [{ type: "note", text: stripXmlTags(`暂不支持该格式的轻量回退: .${format}`) }],
    truncated: false,
  };
}
