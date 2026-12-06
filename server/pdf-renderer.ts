import { execFile, spawn } from "node:child_process";
import os from "node:os";
import { promisify } from "node:util";
import type { PageDimension, PageTextLayer, TextLine, TextWord } from "../shared/contracts";
import { getCwebpCommand, getPdfinfoCommand, getPdftoppmCommand, getPdftotextCommand, probeCwebp } from "./tools";
import { decodeXmlEntities, getXmlAttr } from "./xml";

const execFileAsync = promisify(execFile);

const MAX_PAGE_CACHE_ENTRIES = 64;
const MAX_TEXT_LAYER_CACHE_ENTRIES = 64;
export const MAX_CONCURRENT_RENDERS = Math.min(4, Math.max(2, os.cpus().length));
export const MAX_QUEUED_PREFETCH_JOBS = 6;

export function jpegQualityForDpi(dpi: number): number {
  return dpi >= 180 ? 82 : 78;
}

export function webpQualityForDpi(dpi: number): number {
  return dpi >= 180 ? 82 : 75;
}

const MAX_RENDER_OUTPUT_BYTES = 16 * 1024 * 1024;

export interface PdfMetadata {
  pageCount: number;
  pages: PageDimension[];
}

export interface RenderedPage {
  page: number;
  dpi: number;
  dataUri: string;
  widthPt: number;
  heightPt: number;
  cacheHit: boolean;
  renderMs: number;
}

interface CacheEntry {
  dataUri: string;
  widthPt: number;
  heightPt: number;
}

class LruCache<V> {
  private readonly map = new Map<string, V>();

  constructor(private readonly maxEntries: number) {}

  get(key: string): V | undefined {
    const val = this.map.get(key);
    if (val === undefined) return undefined;
    this.map.delete(key);
    this.map.set(key, val);
    return val;
  }

  set(key: string, val: V): void {
    if (this.map.has(key)) {
      this.map.delete(key);
    } else if (this.map.size >= this.maxEntries) {
      const oldestKey = this.map.keys().next().value;
      if (oldestKey !== undefined) {
        this.map.delete(oldestKey);
      }
    }
    this.map.set(key, val);
  }

  has(key: string): boolean {
    return this.map.has(key);
  }

  get size(): number {
    return this.map.size;
  }

  clear(): void {
    this.map.clear();
  }
}

const pageCache = new LruCache<CacheEntry>(MAX_PAGE_CACHE_ENTRIES);
const textLayerCache = new LruCache<PageTextLayer>(MAX_TEXT_LAYER_CACHE_ENTRIES);
const inFlightTextLayers = new Map<string, Promise<PageTextLayer>>();

export function getPdfPageCacheSize(): number {
  return pageCache.size;
}

export function clearPdfPageCache(): void {
  pageCache.clear();
}

export function getPdfTextLayerCacheSize(): number {
  return textLayerCache.size;
}

export function clearPdfTextLayerCache(): void {
  textLayerCache.clear();
}

export async function inspectPdf(pdfPath: string): Promise<PdfMetadata> {
  const { stdout } = await execFileAsync(getPdfinfoCommand(), ["-f", "1", "-l", "1000", pdfPath], {
    timeout: 15_000,
    maxBuffer: 2 * 1024 * 1024,
  });

  let pageCount = 1;
  let defaultWidth = 595.28;
  let defaultHeight = 841.89;
  const perPage = new Map<number, { widthPt: number; heightPt: number }>();

  for (const line of stdout.split(/\r?\n/)) {
    const pagesMatch = /^Pages:\s+(\d+)/i.exec(line);
    if (pagesMatch) {
      pageCount = Math.max(1, Number.parseInt(pagesMatch[1], 10));
      continue;
    }

    const defaultSizeMatch = /^Page size:\s+([\d.]+)\s+x\s+([\d.]+)\s+pts/i.exec(line);
    if (defaultSizeMatch) {
      defaultWidth = Number.parseFloat(defaultSizeMatch[1]) || defaultWidth;
      defaultHeight = Number.parseFloat(defaultSizeMatch[2]) || defaultHeight;
      continue;
    }

    const pageSizeMatch = /^Page\s+(\d+)\s+size:\s+([\d.]+)\s+x\s+([\d.]+)\s+pts/i.exec(line);
    if (pageSizeMatch) {
      const p = Number.parseInt(pageSizeMatch[1], 10);
      const w = Number.parseFloat(pageSizeMatch[2]) || defaultWidth;
      const h = Number.parseFloat(pageSizeMatch[3]) || defaultHeight;
      perPage.set(p, { widthPt: w, heightPt: h });
    }
  }

  const pages: PageDimension[] = [];
  for (let p = 1; p <= pageCount; p++) {
    const dim = perPage.get(p);
    pages.push({
      page: p,
      widthPt: dim?.widthPt ?? defaultWidth,
      heightPt: dim?.heightPt ?? defaultHeight,
    });
  }

  return { pageCount, pages };
}

interface RenderJob {
  key: string;
  pdfPath: string;
  page: number;
  dpi: number;
  widthPt: number;
  heightPt: number;
  priority: number; // 0 = interactive, 1 = background prefetch
  resolve: (entry: CacheEntry) => void;
  reject: (err: Error) => void;
}

const renderQueue: RenderJob[] = [];
const inFlightRenders = new Map<string, Promise<CacheEntry>>();
let activeWorkers = 0;

function runPdftoppmToJpegBuffer(pdfPath: string, page: number, dpi: number): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const args = [
      "-jpeg",
      "-jpegopt",
      `quality=${jpegQualityForDpi(dpi)}`,
      "-r",
      String(dpi),
      "-f",
      String(page),
      "-l",
      String(page),
      pdfPath,
    ];
    const child = spawn(getPdftoppmCommand(), args, { stdio: ["ignore", "pipe", "pipe"] });
    const chunks: Buffer[] = [];
    const errChunks: Buffer[] = [];
    let totalBytes = 0;
    let settled = false;

    const finishError = (err: Error) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (!child.killed) child.kill("SIGKILL");
      reject(err);
    };

    const timer = setTimeout(() => {
      finishError(new Error(`pdftoppm timed out on page ${page}`));
    }, 30_000);

    child.stdout.on("data", (chunk: Buffer) => {
      totalBytes += chunk.length;
      if (totalBytes > MAX_RENDER_OUTPUT_BYTES) {
        finishError(new Error(`pdftoppm output exceeded ${MAX_RENDER_OUTPUT_BYTES} bytes on page ${page}`));
        return;
      }
      chunks.push(chunk);
    });
    child.stderr.on("data", (chunk: Buffer) => {
      if (errChunks.length < 32) errChunks.push(chunk);
    });
    child.on("error", (err) => {
      finishError(err);
    });
    child.on("close", (code) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (code !== 0) {
        const errMsg = Buffer.concat(errChunks).toString("utf8").trim();
        reject(new Error(`pdftoppm exited with code ${code}: ${errMsg}`));
        return;
      }
      const out = Buffer.concat(chunks);
      if (out.length === 0) {
        reject(new Error(`pdftoppm returned empty output for page ${page}`));
        return;
      }
      resolve(out);
    });
  });
}

function runPdftoppmToWebpBuffer(pdfPath: string, page: number, dpi: number): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const ppmArgs = ["-r", String(dpi), "-f", String(page), "-l", String(page), pdfPath];
    const webpArgs = [
      "-q",
      String(webpQualityForDpi(dpi)),
      "-m",
      "2",
      "-mt",
      "-quiet",
      "-o",
      "-",
      "--",
      "-",
    ];

    const ppm = spawn(getPdftoppmCommand(), ppmArgs, { stdio: ["ignore", "pipe", "pipe"] });
    const cwebp = spawn(getCwebpCommand(), webpArgs, { stdio: ["pipe", "pipe", "pipe"] });

    const outChunks: Buffer[] = [];
    const ppmErrChunks: Buffer[] = [];
    const webpErrChunks: Buffer[] = [];
    let totalBytes = 0;
    let settled = false;
    let ppmClosed = false;
    let webpClosed = false;
    let ppmCode: number | null = null;
    let webpCode: number | null = null;

    const cleanupProcesses = () => {
      ppm.stdout.unpipe(cwebp.stdin);
      if (!ppm.killed) ppm.kill("SIGKILL");
      if (!cwebp.killed) cwebp.kill("SIGKILL");
      cwebp.stdin.destroy();
    };

    const fail = (err: Error) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      cleanupProcesses();
      reject(err);
    };

    const timer = setTimeout(() => {
      fail(new Error(`WebP render pipeline timed out on page ${page}`));
    }, 30_000);

    ppm.stdout.pipe(cwebp.stdin);

    cwebp.stdin.on("error", () => {
      // Ignore EPIPE when cwebp exits early; close handler will report actual status
    });
    ppm.stderr.on("data", (chunk: Buffer) => {
      if (ppmErrChunks.length < 32) ppmErrChunks.push(chunk);
    });
    cwebp.stderr.on("data", (chunk: Buffer) => {
      if (webpErrChunks.length < 32) webpErrChunks.push(chunk);
    });

    cwebp.stdout.on("data", (chunk: Buffer) => {
      totalBytes += chunk.length;
      if (totalBytes > MAX_RENDER_OUTPUT_BYTES) {
        fail(new Error(`cwebp output exceeded ${MAX_RENDER_OUTPUT_BYTES} bytes on page ${page}`));
        return;
      }
      outChunks.push(chunk);
    });

    ppm.on("error", (err) => fail(err));
    cwebp.on("error", (err) => fail(err));

    const tryFinish = () => {
      if (settled || !ppmClosed || !webpClosed) return;
      settled = true;
      clearTimeout(timer);
      if (ppmCode !== 0) {
        const msg = Buffer.concat(ppmErrChunks).toString("utf8").trim();
        reject(new Error(`pdftoppm exited with code ${ppmCode}: ${msg}`));
        return;
      }
      if (webpCode !== 0) {
        const msg = Buffer.concat(webpErrChunks).toString("utf8").trim();
        reject(new Error(`cwebp exited with code ${webpCode}: ${msg}`));
        return;
      }
      const out = Buffer.concat(outChunks);
      if (out.length === 0) {
        reject(new Error(`cwebp returned empty output for page ${page}`));
        return;
      }
      resolve(out);
    };

    ppm.on("close", (code) => {
      ppmClosed = true;
      ppmCode = code;
      if (code !== 0 && !settled) {
        cwebp.stdin.end();
      }
      tryFinish();
    });

    cwebp.on("close", (code) => {
      webpClosed = true;
      webpCode = code;
      if (code !== 0 && !settled && !ppmClosed) {
        if (!ppm.killed) ppm.kill("SIGKILL");
      }
      tryFinish();
    });
  });
}

async function renderPageDataUri(pdfPath: string, page: number, dpi: number): Promise<string> {
  const cwebpProbe = await probeCwebp();
  if (cwebpProbe.available) {
    try {
      const webpBuf = await runPdftoppmToWebpBuffer(pdfPath, page, dpi);
      return `data:image/webp;base64,${webpBuf.toString("base64")}`;
    } catch {
      // Seamless fallback to JPEG if cwebp fails on a specific page or environment
    }
  }
  const jpgBuf = await runPdftoppmToJpegBuffer(pdfPath, page, dpi);
  return `data:image/jpeg;base64,${jpgBuf.toString("base64")}`;
}

function drainQueue(): void {
  while (activeWorkers < MAX_CONCURRENT_RENDERS && renderQueue.length > 0) {
    const job = renderQueue.shift()!;
    activeWorkers++;
    renderPageDataUri(job.pdfPath, job.page, job.dpi)
      .then((dataUri) => {
        const entry: CacheEntry = {
          dataUri,
          widthPt: job.widthPt,
          heightPt: job.heightPt,
        };
        pageCache.set(job.key, entry);
        job.resolve(entry);
      })
      .catch((err) => {
        job.reject(err instanceof Error ? err : new Error(String(err)));
      })
      .finally(() => {
        activeWorkers--;
        inFlightRenders.delete(job.key);
        drainQueue();
      });
  }
}

function trimPrefetchQueue(maxPrefetch = MAX_QUEUED_PREFETCH_JOBS): number {
  let prefetchCount = 0;
  for (const job of renderQueue) {
    if (job.priority > 0) prefetchCount++;
  }
  let evicted = 0;
  while (prefetchCount > maxPrefetch) {
    const oldestPrefetchIdx = renderQueue.findIndex((j) => j.priority > 0);
    if (oldestPrefetchIdx === -1) break;
    const [removed] = renderQueue.splice(oldestPrefetchIdx, 1);
    prefetchCount--;
    evicted++;
    inFlightRenders.delete(removed.key);
    removed.reject(new Error(`Prefetch job evicted for page ${removed.page}`));
  }
  return evicted;
}

export function getRenderQueueSnapshot(): {
  activeWorkers: number;
  queuedKeys: string[];
  queuedHighCount: number;
  queuedPrefetchCount: number;
  maxConcurrent: number;
} {
  let queuedHighCount = 0;
  let queuedPrefetchCount = 0;
  for (const j of renderQueue) {
    if (j.priority === 0) queuedHighCount++;
    else queuedPrefetchCount++;
  }
  return {
    activeWorkers,
    queuedKeys: renderQueue.map((j) => j.key),
    queuedHighCount,
    queuedPrefetchCount,
    maxConcurrent: MAX_CONCURRENT_RENDERS,
  };
}

function enqueueRender(
  cacheKey: string,
  pdfPath: string,
  page: number,
  dpi: number,
  widthPt: number,
  heightPt: number,
  priority: number,
): Promise<CacheEntry> {
  const existing = inFlightRenders.get(cacheKey);
  if (existing) {
    if (priority === 0) {
      const queuedIdx = renderQueue.findIndex((j) => j.key === cacheKey);
      if (queuedIdx !== -1) {
        const [item] = renderQueue.splice(queuedIdx, 1);
        item.priority = 0;
        const firstLow = renderQueue.findIndex((j) => j.priority > 0);
        if (firstLow === -1) renderQueue.push(item);
        else renderQueue.splice(firstLow, 0, item);
      }
      trimPrefetchQueue(MAX_QUEUED_PREFETCH_JOBS);
    }
    return existing;
  }

  const promise = new Promise<CacheEntry>((resolve, reject) => {
    const job: RenderJob = {
      key: cacheKey,
      pdfPath,
      page,
      dpi,
      widthPt,
      heightPt,
      priority,
      resolve,
      reject,
    };

    if (priority === 0) {
      const firstLow = renderQueue.findIndex((j) => j.priority > 0);
      if (firstLow === -1) renderQueue.push(job);
      else renderQueue.splice(firstLow, 0, job);
      trimPrefetchQueue(MAX_QUEUED_PREFETCH_JOBS);
    } else {
      renderQueue.push(job);
      trimPrefetchQueue(MAX_QUEUED_PREFETCH_JOBS);
    }
    drainQueue();
  });

  inFlightRenders.set(cacheKey, promise);
  return promise;
}

export function scheduleInitialWarmup(
  docKey: string,
  pdfPath: string,
  pages: PageDimension[],
  dpi = 144,
  maxPages = 4,
): void {
  const count = Math.min(maxPages, pages.length);
  for (let targetPage = 1; targetPage <= count; targetPage++) {
    const cacheKey = `${docKey}|${targetPage}|${dpi}`;
    if (pageCache.has(cacheKey) || inFlightRenders.has(cacheKey)) continue;
    const dim = pages[targetPage - 1];
    if (!dim) continue;
    void enqueueRender(cacheKey, pdfPath, targetPage, dpi, dim.widthPt, dim.heightPt, 1).catch(() => {});
  }
}

export function schedulePrefetch(
  docKey: string,
  pdfPath: string,
  pages: PageDimension[],
  currentPage: number,
  dpi: number,
): void {
  const candidates = [currentPage + 1, currentPage + 2, currentPage - 1].filter(
    (p) => p >= 1 && p <= pages.length,
  );
  for (const targetPage of candidates) {
    const cacheKey = `${docKey}|${targetPage}|${dpi}`;
    if (pageCache.has(cacheKey) || inFlightRenders.has(cacheKey)) continue;
    const dim = pages[targetPage - 1];
    void enqueueRender(cacheKey, pdfPath, targetPage, dpi, dim.widthPt, dim.heightPt, 1).catch(() => {});
  }
}

export async function renderPdfPage(
  docKey: string,
  pdfPath: string,
  pages: PageDimension[],
  page: number,
  dpi: number,
  prefetch: boolean,
): Promise<RenderedPage> {
  const startedAt = Date.now();
  const safePage = Math.max(1, Math.min(page, pages.length));
  const dim = pages[safePage - 1] ?? { page: safePage, widthPt: 595.28, heightPt: 841.89 };
  const cacheKey = `${docKey}|${safePage}|${dpi}`;

  const cached = pageCache.get(cacheKey);
  if (cached) {
    if (prefetch) {
      schedulePrefetch(docKey, pdfPath, pages, safePage, dpi);
    }
    return {
      page: safePage,
      dpi,
      dataUri: cached.dataUri,
      widthPt: cached.widthPt,
      heightPt: cached.heightPt,
      cacheHit: true,
      renderMs: Date.now() - startedAt,
    };
  }

  const entry = await enqueueRender(cacheKey, pdfPath, safePage, dpi, dim.widthPt, dim.heightPt, 0);
  if (prefetch) {
    schedulePrefetch(docKey, pdfPath, pages, safePage, dpi);
  }

  return {
    page: safePage,
    dpi,
    dataUri: entry.dataUri,
    widthPt: entry.widthPt,
    heightPt: entry.heightPt,
    cacheHit: false,
    renderMs: Date.now() - startedAt,
  };
}

export function parseBboxLayoutXml(
  xml: string,
  page: number,
  fallbackWidthPt: number,
  fallbackHeightPt: number,
): PageTextLayer {
  let widthPt = fallbackWidthPt;
  let heightPt = fallbackHeightPt;

  const pageMatch = /<page\b([^>]*)>/i.exec(xml);
  if (pageMatch) {
    const w = Number.parseFloat(getXmlAttr(pageMatch[1], "width") ?? "");
    const h = Number.parseFloat(getXmlAttr(pageMatch[1], "height") ?? "");
    if (Number.isFinite(w) && w > 0) widthPt = w;
    if (Number.isFinite(h) && h > 0) heightPt = h;
  }

  const lines: TextLine[] = [];
  const lineRe = /<line\b([^>]*)>([\s\S]*?)<\/line>/gi;
  const wordRe = /<word\b([^>]*)>([\s\S]*?)<\/word>/gi;

  let lineMatch: RegExpExecArray | null;
  while ((lineMatch = lineRe.exec(xml)) !== null) {
    const lineAttrs = lineMatch[1];
    const lineBody = lineMatch[2];
    const words: TextWord[] = [];

    wordRe.lastIndex = 0;
    let wordMatch: RegExpExecArray | null;
    while ((wordMatch = wordRe.exec(lineBody)) !== null) {
      const attrs = wordMatch[1];
      const text = decodeXmlEntities(wordMatch[2]);
      if (!text) continue;

      const xMin = Number.parseFloat(getXmlAttr(attrs, "xMin") ?? "");
      const yMin = Number.parseFloat(getXmlAttr(attrs, "yMin") ?? "");
      const xMax = Number.parseFloat(getXmlAttr(attrs, "xMax") ?? "");
      const yMax = Number.parseFloat(getXmlAttr(attrs, "yMax") ?? "");
      if (
        !Number.isFinite(xMin) ||
        !Number.isFinite(yMin) ||
        !Number.isFinite(xMax) ||
        !Number.isFinite(yMax)
      ) {
        continue;
      }

      words.push({
        xMin: Math.max(0, xMin),
        yMin: Math.max(0, yMin),
        xMax: Math.max(xMin, xMax),
        yMax: Math.max(yMin, yMax),
        text,
      });
    }

    if (words.length === 0) continue;

    let lxMin = Number.parseFloat(getXmlAttr(lineAttrs, "xMin") ?? "");
    let lyMin = Number.parseFloat(getXmlAttr(lineAttrs, "yMin") ?? "");
    let lxMax = Number.parseFloat(getXmlAttr(lineAttrs, "xMax") ?? "");
    let lyMax = Number.parseFloat(getXmlAttr(lineAttrs, "yMax") ?? "");

    if (!Number.isFinite(lxMin)) lxMin = Math.min(...words.map((w) => w.xMin));
    if (!Number.isFinite(lyMin)) lyMin = Math.min(...words.map((w) => w.yMin));
    if (!Number.isFinite(lxMax)) lxMax = Math.max(...words.map((w) => w.xMax));
    if (!Number.isFinite(lyMax)) lyMax = Math.max(...words.map((w) => w.yMax));

    lines.push({
      xMin: Math.max(0, lxMin),
      yMin: Math.max(0, lyMin),
      xMax: Math.max(lxMin, lxMax),
      yMax: Math.max(lyMin, lyMax),
      words,
    });
  }

  return { page, widthPt, heightPt, lines };
}

export async function getPdfPageTextLayer(
  docKey: string,
  pdfPath: string,
  pages: PageDimension[],
  page: number,
): Promise<PageTextLayer> {
  const safePage = Math.max(1, Math.min(page, pages.length));
  const dim = pages[safePage - 1] ?? { page: safePage, widthPt: 595.28, heightPt: 841.89 };
  const cacheKey = `${docKey}|${safePage}`;

  const cached = textLayerCache.get(cacheKey);
  if (cached) {
    return cached;
  }

  const existing = inFlightTextLayers.get(cacheKey);
  if (existing) {
    return existing;
  }

  const promise = execFileAsync(
    getPdftotextCommand(),
    ["-bbox-layout", "-f", String(safePage), "-l", String(safePage), pdfPath, "-"],
    { timeout: 15_000, maxBuffer: 4 * 1024 * 1024 },
  )
    .then(({ stdout }) => {
      const parsed = parseBboxLayoutXml(stdout, safePage, dim.widthPt, dim.heightPt);
      textLayerCache.set(cacheKey, parsed);
      return parsed;
    })
    .finally(() => {
      inFlightTextLayers.delete(cacheKey);
    });

  inFlightTextLayers.set(cacheKey, promise);
  return promise;
}

export async function getPdfPageText(pdfPath: string, page: number): Promise<string> {
  const { stdout } = await execFileAsync(
    getPdftotextCommand(),
    ["-f", String(page), "-l", String(page), pdfPath, "-"],
    { timeout: 15_000, maxBuffer: 2 * 1024 * 1024 },
  );
  return stdout.trim();
}

export async function searchPdfText(
  pdfPath: string,
  query: string,
): Promise<{ matches: Array<{ page: number; snippet: string }>; totalMatches: number }> {
  const { stdout } = await execFileAsync(getPdftotextCommand(), [pdfPath, "-"], {
    timeout: 30_000,
    maxBuffer: 16 * 1024 * 1024,
  });
  const pages = stdout.split("\f");
  if (!query) return { matches: [], totalMatches: 0 };
  const lowerQuery = query.toLowerCase();
  const matches: Array<{ page: number; snippet: string }> = [];
  let totalMatches = 0;

  for (let i = 0; i < pages.length; i++) {
    const pageText = pages[i];
    if (!pageText) continue;
    const lowerText = pageText.toLowerCase();
    let idx = lowerText.indexOf(lowerQuery);
    if (idx === -1) continue;

    while (idx !== -1) {
      totalMatches++;
      if (matches.length < 50) {
        const start = Math.max(0, idx - 40);
        const end = Math.min(pageText.length, idx + query.length + 60);
        const snippet = pageText.slice(start, end).replace(/\s+/g, " ").trim();
        matches.push({ page: i + 1, snippet });
      }
      idx = lowerText.indexOf(lowerQuery, idx + query.length);
    }
  }

  return { matches, totalMatches };
}
