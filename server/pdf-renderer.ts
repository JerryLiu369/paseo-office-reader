import { execFile, spawn } from "node:child_process";
import { promisify } from "node:util";
import type { PageDimension } from "../shared/contracts";
import { getPdfinfoCommand, getPdftoppmCommand, getPdftotextCommand } from "./tools";

const execFileAsync = promisify(execFile);

const MAX_PAGE_CACHE_ENTRIES = 64;
const MAX_CONCURRENT_RENDERS = 2;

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

class PageLruCache {
  private readonly map = new Map<string, CacheEntry>();

  constructor(private readonly maxEntries: number) {}

  get(key: string): CacheEntry | undefined {
    const val = this.map.get(key);
    if (!val) return undefined;
    this.map.delete(key);
    this.map.set(key, val);
    return val;
  }

  set(key: string, val: CacheEntry): void {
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

const pageCache = new PageLruCache(MAX_PAGE_CACHE_ENTRIES);

export function getPdfPageCacheSize(): number {
  return pageCache.size;
}

export function clearPdfPageCache(): void {
  pageCache.clear();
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
      "quality=88",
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

    const timer = setTimeout(() => {
      child.kill("SIGKILL");
      reject(new Error(`pdftoppm timed out on page ${page}`));
    }, 30_000);

    child.stdout.on("data", (chunk: Buffer) => chunks.push(chunk));
    child.stderr.on("data", (chunk: Buffer) => errChunks.push(chunk));
    child.on("error", (err) => {
      clearTimeout(timer);
      reject(err);
    });
    child.on("close", (code) => {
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

function drainQueue(): void {
  while (activeWorkers < MAX_CONCURRENT_RENDERS && renderQueue.length > 0) {
    const job = renderQueue.shift()!;
    activeWorkers++;
    runPdftoppmToJpegBuffer(job.pdfPath, job.page, job.dpi)
      .then((buf) => {
        const entry: CacheEntry = {
          dataUri: `data:image/jpeg;base64,${buf.toString("base64")}`,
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
      if (queuedIdx > 0) {
        const [item] = renderQueue.splice(queuedIdx, 1);
        item.priority = 0;
        const firstLow = renderQueue.findIndex((j) => j.priority > 0);
        if (firstLow === -1) renderQueue.push(item);
        else renderQueue.splice(firstLow, 0, item);
      }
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
    } else {
      renderQueue.push(job);
    }
    drainQueue();
  });

  inFlightRenders.set(cacheKey, promise);
  return promise;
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
