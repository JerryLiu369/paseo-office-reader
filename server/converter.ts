import { execFile } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { copyFile, mkdir, mkdtemp, readdir, rename, rm, stat, utimes } from "node:fs/promises";
import { homedir, tmpdir } from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";
import { convertWithMsOfficeCom, getMsOfficeComKind } from "./ms-office-com";
import { getSofficeCommand, probeToolchain } from "./tools";

const execFileAsync = promisify(execFile);

export const DEFAULT_MAX_CACHE_BYTES = 256 * 1024 * 1024; // 256 MB
const DEFAULT_CONVERT_TIMEOUT_MS = 90_000;

export type ConvertTarget = "pdf" | "xlsx";

export type ConvertResult =
  | {
      ok: true;
      outputPath: string;
      cacheHit: boolean;
      convertMs: number;
    }
  | {
      ok: false;
      reason: string;
      convertMs: number;
    };

export function getCacheDir(): string {
  return process.env.PASEO_OFFICE_READER_CACHE_DIR || path.join(homedir(), ".paseo", "cache", "office-reader");
}

export function getMaxCacheBytes(): number {
  const raw = process.env.PASEO_OFFICE_READER_MAX_CACHE_BYTES;
  if (raw) {
    const parsed = Number.parseInt(raw, 10);
    if (Number.isFinite(parsed) && parsed > 0) return parsed;
  }
  return DEFAULT_MAX_CACHE_BYTES;
}

export async function getCacheStats(): Promise<{ cacheDir: string; cacheBytes: number; cacheMaxBytes: number }> {
  const cacheDir = getCacheDir();
  const cacheMaxBytes = getMaxCacheBytes();
  try {
    const entries = await readdir(cacheDir, { withFileTypes: true });
    let total = 0;
    for (const entry of entries) {
      if (!entry.isFile()) continue;
      const st = await stat(path.join(cacheDir, entry.name)).catch(() => null);
      if (st) total += st.size;
    }
    return { cacheDir, cacheBytes: total, cacheMaxBytes };
  } catch {
    return { cacheDir, cacheBytes: 0, cacheMaxBytes };
  }
}

async function enforceDiskLruLimit(cacheDir: string, maxBytes: number): Promise<void> {
  const entries = await readdir(cacheDir, { withFileTypes: true }).catch(() => []);
  const files: Array<{ filePath: string; size: number; mtimeMs: number }> = [];
  let totalSize = 0;

  for (const entry of entries) {
    if (!entry.isFile()) continue;
    const filePath = path.join(cacheDir, entry.name);
    const st = await stat(filePath).catch(() => null);
    if (!st) continue;
    totalSize += st.size;
    files.push({ filePath, size: st.size, mtimeMs: st.mtimeMs });
  }

  if (totalSize <= maxBytes) return;

  files.sort((a, b) => a.mtimeMs - b.mtimeMs);
  for (const f of files) {
    if (totalSize <= maxBytes) break;
    await rm(f.filePath, { force: true }).catch(() => {});
    totalSize -= f.size;
  }
}

function buildCacheKey(filePath: string, size: number, mtimeMs: number, target: ConvertTarget): string {
  return createHash("sha256").update(`${filePath}|${size}|${mtimeMs}|${target}|v1`).digest("hex");
}

export function buildLibreOfficeConvertArgs(
  loProfileDir: string,
  target: ConvertTarget,
  outDir: string,
  inputPath: string,
): string[] {
  return [
    "--headless",
    "--nologo",
    "--nodefault",
    "--nofirststartwizard",
    `-env:UserInstallation=${pathToFileURL(loProfileDir).href}`,
    "--convert-to",
    target,
    "--outdir",
    outDir,
    inputPath,
  ];
}

const inFlightConversions = new Map<string, Promise<ConvertResult>>();

export async function convertWithLibreOffice(
  inputPath: string,
  target: ConvertTarget = "pdf",
  options?: { timeoutMs?: number },
): Promise<ConvertResult> {
  const startedAt = Date.now();
  const fileStat = await stat(inputPath).catch(() => null);
  if (!fileStat || !fileStat.isFile()) {
    return { ok: false, reason: `文件不存在: ${inputPath}`, convertMs: Date.now() - startedAt };
  }

  const cacheDir = getCacheDir();
  await mkdir(cacheDir, { recursive: true });

  const key = buildCacheKey(path.resolve(inputPath), fileStat.size, fileStat.mtimeMs, target);
  const cachedPath = path.join(cacheDir, `${key}.${target}`);

  const cachedStat = await stat(cachedPath).catch(() => null);
  if (cachedStat && cachedStat.isFile() && cachedStat.size > 0) {
    const now = new Date();
    await utimes(cachedPath, now, now).catch(() => {});
    return {
      ok: true,
      outputPath: cachedPath,
      cacheHit: true,
      convertMs: Date.now() - startedAt,
    };
  }

  const existing = inFlightConversions.get(key);
  if (existing) {
    const res = await existing;
    return { ...res, convertMs: Date.now() - startedAt };
  }

  const task = (async (): Promise<ConvertResult> => {
    const timeoutMs = options?.timeoutMs ?? DEFAULT_CONVERT_TIMEOUT_MS;
    const tools = await probeToolchain();
    if (!tools.soffice.available) {
      if (process.platform === "win32" && target === "pdf" && getMsOfficeComKind(inputPath)) {
        const comId = randomUUID();
        const comOutDir = await mkdtemp(path.join(tmpdir(), "office-reader-com-"));
        const comOutPdf = path.join(comOutDir, `${comId}.pdf`);
        try {
          const comRes = await convertWithMsOfficeCom(inputPath, comOutPdf, timeoutMs);
          if (comRes.ok) {
            const tmpDest = `${cachedPath}.tmp-${comId}`;
            try {
              await rename(comOutPdf, tmpDest);
            } catch {
              await copyFile(comOutPdf, tmpDest);
            }
            await rename(tmpDest, cachedPath);
            await enforceDiskLruLimit(cacheDir, getMaxCacheBytes());
            return {
              ok: true,
              outputPath: cachedPath,
              cacheHit: false,
              convertMs: Date.now() - startedAt,
            };
          }
          return {
            ok: false,
            reason: `LibreOffice (soffice) 不可用；${comRes.reason}`,
            convertMs: Date.now() - startedAt,
          };
        } finally {
          await rm(comOutDir, { recursive: true, force: true }).catch(() => {});
        }
      }

      return {
        ok: false,
        reason: "LibreOffice (soffice) 未安装或不在 PATH 中",
        convertMs: Date.now() - startedAt,
      };
    }

    const loId = randomUUID();
    const loProfileDir = path.join(tmpdir(), `office-reader-lo-${loId}`);
    const outDir = await mkdtemp(path.join(tmpdir(), "office-reader-out-"));

    try {
      await mkdir(loProfileDir, { recursive: true });
      const args = buildLibreOfficeConvertArgs(loProfileDir, target, outDir, inputPath);

      await execFileAsync(getSofficeCommand(), args, {
        timeout: timeoutMs,
        maxBuffer: 4 * 1024 * 1024,
        env: { ...process.env, HOME: loProfileDir },
      });

      const outFiles = await readdir(outDir);
      const convertedName = outFiles.find((name) => name.toLowerCase().endsWith(`.${target}`));
      if (!convertedName) {
        return {
          ok: false,
          reason: `LibreOffice 转换未生成 .${target} 输出文件`,
          convertMs: Date.now() - startedAt,
        };
      }

      const convertedPath = path.join(outDir, convertedName);
      const tmpDest = `${cachedPath}.tmp-${loId}`;
      try {
        await rename(convertedPath, tmpDest);
      } catch {
        await copyFile(convertedPath, tmpDest);
      }
      await rename(tmpDest, cachedPath);
      await enforceDiskLruLimit(cacheDir, getMaxCacheBytes());

      return {
        ok: true,
        outputPath: cachedPath,
        cacheHit: false,
        convertMs: Date.now() - startedAt,
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      const killed = typeof err === "object" && err !== null && "killed" in err && (err as { killed?: boolean }).killed;
      return {
        ok: false,
        reason: killed ? `LibreOffice 转换超时 (${timeoutMs}ms)` : `LibreOffice 转换失败: ${msg}`,
        convertMs: Date.now() - startedAt,
      };
    } finally {
      await rm(loProfileDir, { recursive: true, force: true }).catch(() => {});
      await rm(outDir, { recursive: true, force: true }).catch(() => {});
    }
  })();

  inFlightConversions.set(key, task);
  try {
    return await task;
  } finally {
    inFlightConversions.delete(key);
  }
}
