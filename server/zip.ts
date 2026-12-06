import { readFileSync, statSync } from "node:fs";
import { inflateRawSync } from "node:zlib";

export const MAX_ARCHIVE_FILE_BYTES = 50 * 1024 * 1024; // 50 MiB
export const MAX_ARCHIVE_ENTRIES = 2000;
export const MAX_ARCHIVE_ENTRY_BYTES = 20 * 1024 * 1024; // 20 MiB
export const MAX_ARCHIVE_TOTAL_BYTES = 50 * 1024 * 1024; // 50 MiB

export interface ZipLimits {
  maxFileBytes?: number;
  maxEntries?: number;
  maxEntryBytes?: number;
  maxTotalBytes?: number;
}

interface ResolvedZipLimits {
  maxFileBytes: number;
  maxEntries: number;
  maxEntryBytes: number;
  maxTotalBytes: number;
}

export type ArchiveLimitKind = "file_size" | "entry_count" | "entry_size" | "total_size";

export class ArchiveLimitError extends Error {
  readonly kind: ArchiveLimitKind;
  readonly limit: number;
  readonly actual?: number;
  readonly entryName?: string;

  constructor(
    message: string,
    details: { kind: ArchiveLimitKind; limit: number; actual?: number; entryName?: string },
  ) {
    super(message);
    this.name = "ArchiveLimitError";
    this.kind = details.kind;
    this.limit = details.limit;
    this.actual = details.actual;
    this.entryName = details.entryName;
  }
}

export interface ZipEntry {
  name: string;
  compressionMethod: number;
  compressedSize: number;
  uncompressedSize: number;
  localHeaderOffset: number;
}

const EOCD_SIG = 0x06054b50;
const CD_SIG = 0x02014b50;
const LOCAL_SIG = 0x04034b50;

function formatBytes(bytes: number): string {
  if (bytes >= 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(1)} MiB`;
  }
  if (bytes >= 1024) {
    return `${(bytes / 1024).toFixed(1)} KiB`;
  }
  return `${bytes} B`;
}

function resolveZipLimits(limits?: ZipLimits): ResolvedZipLimits {
  const pick = (value: number | undefined, fallback: number): number => {
    if (value === undefined) return fallback;
    if (!Number.isFinite(value) || value < 0) {
      throw new RangeError(`Invalid ZIP limit: ${value}`);
    }
    return Math.floor(value);
  };

  return {
    maxFileBytes: pick(limits?.maxFileBytes, MAX_ARCHIVE_FILE_BYTES),
    maxEntries: pick(limits?.maxEntries, MAX_ARCHIVE_ENTRIES),
    maxEntryBytes: pick(limits?.maxEntryBytes, MAX_ARCHIVE_ENTRY_BYTES),
    maxTotalBytes: pick(limits?.maxTotalBytes, MAX_ARCHIVE_TOTAL_BYTES),
  };
}

export class ZipArchive {
  private readonly buf: Buffer;
  private readonly limits: ResolvedZipLimits;
  private readonly entries = new Map<string, ZipEntry>();
  private totalExpandedBytes = 0;

  private constructor(buf: Buffer, limits?: ZipLimits) {
    this.limits = resolveZipLimits(limits);
    if (buf.length > this.limits.maxFileBytes) {
      throw new ArchiveLimitError(
        `文档压缩包过大 (${formatBytes(buf.length)} > 上限 ${formatBytes(this.limits.maxFileBytes)})`,
        {
          kind: "file_size",
          limit: this.limits.maxFileBytes,
          actual: buf.length,
        },
      );
    }
    this.buf = buf;
    this.parseCentralDirectory();
  }

  static async open(filePath: string, limits?: ZipLimits): Promise<ZipArchive> {
    return openZipFile(filePath, limits);
  }

  static fromBuffer(buf: Buffer, limits?: ZipLimits): ZipArchive {
    return new ZipArchive(buf, limits);
  }

  getExpandedBytes(): number {
    return this.totalExpandedBytes;
  }

  private parseCentralDirectory(): void {
    const minOffset = Math.max(0, this.buf.length - 65557);
    let eocdOffset = -1;
    for (let i = this.buf.length - 22; i >= minOffset; i--) {
      if (this.buf.readUInt32LE(i) === EOCD_SIG) {
        const commentLen = this.buf.readUInt16LE(i + 20);
        if (i + 22 + commentLen === this.buf.length) {
          eocdOffset = i;
          break;
        }
      }
    }
    if (eocdOffset === -1) {
      throw new Error("Invalid ZIP archive: EOCD not found");
    }

    const totalEntries = this.buf.readUInt16LE(eocdOffset + 10);
    if (totalEntries > this.limits.maxEntries) {
      throw new ArchiveLimitError(
        `ZIP 条目数量超出上限 (${totalEntries} > ${this.limits.maxEntries})`,
        {
          kind: "entry_count",
          limit: this.limits.maxEntries,
          actual: totalEntries,
        },
      );
    }

    const cdSize = this.buf.readUInt32LE(eocdOffset + 12);
    const cdOffset = this.buf.readUInt32LE(eocdOffset + 16);

    if (cdOffset + cdSize > this.buf.length) {
      throw new Error("Invalid ZIP archive: central directory out of bounds");
    }

    let pos = cdOffset;
    for (let idx = 0; idx < totalEntries && pos + 46 <= cdOffset + cdSize; idx++) {
      if (this.entries.size >= this.limits.maxEntries) {
        throw new ArchiveLimitError(
          `ZIP 条目数量超出上限 (> ${this.limits.maxEntries})`,
          {
            kind: "entry_count",
            limit: this.limits.maxEntries,
            actual: this.entries.size + 1,
          },
        );
      }

      if (this.buf.readUInt32LE(pos) !== CD_SIG) {
        throw new Error("Invalid ZIP archive: bad central directory signature");
      }
      const flags = this.buf.readUInt16LE(pos + 8);
      const compressionMethod = this.buf.readUInt16LE(pos + 10);
      const compressedSize = this.buf.readUInt32LE(pos + 20);
      const uncompressedSize = this.buf.readUInt32LE(pos + 24);
      const nameLen = this.buf.readUInt16LE(pos + 28);
      const extraLen = this.buf.readUInt16LE(pos + 30);
      const commentLen = this.buf.readUInt16LE(pos + 32);
      const localHeaderOffset = this.buf.readUInt32LE(pos + 42);

      const isUtf8 = (flags & 0x0800) !== 0;
      const name = this.buf.toString(isUtf8 ? "utf8" : "latin1", pos + 46, pos + 46 + nameLen);

      this.entries.set(name, {
        name,
        compressionMethod,
        compressedSize,
        uncompressedSize,
        localHeaderOffset,
      });

      pos += 46 + nameLen + extraLen + commentLen;
    }
  }

  listNames(): string[] {
    return Array.from(this.entries.keys());
  }

  has(name: string): boolean {
    return this.entries.has(name);
  }

  private buildSizeLimitError(name: string, remainingTotalBytes: number, actual?: number): ArchiveLimitError {
    if (remainingTotalBytes < this.limits.maxEntryBytes) {
      return new ArchiveLimitError(
        `ZIP 文档累计解压大小超出上限 (${formatBytes(this.limits.maxTotalBytes)})`,
        {
          kind: "total_size",
          limit: this.limits.maxTotalBytes,
          actual,
          entryName: name,
        },
      );
    }
    return new ArchiveLimitError(
      `ZIP 条目 ${name} 解压后大小超出单条目上限 (${formatBytes(this.limits.maxEntryBytes)})`,
      {
        kind: "entry_size",
        limit: this.limits.maxEntryBytes,
        actual,
        entryName: name,
      },
    );
  }

  readEntryBuffer(name: string): Buffer | null {
    const entry = this.entries.get(name);
    if (!entry) return null;

    const offset = entry.localHeaderOffset;
    if (offset + 30 > this.buf.length || this.buf.readUInt32LE(offset) !== LOCAL_SIG) {
      throw new Error(`Invalid ZIP local header for ${name}`);
    }

    const nameLen = this.buf.readUInt16LE(offset + 26);
    const extraLen = this.buf.readUInt16LE(offset + 28);
    const dataStart = offset + 30 + nameLen + extraLen;
    const dataEnd = dataStart + entry.compressedSize;
    if (dataEnd > this.buf.length) {
      throw new Error(`ZIP entry ${name} exceeds archive bounds`);
    }

    const remainingTotalBytes = Math.max(0, this.limits.maxTotalBytes - this.totalExpandedBytes);
    const allowed = Math.min(this.limits.maxEntryBytes, remainingTotalBytes);

    if (entry.uncompressedSize > this.limits.maxEntryBytes) {
      throw new ArchiveLimitError(
        `ZIP 条目 ${name} 解压后大小超出单条目上限 (${formatBytes(entry.uncompressedSize)} > ${formatBytes(this.limits.maxEntryBytes)})`,
        {
          kind: "entry_size",
          limit: this.limits.maxEntryBytes,
          actual: entry.uncompressedSize,
          entryName: name,
        },
      );
    }

    if (entry.uncompressedSize > remainingTotalBytes) {
      throw new ArchiveLimitError(
        `ZIP 文档累计解压大小超出上限 (读取 ${name} 将超过 ${formatBytes(this.limits.maxTotalBytes)})`,
        {
          kind: "total_size",
          limit: this.limits.maxTotalBytes,
          actual: this.totalExpandedBytes + entry.uncompressedSize,
          entryName: name,
        },
      );
    }

    const compressed = this.buf.subarray(dataStart, dataEnd);
    let out: Buffer;

    if (entry.compressionMethod === 0) {
      if (compressed.length > allowed) {
        throw this.buildSizeLimitError(name, remainingTotalBytes, compressed.length);
      }
      out = Buffer.from(compressed);
    } else if (entry.compressionMethod === 8) {
      try {
        // maxOutputLength must be >= 1 in Node.js zlib
        out = inflateRawSync(compressed, { maxOutputLength: Math.max(1, allowed) });
      } catch (err) {
        const code = (err as NodeJS.ErrnoException | null)?.code;
        if (code === "ERR_BUFFER_TOO_LARGE") {
          throw this.buildSizeLimitError(name, remainingTotalBytes);
        }
        throw err;
      }
      if (out.length > allowed) {
        throw this.buildSizeLimitError(name, remainingTotalBytes, this.totalExpandedBytes + out.length);
      }
    } else {
      throw new Error(`Unsupported ZIP compression method ${entry.compressionMethod} for ${name}`);
    }

    this.totalExpandedBytes += out.length;
    return out;
  }

  readEntryText(name: string): string | null {
    const buf = this.readEntryBuffer(name);
    if (!buf) return null;
    let text = buf.toString("utf8");
    if (text.charCodeAt(0) === 0xfeff) {
      text = text.slice(1);
    }
    return text;
  }
}

export function openZipFile(filePath: string, limits?: ZipLimits): ZipArchive {
  const resolved = resolveZipLimits(limits);
  const st = statSync(filePath);
  if (st.size > resolved.maxFileBytes) {
    throw new ArchiveLimitError(
      `文档压缩包过大 (${formatBytes(st.size)} > 上限 ${formatBytes(resolved.maxFileBytes)})`,
      {
        kind: "file_size",
        limit: resolved.maxFileBytes,
        actual: st.size,
      },
    );
  }
  const buf = readFileSync(filePath);
  return ZipArchive.fromBuffer(buf, resolved);
}
