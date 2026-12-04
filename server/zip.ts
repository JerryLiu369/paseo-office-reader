import { readFile } from "node:fs/promises";
import { inflateRawSync } from "node:zlib";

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

export class ZipArchive {
  private readonly buf: Buffer;
  private readonly entries = new Map<string, ZipEntry>();

  private constructor(buf: Buffer) {
    this.buf = buf;
    this.parseCentralDirectory();
  }

  static async open(filePath: string): Promise<ZipArchive> {
    const buf = await readFile(filePath);
    return new ZipArchive(buf);
  }

  static fromBuffer(buf: Buffer): ZipArchive {
    return new ZipArchive(buf);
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
    const cdSize = this.buf.readUInt32LE(eocdOffset + 12);
    const cdOffset = this.buf.readUInt32LE(eocdOffset + 16);

    if (cdOffset + cdSize > this.buf.length) {
      throw new Error("Invalid ZIP archive: central directory out of bounds");
    }

    let pos = cdOffset;
    for (let idx = 0; idx < totalEntries && pos + 46 <= cdOffset + cdSize; idx++) {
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

    const compressed = this.buf.subarray(dataStart, dataEnd);
    if (entry.compressionMethod === 0) {
      return Buffer.from(compressed);
    }
    if (entry.compressionMethod === 8) {
      return inflateRawSync(compressed);
    }
    throw new Error(`Unsupported ZIP compression method ${entry.compressionMethod} for ${name}`);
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
