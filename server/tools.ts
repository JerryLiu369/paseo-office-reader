import { execFile } from "node:child_process";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);

export interface ToolProbe {
  available: boolean;
  version: string | null;
  command: string;
}

export interface ToolchainStatus {
  soffice: ToolProbe;
  pdftoppm: ToolProbe;
  pdfinfo: ToolProbe;
  pdftotext: ToolProbe;
}

async function probeBinary(command: string, args: string[]): Promise<ToolProbe> {
  try {
    const { stdout, stderr } = await execFileAsync(command, args, {
      timeout: 5000,
      maxBuffer: 256 * 1024,
    });
    const raw = `${stdout || ""}\n${stderr || ""}`.trim();
    const firstLine = raw.split(/\r?\n/)[0]?.trim() || null;
    return { available: true, version: firstLine, command };
  } catch {
    return { available: false, version: null, command };
  }
}

let cachedTools: { status: ToolchainStatus; checkedAt: number } | null = null;
const PROBE_TTL_MS = 30_000;

export function getSofficeCommand(): string {
  return process.env.PASEO_OFFICE_READER_SOFFICE || "soffice";
}

export function getPdftoppmCommand(): string {
  return process.env.PASEO_OFFICE_READER_PDFTOPPM || "pdftoppm";
}

export function getPdfinfoCommand(): string {
  return process.env.PASEO_OFFICE_READER_PDFINFO || "pdfinfo";
}

export function getPdftotextCommand(): string {
  return process.env.PASEO_OFFICE_READER_PDFTOTEXT || "pdftotext";
}

export function resetToolProbeCache(): void {
  cachedTools = null;
}

export async function probeToolchain(force = false): Promise<ToolchainStatus> {
  const now = Date.now();
  if (!force && cachedTools && now - cachedTools.checkedAt < PROBE_TTL_MS && !process.env.PASEO_OFFICE_READER_SOFFICE) {
    return cachedTools.status;
  }

  const [soffice, pdftoppm, pdfinfo, pdftotext] = await Promise.all([
    probeBinary(getSofficeCommand(), ["--version"]),
    probeBinary(getPdftoppmCommand(), ["-v"]),
    probeBinary(getPdfinfoCommand(), ["-v"]),
    probeBinary(getPdftotextCommand(), ["-v"]),
  ]);

  const status: ToolchainStatus = { soffice, pdftoppm, pdfinfo, pdftotext };
  cachedTools = { status, checkedAt: now };
  return status;
}
