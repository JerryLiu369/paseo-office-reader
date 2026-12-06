import { execFile } from "node:child_process";
import path from "node:path";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);

export type PopplerToolName = "pdfinfo" | "pdftoppm" | "pdftotext";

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

function joinForPlatform(dir: string, file: string, platform: NodeJS.Platform): string {
  return platform === "win32" ? path.win32.join(dir, file) : path.posix.join(dir, file);
}

export function getSofficeCandidates(
  platform: NodeJS.Platform = process.platform,
  env: NodeJS.ProcessEnv = process.env,
): string[] {
  const override = env.OFFICE_READER_SOFFICE || env.PASEO_OFFICE_READER_SOFFICE;
  if (override && override.trim()) {
    return [override.trim()];
  }

  const candidates = ["soffice"];
  if (platform === "darwin") {
    candidates.push("/Applications/LibreOffice.app/Contents/MacOS/soffice");
  } else if (platform === "win32") {
    candidates.push(
      "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
      "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
    );
  }
  return candidates;
}

export function getPopplerCandidates(
  tool: PopplerToolName,
  platform: NodeJS.Platform = process.platform,
  env: NodeJS.ProcessEnv = process.env,
): string[] {
  const specificKey = `PASEO_OFFICE_READER_${tool.toUpperCase()}`;
  const specificOverride = env[specificKey];
  if (specificOverride && specificOverride.trim()) {
    return [specificOverride.trim()];
  }

  const popplerDir = env.OFFICE_READER_POPPLER_DIR || env.PASEO_OFFICE_READER_POPPLER_DIR;
  const binName = platform === "win32" ? `${tool}.exe` : tool;
  if (popplerDir && popplerDir.trim()) {
    return [joinForPlatform(popplerDir.trim(), binName, platform)];
  }

  const candidates: string[] = [tool];
  if (platform === "darwin") {
    candidates.push(
      joinForPlatform("/opt/homebrew/bin", tool, platform),
      joinForPlatform("/usr/local/bin", tool, platform),
    );
  }
  return candidates;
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

async function probeCandidates(candidates: string[], args: string[]): Promise<ToolProbe> {
  for (const candidate of candidates) {
    const res = await probeBinary(candidate, args);
    if (res.available) return res;
  }
  return { available: false, version: null, command: candidates[0] ?? "" };
}

let cachedTools: { status: ToolchainStatus; checkedAt: number; envSig: string } | null = null;
const PROBE_TTL_MS = 30_000;

function getEnvSignature(): string {
  return [
    process.env.OFFICE_READER_SOFFICE || "",
    process.env.PASEO_OFFICE_READER_SOFFICE || "",
    process.env.OFFICE_READER_POPPLER_DIR || "",
    process.env.PASEO_OFFICE_READER_POPPLER_DIR || "",
    process.env.PASEO_OFFICE_READER_PDFTOPPM || "",
    process.env.PASEO_OFFICE_READER_PDFINFO || "",
    process.env.PASEO_OFFICE_READER_PDFTOTEXT || "",
  ].join("|");
}

export function getSofficeCommand(): string {
  if (cachedTools && cachedTools.envSig === getEnvSignature() && cachedTools.status.soffice.available) {
    return cachedTools.status.soffice.command;
  }
  return getSofficeCandidates()[0];
}

export function getPdftoppmCommand(): string {
  if (cachedTools && cachedTools.envSig === getEnvSignature() && cachedTools.status.pdftoppm.available) {
    return cachedTools.status.pdftoppm.command;
  }
  return getPopplerCandidates("pdftoppm")[0];
}

export function getPdfinfoCommand(): string {
  if (cachedTools && cachedTools.envSig === getEnvSignature() && cachedTools.status.pdfinfo.available) {
    return cachedTools.status.pdfinfo.command;
  }
  return getPopplerCandidates("pdfinfo")[0];
}

export function getPdftotextCommand(): string {
  if (cachedTools && cachedTools.envSig === getEnvSignature() && cachedTools.status.pdftotext.available) {
    return cachedTools.status.pdftotext.command;
  }
  return getPopplerCandidates("pdftotext")[0];
}

export function resetToolProbeCache(): void {
  cachedTools = null;
}

export async function probeToolchain(force = false): Promise<ToolchainStatus> {
  const now = Date.now();
  const envSig = getEnvSignature();
  if (
    !force &&
    cachedTools &&
    cachedTools.envSig === envSig &&
    now - cachedTools.checkedAt < PROBE_TTL_MS &&
    !process.env.OFFICE_READER_SOFFICE &&
    !process.env.PASEO_OFFICE_READER_SOFFICE
  ) {
    return cachedTools.status;
  }

  const [soffice, pdftoppm, pdfinfo, pdftotext] = await Promise.all([
    probeCandidates(getSofficeCandidates(), ["--version"]),
    probeCandidates(getPopplerCandidates("pdftoppm"), ["-v"]),
    probeCandidates(getPopplerCandidates("pdfinfo"), ["-v"]),
    probeCandidates(getPopplerCandidates("pdftotext"), ["-v"]),
  ]);

  const status: ToolchainStatus = { soffice, pdftoppm, pdfinfo, pdftotext };
  cachedTools = { status, checkedAt: now, envSig };
  return status;
}


export function getCwebpCandidates(
  platform: NodeJS.Platform = process.platform,
  env: NodeJS.ProcessEnv = process.env,
): string[] {
  const override = env.OFFICE_READER_CWEBP || env.PASEO_OFFICE_READER_CWEBP;
  if (override && override.trim()) {
    return [override.trim()];
  }
  const candidates = ["cwebp"];
  if (platform === "darwin") {
    candidates.push("/opt/homebrew/bin/cwebp", "/usr/local/bin/cwebp");
  }
  return candidates;
}

let cachedCwebp: { probe: ToolProbe; checkedAt: number; envSig: string } | null = null;

function getCwebpEnvSignature(): string {
  return [
    process.env.OFFICE_READER_CWEBP || "",
    process.env.PASEO_OFFICE_READER_CWEBP || "",
  ].join("|");
}

export function resetCwebpProbeCache(): void {
  cachedCwebp = null;
}

export async function probeCwebp(force = false): Promise<ToolProbe> {
  const now = Date.now();
  const envSig = getCwebpEnvSignature();
  if (!force && cachedCwebp && cachedCwebp.envSig === envSig && now - cachedCwebp.checkedAt < PROBE_TTL_MS) {
    return cachedCwebp.probe;
  }
  const override = process.env.OFFICE_READER_CWEBP || process.env.PASEO_OFFICE_READER_CWEBP;
  if (override && (override.trim() === "none" || override.trim() === "disabled")) {
    const disabled: ToolProbe = { available: false, version: null, command: override.trim() };
    cachedCwebp = { probe: disabled, checkedAt: now, envSig };
    return disabled;
  }
  const probe = await probeCandidates(getCwebpCandidates(), ["-version"]);
  cachedCwebp = { probe, checkedAt: now, envSig };
  return probe;
}

export function getCwebpCommand(): string {
  if (cachedCwebp && cachedCwebp.envSig === getCwebpEnvSignature() && cachedCwebp.probe.available) {
    return cachedCwebp.probe.command;
  }
  return getCwebpCandidates()[0];
}
