import { execFile } from "node:child_process";
import { stat } from "node:fs/promises";
import path from "node:path";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);

export type MsOfficeComKind = "word" | "powerpoint";

export function getMsOfficeComKind(filePath: string): MsOfficeComKind | null {
  const ext = path.extname(filePath).slice(1).toLowerCase();
  if (ext === "doc" || ext === "docx") return "word";
  if (ext === "ppt" || ext === "pptx") return "powerpoint";
  return null;
}

export function buildMsOfficeComScript(kind: MsOfficeComKind): string {
  if (kind === "word") {
    return [
      "$ErrorActionPreference = 'Stop'",
      "$word = $null",
      "$doc = $null",
      "try {",
      "  $word = New-Object -ComObject Word.Application",
      "  $word.Visible = $false",
      "  $word.DisplayAlerts = 0",
      "  $word.AutomationSecurity = 3",
      "  $doc = $word.Documents.Open($env:OFFICE_COM_INPUT, $false, $true)",
      "  $doc.ExportAsFixedFormat($env:OFFICE_COM_OUTPUT, 17)",
      "} finally {",
      "  if ($doc -ne $null) {",
      "    try { $doc.Close($false) } catch {}",
      "    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}",
      "  }",
      "  if ($word -ne $null) {",
      "    try { $word.Quit($false) } catch {}",
      "    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}",
      "  }",
      "  [GC]::Collect()",
      "  [GC]::WaitForPendingFinalizers()",
      "}",
    ].join("\n");
  }

  return [
    "$ErrorActionPreference = 'Stop'",
    "$ppt = $null",
    "$pres = $null",
    "try {",
    "  $ppt = New-Object -ComObject PowerPoint.Application",
    "  $ppt.AutomationSecurity = 3",
    "  $pres = $ppt.Presentations.Open($env:OFFICE_COM_INPUT, -1, 0, 0)",
    "  $pres.SaveAs($env:OFFICE_COM_OUTPUT, 32)",
    "} finally {",
    "  if ($pres -ne $null) {",
    "    try { $pres.Close() } catch {}",
    "    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}",
    "  }",
    "  if ($ppt -ne $null) {",
    "    try { $ppt.Quit() } catch {}",
    "    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch {}",
    "  }",
    "  [GC]::Collect()",
    "  [GC]::WaitForPendingFinalizers()",
    "}",
  ].join("\n");
}

export async function convertWithMsOfficeCom(
  inputPath: string,
  outputPdfPath: string,
  timeoutMs: number,
): Promise<{ ok: true } | { ok: false; reason: string }> {
  if (process.platform !== "win32") {
    return { ok: false, reason: "MS Office COM is only available on Windows" };
  }

  const kind = getMsOfficeComKind(inputPath);
  if (!kind) {
    return { ok: false, reason: `Unsupported format for MS Office COM: ${path.extname(inputPath)}` };
  }

  const script = buildMsOfficeComScript(kind);
  try {
    await execFileAsync(
      "powershell.exe",
      ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script],
      {
        timeout: timeoutMs,
        maxBuffer: 2 * 1024 * 1024,
        env: {
          ...process.env,
          OFFICE_COM_INPUT: path.resolve(inputPath),
          OFFICE_COM_OUTPUT: path.resolve(outputPdfPath),
        },
      },
    );

    const outStat = await stat(outputPdfPath).catch(() => null);
    if (!outStat || !outStat.isFile() || outStat.size === 0) {
      return { ok: false, reason: "MS Office COM did not produce a non-empty PDF" };
    }
    return { ok: true };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    const killed = typeof err === "object" && err !== null && "killed" in err && (err as { killed?: boolean }).killed;
    return {
      ok: false,
      reason: killed ? `MS Office COM timed out (${timeoutMs}ms)` : `MS Office COM failed: ${msg}`,
    };
  }
}
