export const VECTOR_PDF_MAX_BYTES = 5 * 1024 * 1024; // 5 MiB auto-track limit
export const MANUAL_VECTOR_PDF_MAX_BYTES = 25 * 1024 * 1024; // 25 MiB manual vector limit

export type ViewMode = "vector" | "paged";
export type VectorSource = "file-url" | "blob-rpc";
export type PreferredViewMode = "auto" | "vector" | "paged";

export interface ViewModeInput {
  sourceFormat: string;
  pdfSizeBytes: number;
  platform: string;
  hasFileUrl: boolean;
  supportsBlobUrl: boolean;
  preferredMode?: PreferredViewMode;
  vectorFailed?: boolean;
}

export interface ViewModeDecision {
  mode: ViewMode;
  canUseVector: boolean;
  canForceVector: boolean;
  vectorSource: VectorSource | null;
  reason: string;
}

function resolveManualVectorSource(
  isNativePdf: boolean,
  input: ViewModeInput,
): VectorSource | null {
  if (input.platform === "android") {
    return null;
  }
  if (isNativePdf) {
    if (input.hasFileUrl) return "file-url";
    if (input.platform === "web" && input.supportsBlobUrl) return "blob-rpc";
    return null;
  }
  // Non-PDF (e.g. .docx / .pptx):
  // - iOS WKWebView natively renders local file:// .docx/.pptx via Apple QuickLook
  // - Web / Desktop uses converted PDF via blob: URL
  if (input.platform === "ios") {
    return input.hasFileUrl ? "file-url" : null;
  }
  return input.supportsBlobUrl ? "blob-rpc" : null;
}

export function resolveViewMode(input: ViewModeInput): ViewModeDecision {
  const fmt = input.sourceFormat.trim().toLowerCase();
  const isNativePdf = fmt === "pdf";
  const preferred: PreferredViewMode = input.preferredMode ?? "auto";
  const validSize = Number.isFinite(input.pdfSizeBytes) && input.pdfSizeBytes > 0;
  const withinAutoLimit = validSize && input.pdfSizeBytes <= VECTOR_PDF_MAX_BYTES;
  const withinManualLimit = validSize && input.pdfSizeBytes <= MANUAL_VECTOR_PDF_MAX_BYTES;

  if (input.vectorFailed) {
    return {
      mode: "paged",
      canUseVector: false,
      canForceVector: false,
      vectorSource: null,
      reason: "vector_render_failed_fallback",
    };
  }

  const manualVectorSource = withinManualLimit
    ? resolveManualVectorSource(isNativePdf, input)
    : null;
  const canForceVector = manualVectorSource !== null;

  // Manual "原样矢量" mode: allow up to 25 MiB when a safe vector source exists
  if (preferred === "vector") {
    if (!withinManualLimit) {
      return {
        mode: "paged",
        canUseVector: false,
        canForceVector: false,
        vectorSource: null,
        reason: "pdf_exceeds_25mib_limit",
      };
    }

    if (!manualVectorSource) {
      return {
        mode: "paged",
        canUseVector: false,
        canForceVector: false,
        vectorSource: null,
        reason: input.platform === "android" ? "android_uses_paged" : "no_vector_source",
      };
    }

    return {
      mode: "vector",
      canUseVector: true,
      canForceVector: true,
      vectorSource: manualVectorSource,
      reason: `manual_vector_${manualVectorSource}`,
    };
  }

  // Auto or Paged mode: evaluate auto-track eligibility (<= 5 MiB, non-Android, native/web-office)
  let autoVectorSource: VectorSource | null = null;
  let unavailableReason = "";

  if (!withinAutoLimit) {
    unavailableReason = "pdf_exceeds_5mib_limit";
  } else if (input.platform === "android") {
    unavailableReason = "android_uses_paged";
  } else if (isNativePdf) {
    if (input.hasFileUrl) {
      autoVectorSource = "file-url";
    } else if (input.platform === "web" && input.supportsBlobUrl) {
      autoVectorSource = "blob-rpc";
    } else {
      unavailableReason = "no_vector_source";
    }
  } else {
    if (input.platform === "web" && input.supportsBlobUrl) {
      autoVectorSource = "blob-rpc";
    } else {
      unavailableReason = "non_web_office_uses_paged";
    }
  }

  const canUseAutoVector = autoVectorSource !== null;

  if (preferred === "paged") {
    return {
      mode: "paged",
      canUseVector: canUseAutoVector,
      canForceVector,
      vectorSource: autoVectorSource,
      reason: "user_selected_paged",
    };
  }

  if (!canUseAutoVector) {
    return {
      mode: "paged",
      canUseVector: false,
      canForceVector,
      vectorSource: null,
      reason: unavailableReason || "vector_unavailable",
    };
  }

  return {
    mode: "vector",
    canUseVector: true,
    canForceVector,
    vectorSource: autoVectorSource,
    reason: autoVectorSource === "file-url" ? "native_pdf_file_url" : "web_blob_rpc",
  };
}
