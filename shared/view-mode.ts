export const VECTOR_PDF_MAX_BYTES = 5 * 1024 * 1024; // 5 MiB auto-track limit
export const MANUAL_VECTOR_PDF_MAX_BYTES = 25 * 1024 * 1024; // 25 MiB manual vector limit

export type ViewMode = "vector" | "paged";
export type VectorSource = "file-url" | "blob-rpc" | "data-uri-rpc";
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

export function resolveViewMode(input: ViewModeInput): ViewModeDecision {
  const fmt = input.sourceFormat.trim().toLowerCase();
  const isNativePdf = fmt === "pdf";
  const preferred: PreferredViewMode = input.preferredMode ?? "auto";
  const validSize = Number.isFinite(input.pdfSizeBytes) && input.pdfSizeBytes > 0;
  const withinAutoLimit = validSize && input.pdfSizeBytes <= VECTOR_PDF_MAX_BYTES;
  const withinManualLimit = validSize && input.pdfSizeBytes <= MANUAL_VECTOR_PDF_MAX_BYTES;
  const canForceVector = withinManualLimit && !input.vectorFailed;

  if (input.vectorFailed) {
    return {
      mode: "paged",
      canUseVector: false,
      canForceVector: false,
      vectorSource: null,
      reason: "vector_render_failed_fallback",
    };
  }

  // Manual "原样矢量 PDF" mode: allow up to 25 MiB across PDF / Word / PPT on all platforms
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

    let vectorSource: VectorSource;
    if (isNativePdf && input.hasFileUrl) {
      vectorSource = "file-url";
    } else if (input.supportsBlobUrl) {
      vectorSource = "blob-rpc";
    } else {
      vectorSource = "data-uri-rpc";
    }

    return {
      mode: "vector",
      canUseVector: true,
      canForceVector: true,
      vectorSource,
      reason: `manual_vector_${vectorSource}`,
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
