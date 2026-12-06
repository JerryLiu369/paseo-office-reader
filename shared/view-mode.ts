export const VECTOR_PDF_MAX_BYTES = 5 * 1024 * 1024; // 5 MiB hard limit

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
  vectorSource: VectorSource | null;
  reason: string;
}

export function resolveViewMode(input: ViewModeInput): ViewModeDecision {
  const fmt = input.sourceFormat.trim().toLowerCase();
  const isNativePdf = fmt === "pdf";
  const withinLimit =
    Number.isFinite(input.pdfSizeBytes) &&
    input.pdfSizeBytes > 0 &&
    input.pdfSizeBytes <= VECTOR_PDF_MAX_BYTES;

  let vectorSource: VectorSource | null = null;
  let unavailableReason = "";

  if (!withinLimit) {
    unavailableReason = "pdf_exceeds_5mib_limit";
  } else if (input.platform === "android") {
    unavailableReason = "android_uses_paged";
  } else if (isNativePdf) {
    if (input.hasFileUrl) {
      vectorSource = "file-url";
    } else if (input.platform === "web" && input.supportsBlobUrl) {
      vectorSource = "blob-rpc";
    } else {
      unavailableReason = "no_vector_source";
    }
  } else {
    if (input.platform === "web" && input.supportsBlobUrl) {
      vectorSource = "blob-rpc";
    } else {
      unavailableReason = "non_web_office_uses_paged";
    }
  }

  const canUseVector = vectorSource !== null;

  if (!canUseVector) {
    return {
      mode: "paged",
      canUseVector: false,
      vectorSource: null,
      reason: unavailableReason || "vector_unavailable",
    };
  }

  if (input.vectorFailed) {
    return {
      mode: "paged",
      canUseVector: false,
      vectorSource: null,
      reason: "vector_render_failed_fallback",
    };
  }

  if (input.preferredMode === "paged") {
    return {
      mode: "paged",
      canUseVector: true,
      vectorSource,
      reason: "user_selected_paged",
    };
  }

  return {
    mode: "vector",
    canUseVector: true,
    vectorSource,
    reason: vectorSource === "file-url" ? "native_pdf_file_url" : "web_blob_rpc",
  };
}
