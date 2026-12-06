export interface PixelLimits {
  maxDimPx: number;
  maxPixels: number;
}

export const PREVIEW_LIMITS: PixelLimits = {
  maxDimPx: 960,
  maxPixels: 960 * 960,
};

export const MOBILE_STAGE2_LIMITS: PixelLimits = {
  maxDimPx: 2048,
  maxPixels: 3_200_000,
};

export const DESKTOP_STAGE2_LIMITS: PixelLimits = {
  maxDimPx: 2400,
  maxPixels: 4_000_000,
};

export const REGION_LIMITS: PixelLimits = {
  maxDimPx: 1600,
  maxPixels: 2_000_000,
};

export function getStage2Limits(compact: boolean): PixelLimits {
  return compact ? MOBILE_STAGE2_LIMITS : DESKTOP_STAGE2_LIMITS;
}

export interface SafeRenderDpiInput {
  widthPt: number;
  heightPt: number;
  requestedDpi: number;
  maxDimPx: number;
  maxPixels: number;
  minDpi?: number;
}

export function computeSafeRenderDpi({
  widthPt,
  heightPt,
  requestedDpi,
  maxDimPx,
  maxPixels,
  minDpi = 24,
}: SafeRenderDpiInput): number {
  const safeMin = Math.max(1, Math.round(minDpi));
  const safeReq = Number.isFinite(requestedDpi) && requestedDpi > 0 ? requestedDpi : 150;
  if (
    !Number.isFinite(widthPt) ||
    widthPt <= 0 ||
    !Number.isFinite(heightPt) ||
    heightPt <= 0 ||
    !Number.isFinite(maxDimPx) ||
    maxDimPx <= 0 ||
    !Number.isFinite(maxPixels) ||
    maxPixels <= 0
  ) {
    return Math.max(safeMin, Math.round(safeReq));
  }

  const widthIn = widthPt / 72;
  const heightIn = heightPt / 72;

  const maxDpiByWidth = maxDimPx / widthIn;
  const maxDpiByHeight = maxDimPx / heightIn;
  const maxDpiByArea = Math.sqrt(maxPixels / (widthIn * heightIn));

  const hardCapDpi = Math.min(maxDpiByWidth, maxDpiByHeight, maxDpiByArea);
  const effectiveDpi = Math.min(safeReq, hardCapDpi);

  return Math.max(safeMin, Math.floor(effectiveDpi));
}
