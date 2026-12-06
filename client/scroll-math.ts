import { computeSafeRenderDpi, getStage2Limits, PREVIEW_LIMITS } from "../shared/render-limits";

export interface PageLayoutRect {
  page: number;
  y: number;
  height: number;
}

export interface MeasuredPageLayout {
  y: number;
  height: number;
}

export interface ScrollWindowState {
  currentPage: number;
  visibleRange: { min: number; max: number };
  prefetchRange: { min: number; max: number };
}

const ESTIMATED_PAGE_CHROME_HEIGHT = 36;

export function buildPageRects(
  pages: ReadonlyArray<{ page: number; displayHeight: number }>,
  measuredLayouts: ReadonlyMap<number, MeasuredPageLayout>,
  contentPaddingTop: number,
): PageLayoutRect[] {
  const rects: PageLayoutRect[] = [];
  let cursorY = contentPaddingTop;

  for (const item of pages) {
    const measured = measuredLayouts.get(item.page);
    if (measured && Number.isFinite(measured.y) && Number.isFinite(measured.height) && measured.height > 0) {
      const y = contentPaddingTop + measured.y;
      const height = measured.height;
      rects.push({ page: item.page, y, height });
      cursorY = y + height;
    } else {
      const height = Math.max(1, item.displayHeight + ESTIMATED_PAGE_CHROME_HEIGHT);
      rects.push({ page: item.page, y: cursorY, height });
      cursorY += height;
    }
  }

  return rects;
}

export function computeScrollWindow(
  scrollY: number,
  viewportHeight: number,
  rects: ReadonlyArray<PageLayoutRect>,
  lazyRadius = 2,
): ScrollWindowState {
  if (rects.length === 0) {
    return {
      currentPage: 1,
      visibleRange: { min: 1, max: 1 },
      prefetchRange: { min: 1, max: 1 },
    };
  }

  const firstPage = rects[0].page;
  const lastPage = rects[rects.length - 1].page;
  const safeScrollY = Number.isFinite(scrollY) ? Math.max(0, scrollY) : 0;

  if (!Number.isFinite(viewportHeight) || viewportHeight <= 0) {
    return {
      currentPage: firstPage,
      visibleRange: { min: firstPage, max: firstPage },
      prefetchRange: { min: firstPage, max: Math.min(lastPage, firstPage + lazyRadius) },
    };
  }

  const viewTop = safeScrollY;
  const viewBottom = safeScrollY + viewportHeight;
  const viewCenter = safeScrollY + viewportHeight / 2;

  const bufTop = safeScrollY - viewportHeight;
  const bufBottom = safeScrollY + viewportHeight * 2;

  let maxOverlap = 0;
  let bestPage = firstPage;
  let closestPage = firstPage;
  let closestDist = Number.POSITIVE_INFINITY;

  let visMin: number | null = null;
  let visMax: number | null = null;
  let bufMin: number | null = null;
  let bufMax: number | null = null;

  for (const r of rects) {
    const rTop = r.y;
    const rBottom = r.y + r.height;

    const overlap = Math.max(0, Math.min(viewBottom, rBottom) - Math.max(viewTop, rTop));
    if (overlap > 0) {
      if (visMin === null) visMin = r.page;
      visMax = r.page;
      if (overlap > maxOverlap + 0.5) {
        maxOverlap = overlap;
        bestPage = r.page;
      }
    }

    const centerDist = Math.abs((rTop + r.height / 2) - viewCenter);
    if (centerDist < closestDist) {
      closestDist = centerDist;
      closestPage = r.page;
    }

    if (rBottom > bufTop && rTop < bufBottom) {
      if (bufMin === null) bufMin = r.page;
      bufMax = r.page;
    }
  }

  const currentPage = maxOverlap > 0 ? bestPage : closestPage;
  const visibleRange =
    visMin !== null && visMax !== null
      ? { min: visMin, max: visMax }
      : { min: currentPage, max: currentPage };

  const prefetchMin = Math.max(
    firstPage,
    Math.min(bufMin ?? visibleRange.min, visibleRange.min - lazyRadius),
  );
  const prefetchMax = Math.min(
    lastPage,
    Math.max(bufMax ?? visibleRange.max, visibleRange.max + lazyRadius),
  );

  return {
    currentPage,
    visibleRange,
    prefetchRange: { min: prefetchMin, max: prefetchMax },
  };
}

export function computeUncappedTargetDpi(containerWidth: number, zoom: number, compact = false): number {
  const safeWidth = Number.isFinite(containerWidth) && containerWidth > 0 ? containerWidth : compact ? 360 : 860;
  const safeZoom = Number.isFinite(zoom) && zoom > 0 ? zoom : 1.0;

  let baseDpi: number;
  if (compact || safeWidth <= 480) {
    const t = Math.max(0, Math.min(1, (safeWidth - 320) / 160));
    baseDpi = Math.round((96 + t * 12) / 4) * 4;
  } else {
    const t = Math.max(0, Math.min(1, (safeWidth - 480) / 300));
    baseDpi = Math.round((132 + t * 12) / 4) * 4;
  }

  const scaled = Math.round((baseDpi * safeZoom) / 4) * 4;
  return Math.max(72, Math.min(220, scaled));
}

export function computeTargetDpi(
  containerWidth: number,
  zoom: number,
  compact = false,
  pageDim?: { widthPt: number; heightPt: number },
): number {
  const requestedDpi = computeUncappedTargetDpi(containerWidth, zoom, compact);
  if (!pageDim) return requestedDpi;
  const limits = getStage2Limits(compact);
  return computeSafeRenderDpi({
    widthPt: pageDim.widthPt,
    heightPt: pageDim.heightPt,
    requestedDpi,
    maxDimPx: limits.maxDimPx,
    maxPixels: limits.maxPixels,
  });
}

export function computePreviewDpi(
  pageDim?: { widthPt: number; heightPt: number },
  basePreviewDpi = 54,
): number {
  if (!pageDim) return basePreviewDpi;
  return computeSafeRenderDpi({
    widthPt: pageDim.widthPt,
    heightPt: pageDim.heightPt,
    requestedDpi: basePreviewDpi,
    maxDimPx: PREVIEW_LIMITS.maxDimPx,
    maxPixels: PREVIEW_LIMITS.maxPixels,
  });
}

export interface VisibleRegionInput {
  scrollX: number;
  scrollY: number;
  viewportWidth: number;
  viewportHeight: number;
  pageLeftX: number;
  pageTopY: number;
  displayWidth: number;
  displayHeight: number;
  overscan?: number;
}

export interface NormalizedRegion {
  xNorm: number;
  yNorm: number;
  wNorm: number;
  hNorm: number;
}

export function computeVisiblePageRegion({
  scrollX,
  scrollY,
  viewportWidth,
  viewportHeight,
  pageLeftX,
  pageTopY,
  displayWidth,
  displayHeight,
  overscan = 0.1,
}: VisibleRegionInput): NormalizedRegion | null {
  if (displayWidth <= 0 || displayHeight <= 0 || viewportWidth <= 0 || viewportHeight <= 0) {
    return null;
  }
  const safeScrollX = Number.isFinite(scrollX) ? Math.max(0, scrollX) : 0;
  const safeScrollY = Number.isFinite(scrollY) ? Math.max(0, scrollY) : 0;
  const visLeft = Math.max(0, safeScrollX - pageLeftX);
  const visRight = Math.min(displayWidth, safeScrollX + viewportWidth - pageLeftX);
  const visTop = Math.max(0, safeScrollY - pageTopY);
  const visBottom = Math.min(displayHeight, safeScrollY + viewportHeight - pageTopY);

  if (visRight <= visLeft || visBottom <= visTop) {
    return null;
  }

  const rawX = visLeft / displayWidth;
  const rawY = visTop / displayHeight;
  const rawW = (visRight - visLeft) / displayWidth;
  const rawH = (visBottom - visTop) / displayHeight;

  const padX = rawW * overscan;
  const padY = rawH * overscan;
  const xNorm = Math.max(0, rawX - padX);
  const yNorm = Math.max(0, rawY - padY);
  const x2 = Math.min(1, rawX + rawW + padX);
  const y2 = Math.min(1, rawY + rawH + padY);

  return {
    xNorm,
    yNorm,
    wNorm: Math.max(0.01, x2 - xNorm),
    hNorm: Math.max(0.01, y2 - yNorm),
  };
}

export interface ScheduledTaskHandle<T> {
  promise: Promise<T>;
  cancel: () => void;
  setPriority: (priority: number) => void;
}

export function createRenderRequestScheduler(maxConcurrent = 3) {
  interface QueueItem<T> {
    key: string;
    priority: number;
    run: () => Promise<T>;
    resolve: (val: T) => void;
    reject: (err: unknown) => void;
    cancelled: boolean;
    started: boolean;
  }

  const queue: Array<QueueItem<unknown>> = [];
  let active = 0;

  function drain(): void {
    while (active < maxConcurrent && queue.length > 0) {
      let bestIdx = 0;
      for (let i = 1; i < queue.length; i++) {
        if (queue[i].priority < queue[bestIdx].priority) {
          bestIdx = i;
        }
      }
      const [item] = queue.splice(bestIdx, 1);
      if (item.cancelled) continue;
      item.started = true;
      active++;
      let p: Promise<unknown>;
      try {
        p = Promise.resolve(item.run());
      } catch (err) {
        p = Promise.reject(err);
      }
      p.then(
        (val) => item.resolve(val),
        (err) => item.reject(err),
      ).finally(() => {
        active--;
        drain();
      });
    }
  }

  function schedule<T>(key: string, priority: number, run: () => Promise<T>): ScheduledTaskHandle<T> {
    let itemRef: QueueItem<T> | null = null;
    const promise = new Promise<T>((resolve, reject) => {
      const item: QueueItem<T> = {
        key,
        priority,
        run,
        resolve,
        reject,
        cancelled: false,
        started: false,
      };
      itemRef = item;
      queue.push(item as QueueItem<unknown>);
      drain();
    });

    return {
      promise,
      cancel: () => {
        if (!itemRef || itemRef.cancelled || itemRef.started) return;
        itemRef.cancelled = true;
        const idx = queue.indexOf(itemRef as QueueItem<unknown>);
        if (idx !== -1) {
          queue.splice(idx, 1);
          itemRef.reject(new Error(`Cancelled render request: ${key}`));
        }
      },
      setPriority: (nextPriority: number) => {
        if (!itemRef || itemRef.cancelled || itemRef.started) return;
        itemRef.priority = nextPriority;
      },
    };
  }

  return {
    schedule,
    getStats: () => ({ active, queued: queue.length, maxConcurrent }),
  };
}

export const MIN_ZOOM = 0.5;
export const MAX_ZOOM = 3.0;
export const ZOOM_STEPS = [0.5, 0.75, 1.0, 1.25, 1.5, 2.0, 2.5, 3.0] as const;

export function clampZoom(zoom: number, minZoom = MIN_ZOOM, maxZoom = MAX_ZOOM): number {
  if (!Number.isFinite(zoom) || zoom <= 0) return 1.0;
  const clamped = Math.max(minZoom, Math.min(maxZoom, zoom));
  return Math.round(clamped * 1000) / 1000;
}

export function computePinchZoom(
  initialZoom: number,
  initialDistance: number,
  currentDistance: number,
  minZoom = MIN_ZOOM,
  maxZoom = MAX_ZOOM,
): number {
  const safeInitZoom = clampZoom(initialZoom, minZoom, maxZoom);
  if (!Number.isFinite(initialDistance) || initialDistance <= 0 || !Number.isFinite(currentDistance) || currentDistance <= 0) {
    return safeInitZoom;
  }
  return clampZoom(safeInitZoom * (currentDistance / initialDistance), minZoom, maxZoom);
}

export function computeWheelZoom(
  currentZoom: number,
  deltaY: number,
  minZoom = MIN_ZOOM,
  maxZoom = MAX_ZOOM,
): number {
  const safeZoom = clampZoom(currentZoom, minZoom, maxZoom);
  if (!Number.isFinite(deltaY) || deltaY === 0) return safeZoom;
  const boundedDelta = Math.max(-80, Math.min(80, deltaY));
  const factor = Math.exp(-boundedDelta * 0.008);
  return clampZoom(safeZoom * factor, minZoom, maxZoom);
}

export interface ZoomAnchorInput {
  oldRects: ReadonlyArray<PageLayoutRect>;
  newRects: ReadonlyArray<PageLayoutRect>;
  oldOffset: number;
  viewportHeight: number;
  contentPaddingBottom?: number;
}

export function computeZoomAnchoredScrollOffset({
  oldRects,
  newRects,
  oldOffset,
  viewportHeight,
  contentPaddingBottom = 0,
}: ZoomAnchorInput): number {
  if (oldRects.length === 0 || newRects.length === 0) return 0;

  const safeOffset = Number.isFinite(oldOffset) ? Math.max(0, oldOffset) : 0;
  const safeViewport = Number.isFinite(viewportHeight) && viewportHeight > 0 ? viewportHeight : 0;
  const oldCenterY = safeOffset + safeViewport / 2;

  let anchorIdx = 0;
  let bestDist = Number.POSITIVE_INFINITY;
  for (let i = 0; i < oldRects.length; i++) {
    const r = oldRects[i];
    const rBottom = r.y + r.height;
    const dist = oldCenterY < r.y ? r.y - oldCenterY : oldCenterY > rBottom ? oldCenterY - rBottom : 0;
    if (dist < bestDist) {
      bestDist = dist;
      anchorIdx = i;
      if (dist === 0) break;
    }
  }

  const oldRect = oldRects[anchorIdx];
  const rawRatio = (oldCenterY - oldRect.y) / Math.max(1, oldRect.height);
  const ratio = Math.max(0, Math.min(1, rawRatio));

  const newRect =
    newRects.find((r) => r.page === oldRect.page) ??
    newRects[Math.min(anchorIdx, newRects.length - 1)];

  const lastRect = newRects[newRects.length - 1];
  const totalHeight = Math.max(0, lastRect.y + lastRect.height + Math.max(0, contentPaddingBottom));
  const maxScroll = Math.max(0, totalHeight - safeViewport);

  const rawNewOffset = newRect.y + ratio * newRect.height - safeViewport / 2;
  return Math.max(0, Math.min(maxScroll, rawNewOffset));
}
