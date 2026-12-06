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

export function computeTargetDpi(containerWidth: number, zoom: number, compact = false): number {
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
