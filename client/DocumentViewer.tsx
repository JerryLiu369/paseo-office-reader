import type { PluginHostProps } from "@getpaseo/plugin/client";
import { useRpc } from "@getpaseo/plugin/client";
import { DocumentFrame, Icon, Loading, ScrollView, TextInput, copyText, useToast } from "@getpaseo/plugin/client/ui";
import {
  Component,
  createElement,
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from "react";
import type { GestureResponderEvent, LayoutChangeEvent, NativeScrollEvent, NativeSyntheticEvent } from "react-native";
import { ActivityIndicator, Image, Platform, Pressable, Text, View, useWindowDimensions } from "react-native";
import type { OpenDocumentResult, PageDimension, PageTextLayer } from "../shared/contracts";
import { getDocumentPdfRpc, getPageTextLayerRpc, getPageTextRpc, renderPageRegionRpc, renderPageRpc, searchPdfRpc } from "../shared/contracts";
import { MANUAL_VECTOR_PDF_MAX_BYTES, resolveViewMode, type PreferredViewMode } from "../shared/view-mode";
import {
  MAX_ZOOM,
  MIN_ZOOM,
  ZOOM_STEPS,
  buildPageRects,
  clampZoom,
  computePinchZoom,
  computePreviewDpi,
  computeScrollWindow,
  computeTargetDpi,
  computeUncappedTargetDpi,
  computeVisiblePageRegion,
  computeWheelZoom,
  computeZoomAnchoredScrollOffset,
  createRenderRequestScheduler,
  type MeasuredPageLayout,
  type ScheduledTaskHandle,
} from "./scroll-math";

type PdfDoc = Extract<OpenDocumentResult, { mode: "pdf" }>;
type Theme = PluginHostProps["theme"];

interface CachedClientPage {
  dataUri: string;
  widthPt: number;
  heightPt: number;
}

interface WebElementLike {
  scrollIntoView?: (opts?: { behavior?: "smooth" | "auto"; block?: "start" | "center" | "end" }) => void;
  dataset?: Record<string, string | undefined>;
}

interface WebTouchLike {
  clientX: number;
  clientY: number;
}

interface WebGestureEventLike {
  ctrlKey?: boolean;
  deltaY?: number;
  scale?: number;
  touches?: ArrayLike<WebTouchLike>;
  preventDefault?: () => void;
  stopPropagation?: () => void;
}

interface WebGestureTargetLike {
  addEventListener?: (
    type: string,
    listener: (e: WebGestureEventLike) => void,
    options?: { passive?: boolean },
  ) => void;
  removeEventListener?: (
    type: string,
    listener: (e: WebGestureEventLike) => void,
    options?: { passive?: boolean },
  ) => void;
}

interface ScrollViewHandle {
  scrollTo?: (opts: { x?: number; y?: number; animated?: boolean }) => void;
}

interface IntersectionEntryLike {
  target: WebElementLike;
  isIntersecting: boolean;
  intersectionRatio: number;
}

interface IntersectionObserverLike {
  observe: (target: WebElementLike) => void;
  unobserve: (target: WebElementLike) => void;
  disconnect: () => void;
}

interface WebGlobalLike {
  document?: {
    getElementById?: (id: string) => unknown;
    createElement?: (tag: string) => { id?: string; textContent?: string | null };
    head?: { appendChild?: (node: unknown) => void };
  };
  Blob?: new (parts: unknown[], options?: { type?: string }) => unknown;
  URL?: {
    createObjectURL?: (blob: unknown) => string;
    revokeObjectURL?: (url: string) => void;
  };
  atob?: (data: string) => string;
  requestAnimationFrame?: (cb: () => void) => number;
  cancelAnimationFrame?: (id: number) => void;
  IntersectionObserver?: new (
    cb: (entries: IntersectionEntryLike[]) => void,
    opts?: { root?: unknown; rootMargin?: string; threshold?: number | number[] },
  ) => IntersectionObserverLike;
  addEventListener?: (
    t: string,
    fn: (e: { key?: string; target?: { tagName?: string } | null; preventDefault?: () => void }) => void,
  ) => void;
  removeEventListener?: (
    t: string,
    fn: (e: { key?: string; target?: { tagName?: string } | null; preventDefault?: () => void }) => void,
  ) => void;
}

const BASE_PREVIEW_DPI = 54;
const MAX_CLIENT_IMAGE_CACHE = 48;
const MAX_CLIENT_LATEST_CACHE = 32;
const MAX_CLIENT_TEXT_CACHE = 32;
const LAZY_WINDOW_RADIUS = 2;
const MAX_CLIENT_CONCURRENT_RENDERS = 4;
const SCROLL_SETTLE_DELAY_MS = 120;
const REGION_SETTLE_DELAY_MS = 220;
const TEXT_LAYER_SETTLE_DELAY_MS = 450;

interface RegionOverlayData {
  dataUrl: string;
  xNorm: number;
  yNorm: number;
  wNorm: number;
  hNorm: number;
  dpi: number;
}

function lruPut<V>(cache: Map<string, V>, key: string, val: V, maxEntries: number): void {
  if (cache.has(key)) {
    cache.delete(key);
  } else if (cache.size >= maxEntries) {
    const oldest = cache.keys().next().value;
    if (oldest !== undefined) cache.delete(oldest);
  }
  cache.set(key, val);
}

function getWebGlobal(): WebGlobalLike | null {
  if (typeof globalThis === "undefined") return null;
  return globalThis as unknown as WebGlobalLike;
}

function supportsWebBlobUrl(): boolean {
  if (Platform.OS !== "web") return false;
  const g = getWebGlobal();
  return Boolean(
    g &&
      typeof g.Blob === "function" &&
      typeof g.URL?.createObjectURL === "function" &&
      typeof g.URL?.revokeObjectURL === "function" &&
      typeof g.atob === "function",
  );
}

function base64ToPdfBlobUrl(base64: string): string {
  const g = getWebGlobal();
  if (!g || typeof g.Blob !== "function" || typeof g.URL?.createObjectURL !== "function" || typeof g.atob !== "function") {
    throw new Error("当前运行环境不支持 Blob URL");
  }
  const binary = g.atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  const blob = new g.Blob([bytes], { type: "application/pdf" });
  return g.URL.createObjectURL(blob);
}

function revokeBlobUrl(url: string | null | undefined): void {
  if (!url || !url.startsWith("blob:")) return;
  const g = getWebGlobal();
  g?.URL?.revokeObjectURL?.(url);
}

class DocumentFrameErrorBoundary extends Component<
  { onError: () => void; children: ReactNode },
  { hasError: boolean }
> {
  state = { hasError: false };

  static getDerivedStateFromError(): { hasError: boolean } {
    return { hasError: true };
  }

  componentDidCatch(): void {
    this.props.onError();
  }

  render(): ReactNode {
    if (this.state.hasError) return null;
    return this.props.children;
  }
}

const SelectableTextOverlay = memo(function SelectableTextOverlay({
  textLayer,
  displayWidth,
  displayHeight,
}: {
  textLayer: PageTextLayer;
  displayWidth: number;
  displayHeight: number;
}) {
  if (Platform.OS !== "web" || textLayer.lines.length === 0) return null;

  const pageW = Math.max(1, textLayer.widthPt);
  const pageH = Math.max(1, textLayer.heightPt);

  return createElement(
    "div",
    {
      className: "office-reader-text-layer",
      style: {
        position: "absolute",
        inset: 0,
        overflow: "hidden",
        pointerEvents: "auto",
        userSelect: "text",
        WebkitUserSelect: "text",
        cursor: "text",
      },
    },
    textLayer.lines.map((line, li) => {
      const lineW = Math.max(0.5, line.xMax - line.xMin);
      const lineH = Math.max(0.5, line.yMax - line.yMin);
      const lineLeftPct = (line.xMin / pageW) * 100;
      const lineTopPct = (line.yMin / pageH) * 100;
      const lineWidthPct = (lineW / pageW) * 100;
      const lineHeightPct = (lineH / pageH) * 100;

      return createElement(
        "div",
        {
          key: li,
          style: {
            position: "absolute",
            left: `${lineLeftPct}%`,
            top: `${lineTopPct}%`,
            width: `${lineWidthPct}%`,
            height: `${lineHeightPct}%`,
            pointerEvents: "auto",
          },
        },
        line.words.map((w, wi) => {
          const wordLeftPct = ((w.xMin - line.xMin) / lineW) * 100;
          const wordTopPct = ((w.yMin - line.yMin) / lineH) * 100;
          const wordWidthPct = ((w.xMax - w.xMin) / lineW) * 100;
          const wordHeightPct = ((w.yMax - w.yMin) / lineH) * 100;
          const wordHeightPx = ((w.yMax - w.yMin) / pageH) * displayHeight;
          const fontSizePx = Math.max(6, wordHeightPx * 0.82);
          const content = wi < line.words.length - 1 ? `${w.text} ` : w.text;

          return createElement(
            "span",
            {
              key: wi,
              style: {
                position: "absolute",
                left: `${wordLeftPct}%`,
                top: `${wordTopPct}%`,
                width: `${wordWidthPct}%`,
                height: `${wordHeightPct}%`,
                fontSize: `${fontSizePx}px`,
                lineHeight: `${Math.max(6, wordHeightPx)}px`,
                color: "transparent",
                whiteSpace: "pre",
                overflow: "visible",
                fontFamily: "sans-serif",
                userSelect: "text",
                WebkitUserSelect: "text",
              },
            },
            content,
          );
        }),
      );
    }),
  );
});

const PageSlot = memo(function PageSlot({
  docId,
  pageCount,
  dim,
  dpi,
  previewDpi,
  isDpiCapped,
  zoom,
  displayWidth,
  displayHeight,
  pageLeftX,
  estimatedTopY,
  isNearViewport,
  isVisible,
  isCurrentPage,
  isScrollSettled,
  isRegionSettled,
  isScannedDoc,
  theme,
  imageCacheRef,
  latestImageCacheRef,
  textCacheRef,
  scrollXRef,
  scrollYRef,
  viewportWidthRef,
  viewportHeightRef,
  pageMeasurementsRef,
  requestPageImage,
  requestPageRegion,
  cancelQueuedPageImage,
  onSettledCurrentPage,
  getPageTextLayer,
  onTextLayerEmptyResult,
  onToggleSmartZoom,
  registerNode,
  onPageLayout,
}: {
  docId: string;
  pageCount: number;
  dim: PageDimension;
  dpi: number;
  previewDpi: number;
  isDpiCapped: boolean;
  zoom: number;
  displayWidth: number;
  displayHeight: number;
  pageLeftX: number;
  estimatedTopY: number;
  isNearViewport: boolean;
  isVisible: boolean;
  isCurrentPage: boolean;
  isScrollSettled: boolean;
  isRegionSettled: boolean;
  isScannedDoc: boolean;
  theme: Theme;
  imageCacheRef: React.MutableRefObject<Map<string, CachedClientPage>>;
  latestImageCacheRef: React.MutableRefObject<Map<string, CachedClientPage>>;
  textCacheRef: React.MutableRefObject<Map<string, PageTextLayer>>;
  scrollXRef: React.MutableRefObject<number>;
  scrollYRef: React.MutableRefObject<number>;
  viewportWidthRef: React.MutableRefObject<number>;
  viewportHeightRef: React.MutableRefObject<number>;
  pageMeasurementsRef: React.MutableRefObject<Map<number, MeasuredPageLayout>>;
  requestPageImage: (
    imageKey: string,
    input: { docId: string; page: number; dpi: number; prefetch: boolean },
    priority: number,
    isTargetDpi: boolean,
  ) => Promise<CachedClientPage>;
  requestPageRegion: (input: {
    docId: string;
    page: number;
    xNorm: number;
    yNorm: number;
    wNorm: number;
    hNorm: number;
    targetWidthPx: number;
  }) => Promise<RegionOverlayData>;
  cancelQueuedPageImage: (imageKey: string) => void;
  onSettledCurrentPage: (page: number, dpi: number) => void;
  getPageTextLayer: (input: { docId: string; page: number }) => Promise<PageTextLayer>;
  onTextLayerEmptyResult: (isEmpty: boolean) => void;
  onToggleSmartZoom: () => void;
  registerNode: (page: number, node: unknown) => void;
  onPageLayout: (page: number, y: number, height: number) => void;
}) {
  const imageKey = `${docId}|${dim.page}|${dpi}`;
  const previewKey = `${docId}|${dim.page}|${previewDpi}`;
  const pageLatestKey = `${docId}|${dim.page}`;
  const textKey = `${docId}|${dim.page}`;
  const [regionOverlay, setRegionOverlay] = useState<RegionOverlayData | null>(null);
  const lastTapRef = useRef<{ time: number; x: number; y: number } | null>(null);

  const pickBestCached = useCallback(
    () =>
      imageCacheRef.current.get(imageKey) ??
      imageCacheRef.current.get(previewKey) ??
      latestImageCacheRef.current.get(pageLatestKey) ??
      null,
    [imageKey, previewKey, pageLatestKey, imageCacheRef, latestImageCacheRef],
  );

  const [pageData, setPageData] = useState<CachedClientPage | null>(pickBestCached);
  const [textLayer, setTextLayer] = useState<PageTextLayer | null>(() => textCacheRef.current.get(textKey) ?? null);
  const [loading, setLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    setPageData(pickBestCached());
    setError(null);
  }, [pickBestCached]);

  useEffect(() => {
    setTextLayer(textCacheRef.current.get(textKey) ?? null);
  }, [textKey, textCacheRef]);

  useEffect(() => {
    setRegionOverlay(null);
  }, [docId, dim.page]);

  useEffect(() => {
    if (!isNearViewport) {
      cancelQueuedPageImage(imageKey);
      if (dpi > previewDpi) {
        cancelQueuedPageImage(previewKey);
      }
      return;
    }

    let cancelled = false;
    const targetCached = imageCacheRef.current.get(imageKey);
    if (targetCached) {
      lruPut(latestImageCacheRef.current, pageLatestKey, targetCached, MAX_CLIENT_LATEST_CACHE);
      setPageData(targetCached);
      setLoading(false);
      setError(null);
      return;
    }

    const fallbackCached = pickBestCached();
    if (fallbackCached) {
      setPageData(fallbackCached);
      setLoading(false);
    } else {
      setLoading(true);
    }
    setError(null);

    if (dpi > previewDpi && !fallbackCached) {
      void requestPageImage(
        previewKey,
        { docId, page: dim.page, dpi: previewDpi, prefetch: false },
        0,
        false,
      )
        .then((previewEntry) => {
          if (cancelled) return;
          if (!imageCacheRef.current.has(imageKey)) {
            setPageData(previewEntry);
            setLoading(false);
          }
        })
        .catch(() => {
          // Stage 2 high-DPI request handles final state
        });
    }

    const priority = isVisible ? 0 : 1;
    void requestPageImage(imageKey, { docId, page: dim.page, dpi, prefetch: false }, priority, true)
      .then((entry) => {
        if (cancelled) return;
        setPageData(entry);
        setLoading(false);
      })
      .catch((err) => {
        if (cancelled) return;
        if (err instanceof Error && err.message.startsWith("Cancelled render request:")) {
          setLoading(false);
          return;
        }
        if (!pickBestCached()) {
          setError(err instanceof Error ? err.message : String(err));
        }
        setLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [
    isNearViewport,
    isVisible,
    docId,
    dim.page,
    dpi,
    previewDpi,
    imageKey,
    previewKey,
    pageLatestKey,
    imageCacheRef,
    latestImageCacheRef,
    pickBestCached,
    requestPageImage,
    cancelQueuedPageImage,
  ]);

  useEffect(() => {
    if (!isCurrentPage || !isScrollSettled) return;
    if (!imageCacheRef.current.has(imageKey)) return;
    onSettledCurrentPage(dim.page, dpi);
  }, [isCurrentPage, isScrollSettled, imageKey, dim.page, dpi, imageCacheRef, onSettledCurrentPage]);

  useEffect(() => {
    if (zoom < 1.05 && !isDpiCapped) {
      setRegionOverlay(null);
      return;
    }
    if (!isVisible || !isRegionSettled) return;
    if (zoom < 1.6 && !isDpiCapped) return;

    const measured = pageMeasurementsRef.current.get(dim.page);
    const pageTopY = measured ? measured.y : estimatedTopY;
    const pageH = measured && measured.height > 0 ? measured.height : displayHeight;
    const region = computeVisiblePageRegion({
      scrollX: scrollXRef.current,
      scrollY: scrollYRef.current,
      viewportWidth: viewportWidthRef.current,
      viewportHeight: viewportHeightRef.current,
      pageLeftX,
      pageTopY,
      displayWidth,
      displayHeight: pageH,
      overscan: 0.1,
    });
    if (!region) return;
    if (zoom < 1.6 && region.wNorm >= 0.98 && region.hNorm >= 0.98 && zoom <= 1.05) {
      return;
    }

    const dpr =
      typeof globalThis !== "undefined" && typeof (globalThis as { devicePixelRatio?: number }).devicePixelRatio === "number"
        ? Math.min(3, Math.max(1, (globalThis as unknown as { devicePixelRatio: number }).devicePixelRatio))
        : 2;
    const targetWidthPx = Math.min(4096, Math.max(256, Math.round(region.wNorm * displayWidth * dpr)));

    let cancelled = false;
    void requestPageRegion({
      docId,
      page: dim.page,
      xNorm: region.xNorm,
      yNorm: region.yNorm,
      wNorm: region.wNorm,
      hNorm: region.hNorm,
      targetWidthPx,
    })
      .then((res) => {
        if (cancelled) return;
        setRegionOverlay(res);
      })
      .catch(() => {});

    return () => {
      cancelled = true;
    };
  }, [
    isVisible,
    isRegionSettled,
    zoom,
    isDpiCapped,
    docId,
    dim.page,
    pageLeftX,
    estimatedTopY,
    displayWidth,
    displayHeight,
    scrollXRef,
    scrollYRef,
    viewportWidthRef,
    viewportHeightRef,
    pageMeasurementsRef,
    requestPageRegion,
  ]);

  useEffect(() => {
    if (Platform.OS !== "web" || isScannedDoc) return;
    const cached = textCacheRef.current.get(textKey);
    if (cached) {
      setTextLayer(cached);
      return;
    }
    if (!isVisible || !isScrollSettled) return;

    let cancelled = false;
    const timer = setTimeout(() => {
      void getPageTextLayer({ docId, page: dim.page })
        .then((res) => {
          if (cancelled) return;
          onTextLayerEmptyResult(res.lines.length === 0);
          lruPut(textCacheRef.current, textKey, res, MAX_CLIENT_TEXT_CACHE);
          setTextLayer(res);
        })
        .catch(() => {});
    }, TEXT_LAYER_SETTLE_DELAY_MS);

    return () => {
      cancelled = true;
      clearTimeout(timer);
    };
  }, [
    isVisible,
    isScrollSettled,
    isScannedDoc,
    docId,
    dim.page,
    textKey,
    textCacheRef,
    getPageTextLayer,
    onTextLayerEmptyResult,
  ]);

  const setRef = useCallback(
    (node: unknown) => {
      registerNode(dim.page, node);
    },
    [dim.page, registerNode],
  );

  const handleLayout = useCallback(
    (e: LayoutChangeEvent) => {
      const { y, height } = e.nativeEvent.layout;
      onPageLayout(dim.page, y, height);
    },
    [dim.page, onPageLayout],
  );

  const resolvedPageData = pageData ?? pickBestCached();

  return (
    <View
      ref={setRef as never}
      onLayout={handleLayout}
      style={{
        alignItems: "center",
        marginBottom: 16,
      }}
    >
      <View
        {...(Platform.OS === "web" ? { onDoubleClick: onToggleSmartZoom } : {})}
        onTouchEnd={(e) => {
          if (Platform.OS === "web") return;
          if (e.nativeEvent.touches && e.nativeEvent.touches.length > 0) return;
          const touch = e.nativeEvent.changedTouches?.[0];
          if (!touch) return;
          const now = Date.now();
          const prev = lastTapRef.current;
          if (
            prev &&
            now - prev.time < 280 &&
            Math.hypot(touch.pageX - prev.x, touch.pageY - prev.y) < 28
          ) {
            lastTapRef.current = null;
            onToggleSmartZoom();
          } else {
            lastTapRef.current = { time: now, x: touch.pageX, y: touch.pageY };
          }
        }}
        style={{
          width: displayWidth,
          height: displayHeight,
          backgroundColor: "#ffffff",
          borderRadius: 4,
          borderWidth: 1,
          borderColor: theme.colors.border,
          overflow: "hidden",
          justifyContent: "center",
          alignItems: "center",
          position: "relative",
        }}
      >
        {isNearViewport && resolvedPageData ? (
          Platform.OS === "web" ? (
            <>
              {createElement("img", {
                src: resolvedPageData.dataUri,
                alt: `Page ${dim.page}`,
                draggable: false,
                style: {
                  width: `${displayWidth}px`,
                  height: `${displayHeight}px`,
                  display: "block",
                  objectFit: "contain",
                  userSelect: "none",
                  WebkitUserSelect: "none",
                  pointerEvents: "none",
                },
              })}
              {regionOverlay &&
                createElement("img", {
                  src: regionOverlay.dataUrl,
                  alt: `Page ${dim.page} detail`,
                  draggable: false,
                  style: {
                    position: "absolute",
                    left: `${regionOverlay.xNorm * 100}%`,
                    top: `${regionOverlay.yNorm * 100}%`,
                    width: `${regionOverlay.wNorm * 100}%`,
                    height: `${regionOverlay.hNorm * 100}%`,
                    display: "block",
                    objectFit: "fill",
                    userSelect: "none",
                    WebkitUserSelect: "none",
                    pointerEvents: "none",
                  },
                })}
              {textLayer && (
                <SelectableTextOverlay
                  textLayer={textLayer}
                  displayWidth={displayWidth}
                  displayHeight={displayHeight}
                />
              )}
            </>
          ) : (
            <>
              <Image
                source={{ uri: resolvedPageData.dataUri }}
                style={{ width: displayWidth, height: displayHeight }}
                resizeMode="contain"
              />
              {regionOverlay && (
                <Image
                  source={{ uri: regionOverlay.dataUrl }}
                  style={{
                    position: "absolute",
                    left: `${regionOverlay.xNorm * 100}%`,
                    top: `${regionOverlay.yNorm * 100}%`,
                    width: `${regionOverlay.wNorm * 100}%`,
                    height: `${regionOverlay.hNorm * 100}%`,
                  }}
                  resizeMode="stretch"
                />
              )}
            </>
          )
        ) : isNearViewport && loading ? (
          <View style={{ gap: 8, alignItems: "center" }}>
            <ActivityIndicator size="small" color={theme.colors.accent} />
            <Text style={{ color: "#666666", fontSize: 12 }}>正在渲染第 {dim.page} 页...</Text>
          </View>
        ) : isNearViewport && error ? (
          <Text style={{ color: theme.colors.statusDanger, fontSize: 13, padding: 16 }}>{error}</Text>
        ) : null}
      </View>

      <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11, marginTop: 6 }}>
        {dim.page} / {pageCount}
      </Text>
    </View>
  );
});

export function DocumentViewer({
  doc,
  fileName,
  getFileUrl,
  theme,
  compact,
}: {
  doc: PdfDoc;
  fileName: string;
  getFileUrl?: () => Promise<string>;
  theme: Theme;
  compact: boolean;
}) {
  const renderPage = useRpc(renderPageRpc);
  const renderPageRegion = useRpc(renderPageRegionRpc);
  const getDocumentPdf = useRpc(getDocumentPdfRpc);
  const searchPdf = useRpc(searchPdfRpc);
  const getPageText = useRpc(getPageTextRpc);
  const getPageTextLayer = useRpc(getPageTextLayerRpc);
  const toast = useToast();
  const { width: windowWidth } = useWindowDimensions();

  const [preferredMode, setPreferredMode] = useState<PreferredViewMode>("auto");
  const [showModeMenu, setShowModeMenu] = useState(false);
  const [vectorFailed, setVectorFailed] = useState(false);
  const [vectorUrl, setVectorUrl] = useState<string | null>(null);
  const [vectorLoading, setVectorLoading] = useState(false);
  const activeBlobUrlRef = useRef<string | null>(null);

  const [currentPage, setCurrentPage] = useState(1);
  const [pageInput, setPageInput] = useState("1");
  const [zoom, setZoom] = useState(1.0);
  const zoomRef = useRef(1.0);
  const [isPinching, setIsPinching] = useState(false);
  const [showThumbs, setShowThumbs] = useState(false);
  const [showSearch, setShowSearch] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  const [searching, setSearching] = useState(false);
  const [searchResults, setSearchResults] = useState<Array<{ page: number; snippet: string }>>([]);
  const [searchTotal, setSearchTotal] = useState<number | null>(null);
  const [thumbMap, setThumbMap] = useState<Record<number, string>>({});
  const [visibleRange, setVisibleRange] = useState<{ min: number; max: number }>({ min: 1, max: 1 });
  const [prefetchRange, setPrefetchRange] = useState<{ min: number; max: number }>({
    min: 1,
    max: Math.min(doc.pageCount, 1 + LAZY_WINDOW_RADIUS),
  });

  const imageCacheRef = useRef<Map<string, CachedClientPage>>(new Map());
  const latestImageCacheRef = useRef<Map<string, CachedClientPage>>(new Map());
  const textCacheRef = useRef<Map<string, PageTextLayer>>(new Map());
  const pageNodesRef = useRef<Map<number, WebElementLike>>(new Map());
  const pageMeasurementsRef = useRef<Map<number, MeasuredPageLayout>>(new Map());
  const visiblePagesRef = useRef<Set<number>>(new Set());
  const observerRef = useRef<IntersectionObserverLike | null>(null);
  const gestureHostRef = useRef<unknown>(null);
  const scrollContainerRef = useRef<unknown>(null);
  const hScrollContainerRef = useRef<unknown>(null);
  const scrollXRef = useRef<number>(0);
  const scrollYRef = useRef<number>(0);
  const viewportWidthRef = useRef<number>(0);
  const viewportHeightRef = useRef<number>(0);
  const programmaticScrollUntilRef = useRef<number>(0);
  const pendingZoomScrollRef = useRef<{
    offset: number;
    offsetX: number;
    currentPage: number;
    visibleRange: { min: number; max: number };
    prefetchRange: { min: number; max: number };
  } | null>(null);
  const gestureActiveRef = useRef(false);
  const gestureBaseZoomRef = useRef(1.0);
  const pendingWheelDeltaRef = useRef(0);
  const wheelRafRef = useRef<number | null>(null);
  const webPinchDistRef = useRef<number | null>(null);
  const webPinchBaseZoomRef = useRef(1.0);
  const webPinchTargetZoomRef = useRef<number | null>(null);
  const webPinchRafRef = useRef<number | null>(null);
  const nativePinchDistRef = useRef<number | null>(null);
  const nativePinchBaseZoomRef = useRef(1.0);
  const nativePinchPendingZoomRef = useRef<number | null>(null);
  const nativePinchLastUpdateRef = useRef(0);
  const inputFocusedRef = useRef(false);
  const [isScrollSettled, setIsScrollSettled] = useState(true);
  const [isRegionSettled, setIsRegionSettled] = useState(true);
  const [isScannedDoc, setIsScannedDoc] = useState(false);
  const consecutiveEmptyTextPagesRef = useRef(0);
  const [firstPageReadyKey, setFirstPageReadyKey] = useState<string | null>(null);
  const scrollSettleTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const regionSettleTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const renderSchedulerRef = useRef<ReturnType<typeof createRenderRequestScheduler> | null>(null);
  if (!renderSchedulerRef.current) {
    renderSchedulerRef.current = createRenderRequestScheduler(MAX_CLIENT_CONCURRENT_RENDERS);
  }
  const inFlightRenderHandlesRef = useRef<Map<string, ScheduledTaskHandle<CachedClientPage>>>(new Map());

  const trackDecision = useMemo(
    () =>
      resolveViewMode({
        sourceFormat: doc.sourceFormat,
        pdfSizeBytes: doc.pdfSizeBytes,
        platform: Platform.OS,
        hasFileUrl: Boolean(getFileUrl),
        supportsBlobUrl: supportsWebBlobUrl(),
        preferredMode,
        vectorFailed,
      }),
    [doc.sourceFormat, doc.pdfSizeBytes, getFileUrl, preferredMode, vectorFailed],
  );

  useEffect(() => {
    setPreferredMode("auto");
    setShowModeMenu(false);
    setVectorFailed(false);
    setVectorUrl(null);
    setVectorLoading(false);
    setZoom(1.0);
    zoomRef.current = 1.0;
    pendingZoomScrollRef.current = null;
    if (activeBlobUrlRef.current) {
      revokeBlobUrl(activeBlobUrlRef.current);
      activeBlobUrlRef.current = null;
    }
  }, [doc.docId]);

  useEffect(() => {
    return () => {
      if (activeBlobUrlRef.current) {
        revokeBlobUrl(activeBlobUrlRef.current);
        activeBlobUrlRef.current = null;
      }
    };
  }, []);

  useEffect(() => {
    if (trackDecision.mode !== "vector" || !trackDecision.vectorSource) {
      setVectorUrl(null);
      setVectorLoading(false);
      if (activeBlobUrlRef.current) {
        revokeBlobUrl(activeBlobUrlRef.current);
        activeBlobUrlRef.current = null;
      }
      return;
    }

    let cancelled = false;
    setVectorLoading(true);
    setVectorUrl(null);

    const loadVector = async () => {
      if (trackDecision.vectorSource === "file-url" && getFileUrl) {
        const url = await getFileUrl();
        if (!url) throw new Error("Empty file URL");
        return url;
      }
      const res = await getDocumentPdf({
        docId: doc.docId,
        allowLarge: preferredMode === "vector",
      });
      const blobUrl = base64ToPdfBlobUrl(res.base64);
      if (cancelled) {
        revokeBlobUrl(blobUrl);
        return null;
      }
      if (activeBlobUrlRef.current) {
        revokeBlobUrl(activeBlobUrlRef.current);
      }
      activeBlobUrlRef.current = blobUrl;
      return blobUrl;
    };

    void loadVector()
      .then((url) => {
        if (cancelled || !url) return;
        setVectorUrl(url);
        setVectorLoading(false);
      })
      .catch(() => {
        if (cancelled) return;
        if (activeBlobUrlRef.current) {
          revokeBlobUrl(activeBlobUrlRef.current);
          activeBlobUrlRef.current = null;
        }
        setVectorUrl(null);
        setVectorLoading(false);
        setVectorFailed(true);
        toast.show("当前容器不支持直接渲染原样 PDF，已自动切换为逐页高清流式模式", { variant: "info" });
      });

    return () => {
      cancelled = true;
      if (activeBlobUrlRef.current) {
        revokeBlobUrl(activeBlobUrlRef.current);
        activeBlobUrlRef.current = null;
      }
    };
  }, [trackDecision.mode, trackDecision.vectorSource, preferredMode, doc.docId, getFileUrl, getDocumentPdf, toast]);
  const contentPaddingVertical = compact ? 10 : 20;
  const availableWidth = Math.max(280, windowWidth - (showThumbs && !compact ? 220 : 48));
  const baseWidth = Math.min(availableWidth, 860);
  const horizontalPadding = compact ? 8 : 16;
  const uncappedDpi = computeUncappedTargetDpi(baseWidth, zoom, compact);
  const dpi = computeTargetDpi(baseWidth, zoom, compact, doc.pages[0]);

  const markScrolling = useCallback(() => {
    setIsScrollSettled(false);
    setIsRegionSettled(false);
    if (scrollSettleTimerRef.current !== null) {
      clearTimeout(scrollSettleTimerRef.current);
    }
    scrollSettleTimerRef.current = setTimeout(() => {
      scrollSettleTimerRef.current = null;
      setIsScrollSettled(true);
    }, SCROLL_SETTLE_DELAY_MS);
    if (regionSettleTimerRef.current !== null) {
      clearTimeout(regionSettleTimerRef.current);
    }
    regionSettleTimerRef.current = setTimeout(() => {
      regionSettleTimerRef.current = null;
      setIsRegionSettled(true);
    }, REGION_SETTLE_DELAY_MS);
  }, []);

  useEffect(() => {
    return () => {
      if (scrollSettleTimerRef.current !== null) {
        clearTimeout(scrollSettleTimerRef.current);
      }
      if (regionSettleTimerRef.current !== null) {
        clearTimeout(regionSettleTimerRef.current);
      }
      for (const handle of inFlightRenderHandlesRef.current.values()) {
        handle.cancel();
      }
      inFlightRenderHandlesRef.current.clear();
    };
  }, []);

  const requestPageImage = useCallback(
    (
      imageKey: string,
      input: { docId: string; page: number; dpi: number; prefetch: boolean },
      priority: number,
      isTargetDpi: boolean,
    ): Promise<CachedClientPage> => {
      const existing = inFlightRenderHandlesRef.current.get(imageKey);
      if (existing) {
        if (priority === 0) {
          existing.setPriority(0);
        }
        return existing.promise;
      }
      const handle = renderSchedulerRef.current!.schedule(imageKey, priority, async () => {
        const res = await renderPage(input);
        const entry: CachedClientPage = {
          dataUri: res.dataUri,
          widthPt: res.widthPt,
          heightPt: res.heightPt,
        };
        lruPut(imageCacheRef.current, imageKey, entry, MAX_CLIENT_IMAGE_CACHE);
        const pageLatestKey = `${input.docId}|${input.page}`;
        if (isTargetDpi || !latestImageCacheRef.current.has(pageLatestKey)) {
          lruPut(latestImageCacheRef.current, pageLatestKey, entry, MAX_CLIENT_LATEST_CACHE);
        }
        if (input.page === 1 && isTargetDpi) {
          setFirstPageReadyKey(`${input.docId}|${input.dpi}`);
        }
        return entry;
      });
      inFlightRenderHandlesRef.current.set(imageKey, handle);
      void handle.promise.finally(() => {
        if (inFlightRenderHandlesRef.current.get(imageKey) === handle) {
          inFlightRenderHandlesRef.current.delete(imageKey);
        }
      });
      return handle.promise;
    },
    [renderPage],
  );

  const cancelQueuedPageImage = useCallback((imageKey: string) => {
    const existing = inFlightRenderHandlesRef.current.get(imageKey);
    if (existing) {
      existing.cancel();
    }
  }, []);

  const requestPageRegion = useCallback(
    (input: {
      docId: string;
      page: number;
      xNorm: number;
      yNorm: number;
      wNorm: number;
      hNorm: number;
      targetWidthPx: number;
    }) => renderPageRegion(input),
    [renderPageRegion],
  );

  const handleTextLayerEmptyResult = useCallback((isEmpty: boolean) => {
    if (isEmpty) {
      consecutiveEmptyTextPagesRef.current += 1;
      if (consecutiveEmptyTextPagesRef.current >= 2) {
        setIsScannedDoc(true);
      }
    } else {
      consecutiveEmptyTextPagesRef.current = 0;
    }
  }, []);

  const handleSettledCurrentPage = useCallback(
    (page: number, targetDpi: number) => {
      if (trackDecision.mode !== "paged") return;
      if (doc.pageCount <= 16) return;
      void renderPage({ docId: doc.docId, page, dpi: targetDpi, prefetch: true }).catch(() => {});
    },
    [trackDecision.mode, doc.docId, doc.pageCount, renderPage],
  );

  useEffect(() => {
    if (trackDecision.mode !== "paged") return;
    const targetReadyKey = `${doc.docId}|${dpi}`;
    const page1Key = `${doc.docId}|1|${dpi}`;
    if (firstPageReadyKey !== targetReadyKey && !imageCacheRef.current.has(page1Key)) {
      return;
    }

    let cancelled = false;

    const prefetchPage = async (page: number) => {
      if (cancelled) return;
      const dim = doc.pages[page - 1];
      const pageDpi = computeTargetDpi(baseWidth, zoom, compact, dim);
      const key = `${doc.docId}|${page}|${pageDpi}`;
      if (imageCacheRef.current.has(key)) return;
      try {
        await requestPageImage(
          key,
          { docId: doc.docId, page, dpi: pageDpi, prefetch: false },
          2,
          true,
        );
      } catch {
        // Ignore cancelled or transient background prefetch errors
      }
    };

    if (doc.pageCount <= 16) {
      void (async () => {
        for (let p = 2; p <= doc.pageCount; p++) {
          if (cancelled) break;
          await prefetchPage(p);
        }
      })();
    } else {
      const candidates = [currentPage + 1, currentPage + 2, currentPage + 3, currentPage - 1].filter(
        (p) => p >= 1 && p <= doc.pageCount,
      );
      for (const p of candidates) {
        void prefetchPage(p);
      }
    }

    return () => {
      cancelled = true;
    };
  }, [trackDecision.mode, firstPageReadyKey, currentPage, doc.docId, doc.pageCount, dpi, requestPageImage]);

  const pageLayouts = useMemo(() => {
    const raw = doc.pages.map((p) => {
      const displayWidth = Math.round(baseWidth * zoom);
      const displayHeight = Math.round(displayWidth * (p.heightPt / p.widthPt));
      const pageDpi = computeTargetDpi(baseWidth, zoom, compact, p);
      const pagePreviewDpi = computePreviewDpi(p, BASE_PREVIEW_DPI);
      return {
        dim: p,
        displayWidth,
        displayHeight,
        pageDpi,
        pagePreviewDpi,
        isDpiCapped: pageDpi < uncappedDpi,
      };
    });
    const maxPageWidth = raw.reduce((acc, item) => Math.max(acc, item.displayWidth), 0);
    let cursorY = contentPaddingVertical;
    return raw.map((item) => {
      const pageLeftX = horizontalPadding + Math.max(0, (maxPageWidth - item.displayWidth) / 2);
      const estimatedTopY = cursorY;
      cursorY += item.displayHeight + 36;
      return { ...item, pageLeftX, estimatedTopY };
    });
  }, [doc.pages, baseWidth, zoom, compact, uncappedDpi, contentPaddingVertical, horizontalPadding]);

  const pageRectInputs = useMemo(
    () => pageLayouts.map((item) => ({ page: item.dim.page, displayHeight: item.displayHeight })),
    [pageLayouts],
  );

  useEffect(() => {
    if (Platform.OS !== "web") return;
    const g = getWebGlobal();
    const docObj = g?.document;
    if (!docObj?.getElementById || !docObj.createElement || !docObj.head?.appendChild) return;
    const styleId = "office-reader-text-layer-style";
    if (docObj.getElementById(styleId)) return;
    const styleEl = docObj.createElement("style");
    styleEl.id = styleId;
    styleEl.textContent = `
      .office-reader-text-layer {
        user-select: text;
        -webkit-user-select: text;
      }
      .office-reader-text-layer ::selection {
        background: rgba(59, 130, 246, 0.32);
        color: transparent;
      }
      .office-reader-text-layer ::-moz-selection {
        background: rgba(59, 130, 246, 0.32);
        color: transparent;
      }
    `;
    docObj.head.appendChild(styleEl);
  }, []);

  const syncScrollWindow = useCallback(
    (nextScrollY?: number, nextViewportHeight?: number) => {
      if (typeof nextScrollY === "number" && Number.isFinite(nextScrollY)) {
        scrollYRef.current = Math.max(0, nextScrollY);
      }
      if (typeof nextViewportHeight === "number" && Number.isFinite(nextViewportHeight) && nextViewportHeight > 0) {
        viewportHeightRef.current = nextViewportHeight;
      }

      if (Date.now() < programmaticScrollUntilRef.current) return;
      if (viewportHeightRef.current <= 0) return;

      const rects = buildPageRects(pageRectInputs, pageMeasurementsRef.current, contentPaddingVertical);
      const next = computeScrollWindow(
        scrollYRef.current,
        viewportHeightRef.current,
        rects,
        LAZY_WINDOW_RADIUS,
      );

      setVisibleRange((prev) =>
        prev.min === next.visibleRange.min && prev.max === next.visibleRange.max ? prev : next.visibleRange,
      );
      setPrefetchRange((prev) =>
        prev.min === next.prefetchRange.min && prev.max === next.prefetchRange.max ? prev : next.prefetchRange,
      );
      setCurrentPage((prev) => {
        if (prev === next.currentPage) return prev;
        if (!inputFocusedRef.current) {
          setPageInput(String(next.currentPage));
        }
        return next.currentPage;
      });
    },
    [pageRectInputs, contentPaddingVertical],
  );

  useEffect(() => {
    pageMeasurementsRef.current.clear();
  }, [doc.docId, baseWidth, zoom]);

  const applyZoomAnchored = useCallback(
    (rawNextZoom: number) => {
      const prevZoom = zoomRef.current;
      const nextZoom = clampZoom(rawNextZoom, MIN_ZOOM, MAX_ZOOM);
      if (Math.abs(nextZoom - prevZoom) < 0.002) return;

      const oldRectInputs = doc.pages.map((p) => {
        const w = Math.round(baseWidth * prevZoom);
        return { page: p.page, displayHeight: Math.round(w * (p.heightPt / p.widthPt)) };
      });
      const oldRects = buildPageRects(oldRectInputs, pageMeasurementsRef.current, contentPaddingVertical);

      const newRectInputs = doc.pages.map((p) => {
        const w = Math.round(baseWidth * nextZoom);
        return { page: p.page, displayHeight: Math.round(w * (p.heightPt / p.widthPt)) };
      });
      const newRects = buildPageRects(newRectInputs, new Map(), contentPaddingVertical);

      const targetOffset = computeZoomAnchoredScrollOffset({
        oldRects,
        newRects,
        oldOffset: scrollYRef.current,
        viewportHeight: viewportHeightRef.current,
        contentPaddingBottom: contentPaddingVertical,
      });

      const nextWin = computeScrollWindow(
        targetOffset,
        viewportHeightRef.current,
        newRects,
        LAZY_WINDOW_RADIUS,
      );

      const vw = viewportWidthRef.current > 0 ? viewportWidthRef.current : availableWidth;
      const oldContentW = Math.max(vw, Math.round(baseWidth * prevZoom) + horizontalPadding * 2);
      const newContentW = Math.max(vw, Math.round(baseWidth * nextZoom) + horizontalPadding * 2);
      let targetOffsetX = 0;
      if (nextZoom > 1.0 && newContentW > vw) {
        const ratioX = (scrollXRef.current + vw / 2) / Math.max(1, oldContentW);
        targetOffsetX = Math.max(0, Math.min(newContentW - vw, ratioX * newContentW - vw / 2));
      }

      pendingZoomScrollRef.current = {
        offset: targetOffset,
        offsetX: targetOffsetX,
        currentPage: nextWin.currentPage,
        visibleRange: nextWin.visibleRange,
        prefetchRange: nextWin.prefetchRange,
      };

      zoomRef.current = nextZoom;
      scrollYRef.current = targetOffset;
      scrollXRef.current = targetOffsetX;
      programmaticScrollUntilRef.current = Date.now() + 250;
      pageMeasurementsRef.current.clear();
      markScrolling();

      setZoom(nextZoom);
      setCurrentPage(nextWin.currentPage);
      if (!inputFocusedRef.current) {
        setPageInput(String(nextWin.currentPage));
      }
      setVisibleRange(nextWin.visibleRange);
      setPrefetchRange(nextWin.prefetchRange);
    },
    [doc.pages, baseWidth, contentPaddingVertical, availableWidth, horizontalPadding, markScrolling],
  );

  useLayoutEffect(() => {
    const pending = pendingZoomScrollRef.current;
    if (!pending) return;
    (scrollContainerRef.current as ScrollViewHandle | null)?.scrollTo?.({
      y: pending.offset,
      animated: false,
    });
    (hScrollContainerRef.current as ScrollViewHandle | null)?.scrollTo?.({
      x: pending.offsetX,
      animated: false,
    });
    const timer = setTimeout(() => {
      if (pendingZoomScrollRef.current === pending) {
        pendingZoomScrollRef.current = null;
      }
    }, 80);
    return () => clearTimeout(timer);
  }, [zoom]);

  const handleContentSizeChange = useCallback(() => {
    const pending = pendingZoomScrollRef.current;
    if (!pending) return;
    (scrollContainerRef.current as ScrollViewHandle | null)?.scrollTo?.({
      y: pending.offset,
      animated: false,
    });
    (hScrollContainerRef.current as ScrollViewHandle | null)?.scrollTo?.({
      x: pending.offsetX,
      animated: false,
    });
  }, []);

  const handleToggleSmartZoom = useCallback(() => {
    const target = zoomRef.current < 1.5 ? 2.0 : 1.0;
    applyZoomAnchored(target);
  }, [applyZoomAnchored]);

  const handleZoomOut = useCallback(() => {
    const curr = zoomRef.current;
    let next: number = MIN_ZOOM;
    for (let i = ZOOM_STEPS.length - 1; i >= 0; i--) {
      if (ZOOM_STEPS[i] < curr - 0.01) {
        next = ZOOM_STEPS[i];
        break;
      }
    }
    applyZoomAnchored(next);
  }, [applyZoomAnchored]);

  const handleZoomIn = useCallback(() => {
    const curr = zoomRef.current;
    let next: number = MAX_ZOOM;
    for (let i = 0; i < ZOOM_STEPS.length; i++) {
      if (ZOOM_STEPS[i] > curr + 0.01) {
        next = ZOOM_STEPS[i];
        break;
      }
    }
    applyZoomAnchored(next);
  }, [applyZoomAnchored]);

  useEffect(() => {
    if (trackDecision.mode !== "paged" || Platform.OS !== "web") return;
    const el = gestureHostRef.current as WebGestureTargetLike | null;
    if (!el || typeof el.addEventListener !== "function" || typeof el.removeEventListener !== "function") return;
    const g = getWebGlobal();

    const scheduleRaf = (cb: () => void): number => {
      if (typeof g?.requestAnimationFrame === "function") {
        return g.requestAnimationFrame(cb);
      }
      return setTimeout(cb, 16) as unknown as number;
    };

    const cancelRaf = (id: number | null) => {
      if (id === null) return;
      if (typeof g?.cancelAnimationFrame === "function") {
        g.cancelAnimationFrame(id);
      } else {
        clearTimeout(id as unknown as ReturnType<typeof setTimeout>);
      }
    };

    const onWheel = (e: WebGestureEventLike) => {
      if (!e.ctrlKey || gestureActiveRef.current) return;
      e.preventDefault?.();
      e.stopPropagation?.();
      const dy = typeof e.deltaY === "number" && Number.isFinite(e.deltaY) ? e.deltaY : 0;
      if (dy === 0) return;
      pendingWheelDeltaRef.current += dy;
      if (wheelRafRef.current === null) {
        wheelRafRef.current = scheduleRaf(() => {
          wheelRafRef.current = null;
          const delta = pendingWheelDeltaRef.current;
          pendingWheelDeltaRef.current = 0;
          if (delta !== 0) {
            applyZoomAnchored(computeWheelZoom(zoomRef.current, delta));
          }
        });
      }
    };

    const onGestureStart = (e: WebGestureEventLike) => {
      e.preventDefault?.();
      gestureActiveRef.current = true;
      gestureBaseZoomRef.current = zoomRef.current;
    };

    const onGestureChange = (e: WebGestureEventLike) => {
      e.preventDefault?.();
      if (typeof e.scale === "number" && Number.isFinite(e.scale) && e.scale > 0) {
        webPinchTargetZoomRef.current = clampZoom(gestureBaseZoomRef.current * e.scale);
        if (webPinchRafRef.current === null) {
          webPinchRafRef.current = scheduleRaf(() => {
            webPinchRafRef.current = null;
            if (webPinchTargetZoomRef.current !== null) {
              applyZoomAnchored(webPinchTargetZoomRef.current);
            }
          });
        }
      }
    };

    const onGestureEnd = () => {
      gestureActiveRef.current = false;
      webPinchTargetZoomRef.current = null;
    };

    const onTouchStart = (e: WebGestureEventLike) => {
      const touches = e.touches;
      if (touches && touches.length === 2) {
        e.preventDefault?.();
        const t0 = touches[0];
        const t1 = touches[1];
        webPinchDistRef.current = Math.hypot(t0.clientX - t1.clientX, t0.clientY - t1.clientY);
        webPinchBaseZoomRef.current = zoomRef.current;
      } else {
        webPinchDistRef.current = null;
      }
    };

    const onTouchMove = (e: WebGestureEventLike) => {
      const touches = e.touches;
      if (!touches || touches.length !== 2) return;
      e.preventDefault?.();
      const t0 = touches[0];
      const t1 = touches[1];
      const dist = Math.hypot(t0.clientX - t1.clientX, t0.clientY - t1.clientY);
      if (webPinchDistRef.current === null || webPinchDistRef.current <= 0) {
        webPinchDistRef.current = dist;
        webPinchBaseZoomRef.current = zoomRef.current;
        return;
      }
      const next = computePinchZoom(webPinchBaseZoomRef.current, webPinchDistRef.current, dist);
      webPinchTargetZoomRef.current = next;
      if (webPinchRafRef.current === null) {
        webPinchRafRef.current = scheduleRaf(() => {
          webPinchRafRef.current = null;
          if (
            webPinchTargetZoomRef.current !== null &&
            Math.abs(webPinchTargetZoomRef.current - zoomRef.current) >= 0.02
          ) {
            applyZoomAnchored(webPinchTargetZoomRef.current);
          }
        });
      }
    };

    const onTouchEnd = (e: WebGestureEventLike) => {
      if (!e.touches || e.touches.length < 2) {
        if (webPinchTargetZoomRef.current !== null) {
          applyZoomAnchored(webPinchTargetZoomRef.current);
          webPinchTargetZoomRef.current = null;
        }
        webPinchDistRef.current = null;
      }
    };

    el.addEventListener("wheel", onWheel, { passive: false });
    el.addEventListener("gesturestart", onGestureStart, { passive: false });
    el.addEventListener("gesturechange", onGestureChange, { passive: false });
    el.addEventListener("gestureend", onGestureEnd);
    el.addEventListener("touchstart", onTouchStart, { passive: false });
    el.addEventListener("touchmove", onTouchMove, { passive: false });
    el.addEventListener("touchend", onTouchEnd);
    el.addEventListener("touchcancel", onTouchEnd);

    let dragState: { startX: number; startY: number; scrollX: number; scrollY: number } | null = null;
    const onMouseDown = (rawEvt: unknown) => {
      const e = rawEvt as {
        button?: number;
        clientX?: number;
        clientY?: number;
        target?: { closest?: (sel: string) => unknown; tagName?: string } | null;
      };
      if (e.button !== 0 || zoomRef.current <= 1.0) return;
      const tag = e.target?.tagName;
      if (tag === "INPUT" || tag === "TEXTAREA" || tag === "BUTTON") return;
      if (e.target?.closest?.(".office-reader-text-layer")) return;
      dragState = {
        startX: e.clientX ?? 0,
        startY: e.clientY ?? 0,
        scrollX: scrollXRef.current,
        scrollY: scrollYRef.current,
      };
    };
    const onMouseMove = (rawEvt: unknown) => {
      if (!dragState) return;
      const e = rawEvt as { clientX?: number; clientY?: number; preventDefault?: () => void };
      e.preventDefault?.();
      const dx = (e.clientX ?? 0) - dragState.startX;
      const dy = (e.clientY ?? 0) - dragState.startY;
      const nextX = Math.max(0, dragState.scrollX - dx);
      const nextY = Math.max(0, dragState.scrollY - dy);
      scrollXRef.current = nextX;
      scrollYRef.current = nextY;
      markScrolling();
      (hScrollContainerRef.current as ScrollViewHandle | null)?.scrollTo?.({ x: nextX, animated: false });
      (scrollContainerRef.current as ScrollViewHandle | null)?.scrollTo?.({ y: nextY, animated: false });
    };
    const onMouseUp = () => {
      dragState = null;
    };
    el.addEventListener("mousedown", onMouseDown as never);
    (g as { addEventListener?: (t: string, fn: (e: unknown) => void) => void })?.addEventListener?.("mousemove", onMouseMove);
    (g as { addEventListener?: (t: string, fn: (e: unknown) => void) => void })?.addEventListener?.("mouseup", onMouseUp);

    return () => {
      cancelRaf(wheelRafRef.current);
      wheelRafRef.current = null;
      cancelRaf(webPinchRafRef.current);
      webPinchRafRef.current = null;
      pendingWheelDeltaRef.current = 0;
      webPinchDistRef.current = null;
      webPinchTargetZoomRef.current = null;
      gestureActiveRef.current = false;
      el.removeEventListener?.("wheel", onWheel, { passive: false });
      el.removeEventListener?.("gesturestart", onGestureStart, { passive: false });
      el.removeEventListener?.("gesturechange", onGestureChange, { passive: false });
      el.removeEventListener?.("gestureend", onGestureEnd);
      el.removeEventListener?.("touchstart", onTouchStart, { passive: false });
      el.removeEventListener?.("touchmove", onTouchMove, { passive: false });
      el.removeEventListener?.("touchend", onTouchEnd);
      el.removeEventListener?.("touchcancel", onTouchEnd);
      el.removeEventListener?.("mousedown", onMouseDown as never);
      (g as { removeEventListener?: (t: string, fn: (e: unknown) => void) => void })?.removeEventListener?.("mousemove", onMouseMove);
      (g as { removeEventListener?: (t: string, fn: (e: unknown) => void) => void })?.removeEventListener?.("mouseup", onMouseUp);
    };
  }, [trackDecision.mode, applyZoomAnchored]);

  const handleNativeTouchStart = useCallback((e: GestureResponderEvent) => {
    if (Platform.OS === "web") return;
    const touches = e.nativeEvent.touches;
    if (touches && touches.length >= 2) {
      const t0 = touches[0];
      const t1 = touches[1];
      nativePinchDistRef.current = Math.hypot(t0.pageX - t1.pageX, t0.pageY - t1.pageY);
      nativePinchBaseZoomRef.current = zoomRef.current;
      nativePinchPendingZoomRef.current = null;
      setIsPinching(true);
    }
  }, []);

  const handleNativeTouchMove = useCallback(
    (e: GestureResponderEvent) => {
      if (Platform.OS === "web") return;
      const touches = e.nativeEvent.touches;
      if (!touches || touches.length < 2) return;
      const t0 = touches[0];
      const t1 = touches[1];
      const dist = Math.hypot(t0.pageX - t1.pageX, t0.pageY - t1.pageY);
      if (nativePinchDistRef.current === null || nativePinchDistRef.current <= 0) {
        nativePinchDistRef.current = dist;
        nativePinchBaseZoomRef.current = zoomRef.current;
        setIsPinching(true);
        return;
      }
      const next = computePinchZoom(nativePinchBaseZoomRef.current, nativePinchDistRef.current, dist);
      nativePinchPendingZoomRef.current = next;
      const now = Date.now();
      if (Math.abs(next - zoomRef.current) >= 0.04 && now - nativePinchLastUpdateRef.current >= 50) {
        nativePinchLastUpdateRef.current = now;
        applyZoomAnchored(next);
      }
    },
    [applyZoomAnchored],
  );

  const handleNativeTouchEnd = useCallback(
    (e: GestureResponderEvent) => {
      if (Platform.OS === "web") return;
      const touches = e.nativeEvent.touches;
      if (!touches || touches.length < 2) {
        if (nativePinchPendingZoomRef.current !== null) {
          applyZoomAnchored(nativePinchPendingZoomRef.current);
          nativePinchPendingZoomRef.current = null;
        }
        nativePinchDistRef.current = null;
        setIsPinching(false);
      }
    },
    [applyZoomAnchored],
  );

  useEffect(() => {
    setCurrentPage(1);
    setPageInput("1");
    const initVisMax = Math.min(doc.pageCount, 2);
    setVisibleRange({ min: 1, max: initVisMax });
    setPrefetchRange({ min: 1, max: Math.min(doc.pageCount, initVisMax + LAZY_WINDOW_RADIUS) });
    setThumbMap({});
    setSearchResults([]);
    setSearchTotal(null);
    setFirstPageReadyKey(null);
    imageCacheRef.current.clear();
    latestImageCacheRef.current.clear();
    textCacheRef.current.clear();
    visiblePagesRef.current.clear();
    pageMeasurementsRef.current.clear();
    scrollXRef.current = 0;
    scrollYRef.current = 0;
    consecutiveEmptyTextPagesRef.current = 0;
    setIsScannedDoc(false);
    programmaticScrollUntilRef.current = 0;
    if (scrollSettleTimerRef.current !== null) {
      clearTimeout(scrollSettleTimerRef.current);
      scrollSettleTimerRef.current = null;
    }
    if (regionSettleTimerRef.current !== null) {
      clearTimeout(regionSettleTimerRef.current);
      regionSettleTimerRef.current = null;
    }
    setIsScrollSettled(true);
    setIsRegionSettled(true);
    for (const handle of inFlightRenderHandlesRef.current.values()) {
      handle.cancel();
    }
    inFlightRenderHandlesRef.current.clear();
  }, [doc.docId, doc.pageCount]);

  useEffect(() => {
    if (trackDecision.mode !== "paged" || Platform.OS !== "web") return;
    const g = getWebGlobal();
    if (!g || typeof g.IntersectionObserver !== "function") return;

    const observer = new g.IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const pageStr = entry.target.dataset?.page;
          const pageNum = pageStr ? Number.parseInt(pageStr, 10) : NaN;
          if (!Number.isFinite(pageNum)) continue;
          if (entry.isIntersecting) {
            visiblePagesRef.current.add(pageNum);
          } else {
            visiblePagesRef.current.delete(pageNum);
          }
        }

        if (Date.now() < programmaticScrollUntilRef.current) return;
        if (viewportHeightRef.current > 0) return;

        if (visiblePagesRef.current.size > 0) {
          const sorted = Array.from(visiblePagesRef.current).sort((a, b) => a - b);
          const min = sorted[0];
          const max = sorted[sorted.length - 1];
          markScrolling();
          setVisibleRange((prev) => (prev.min === min && prev.max === max ? prev : { min, max }));
          const pMin = Math.max(1, min - LAZY_WINDOW_RADIUS);
          const pMax = Math.min(doc.pageCount, max + LAZY_WINDOW_RADIUS);
          setPrefetchRange((prev) => (prev.min === pMin && prev.max === pMax ? prev : { min: pMin, max: pMax }));
          setCurrentPage((prev) => {
            if (prev === min) return prev;
            if (!inputFocusedRef.current) {
              setPageInput(String(min));
            }
            return min;
          });
        }
      },
      {
        root: scrollContainerRef.current ?? null,
        rootMargin: "120px 0px",
        threshold: [0, 0.15, 0.5],
      },
    );

    observerRef.current = observer;
    for (const [page, node] of pageNodesRef.current.entries()) {
      if (node.dataset) node.dataset.page = String(page);
      observer.observe(node);
    }

    return () => {
      observer.disconnect();
      observerRef.current = null;
    };
  }, [trackDecision.mode, doc.docId, doc.pageCount, markScrolling]);

  const registerPageNode = useCallback((page: number, node: unknown) => {
    const prev = pageNodesRef.current.get(page);
    if (prev && prev !== node) {
      observerRef.current?.unobserve(prev);
      pageNodesRef.current.delete(page);
    }
    if (node) {
      const el = node as WebElementLike;
      if (el.dataset) el.dataset.page = String(page);
      pageNodesRef.current.set(page, el);
      observerRef.current?.observe(el);
    }
  }, []);

  const handlePageLayout = useCallback(
    (page: number, y: number, height: number) => {
      const prev = pageMeasurementsRef.current.get(page);
      if (prev && Math.abs(prev.y - y) < 0.5 && Math.abs(prev.height - height) < 0.5) return;
      pageMeasurementsRef.current.set(page, { y, height });
      if (viewportHeightRef.current > 0) {
        syncScrollWindow();
      }
    },
    [syncScrollWindow],
  );

  useEffect(() => {
    if (trackDecision.mode !== "paged" || !showThumbs) return;
    let cancelled = false;
    const handles: Array<ScheduledTaskHandle<unknown>> = [];
    const start = Math.max(1, currentPage - 4);
    const end = Math.min(doc.pageCount, currentPage + 6);
    for (let p = start; p <= end; p++) {
      if (thumbMap[p]) continue;
      const thumbHandle = renderSchedulerRef.current!.schedule(`thumb:${doc.docId}|${p}`, 1, () =>
        renderPage({ docId: doc.docId, page: p, dpi: computePreviewDpi(doc.pages[p - 1], BASE_PREVIEW_DPI), prefetch: false }),
      );
      handles.push(thumbHandle);
      void thumbHandle.promise
        .then((res) => {
          if (cancelled) return;
          setThumbMap((prev) => (prev[p] ? prev : { ...prev, [p]: res.dataUri }));
        })
        .catch(() => {});
    }
    return () => {
      cancelled = true;
      for (const h of handles) h.cancel();
    };
  }, [trackDecision.mode, showThumbs, currentPage, doc.docId, doc.pageCount, thumbMap, renderPage]);

  const goToPage = useCallback(
    (next: number) => {
      const clamped = Math.max(1, Math.min(doc.pageCount, next));
      programmaticScrollUntilRef.current = Date.now() + 600;
      setCurrentPage(clamped);
      setPageInput(String(clamped));
      setVisibleRange({ min: clamped, max: clamped });
      setPrefetchRange({
        min: Math.max(1, clamped - LAZY_WINDOW_RADIUS),
        max: Math.min(doc.pageCount, clamped + LAZY_WINDOW_RADIUS),
      });

      const rects = buildPageRects(pageRectInputs, pageMeasurementsRef.current, contentPaddingVertical);
      const targetRect = rects.find((r) => r.page === clamped);
      const targetY = targetRect ? Math.max(0, targetRect.y - contentPaddingVertical) : 0;
      scrollYRef.current = targetY;

      const node = pageNodesRef.current.get(clamped);
      if (Platform.OS === "web" && node?.scrollIntoView) {
        node.scrollIntoView({ behavior: "smooth", block: "start" });
      } else {
        (scrollContainerRef.current as ScrollViewHandle | null)?.scrollTo?.({
          y: targetY,
          animated: true,
        });
      }
    },
    [doc.pageCount, pageRectInputs, contentPaddingVertical],
  );

  useEffect(() => {
    if (trackDecision.mode !== "paged" || Platform.OS !== "web") return;
    const g = getWebGlobal();
    if (!g || typeof g.addEventListener !== "function" || typeof g.removeEventListener !== "function") return;
    const onKeyDown = (e: { key?: string; target?: { tagName?: string } | null; preventDefault?: () => void }) => {
      const tag = e.target?.tagName;
      if (tag === "INPUT" || tag === "TEXTAREA") return;
      if (e.key === "ArrowRight" || e.key === "PageDown") {
        e.preventDefault?.();
        goToPage(currentPage + 1);
      } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
        e.preventDefault?.();
        goToPage(currentPage - 1);
      }
    };
    g.addEventListener("keydown", onKeyDown);
    return () => g.removeEventListener?.("keydown", onKeyDown);
  }, [trackDecision.mode, currentPage, goToPage]);

  const handleJumpSubmit = () => {
    const parsed = Number.parseInt(pageInput.trim(), 10);
    if (Number.isFinite(parsed)) {
      goToPage(parsed);
    } else {
      setPageInput(String(currentPage));
    }
  };

  const handleToggleSearch = () => {
    if (trackDecision.mode === "vector") {
      setPreferredMode("paged");
      setShowSearch(true);
      return;
    }
    setShowSearch((v) => !v);
  };

  const handleSearch = async () => {
    const q = searchQuery.trim();
    if (!q) return;
    if (trackDecision.mode === "vector") {
      setPreferredMode("paged");
    }
    setSearching(true);
    try {
      const res = await searchPdf({ docId: doc.docId, query: q });
      setSearchResults(res.matches);
      setSearchTotal(res.totalMatches);
    } catch (err) {
      toast.error(err instanceof Error ? err.message : "搜索失败");
    } finally {
      setSearching(false);
    }
  };

  const handleCopyText = async () => {
    try {
      const res = await getPageText({ docId: doc.docId, page: currentPage });
      if (!res.text) {
        toast.show("当前页没有可提取的文本", { variant: "info" });
        return;
      }
      await copyText(res.text);
      toast.show(`已复制第 ${currentPage} 页文本`, { variant: "success" });
    } catch (err) {
      toast.error(err instanceof Error ? err.message : "复制失败");
    }
  };

  const windowMin = Math.max(1, Math.min(prefetchRange.min, visibleRange.min - LAZY_WINDOW_RADIUS));
  const windowMax = Math.min(doc.pageCount, Math.max(prefetchRange.max, visibleRange.max + LAZY_WINDOW_RADIUS));

  const handleScrollViewLayout = useCallback(
    (e: LayoutChangeEvent) => {
      const h = e.nativeEvent.layout.height;
      if (h > 0) {
        syncScrollWindow(undefined, h);
      }
    },
    [syncScrollWindow],
  );

  const handleScrollBeginDrag = useCallback(() => {
    programmaticScrollUntilRef.current = 0;
  }, []);

  const handleScroll = useCallback(
    (e: NativeSyntheticEvent<NativeScrollEvent>) => {
      markScrolling();
      const y = e.nativeEvent.contentOffset.y;
      const layoutH = e.nativeEvent.layoutMeasurement?.height;
      syncScrollWindow(y, layoutH && layoutH > 0 ? layoutH : undefined);
    },
    [markScrolling, syncScrollWindow],
  );

  const isVectorMode = trackDecision.mode === "vector";
  const modePillLabel = preferredMode === "auto" ? "自动" : isVectorMode ? "PDF" : "分页";
  const exceedsManualLimit = doc.pdfSizeBytes > MANUAL_VECTOR_PDF_MAX_BYTES;

  const toolBtnStyle = (active = false, disabled = false) => ({
    height: 28,
    minWidth: 28,
    paddingHorizontal: 7,
    borderRadius: 7,
    alignItems: "center" as const,
    justifyContent: "center" as const,
    backgroundColor: active ? theme.colors.accent : theme.colors.surface2,
    opacity: disabled ? 0.38 : 1,
  });

  const divider = (
    <View
      style={{
        width: 1,
        height: 16,
        backgroundColor: theme.colors.border,
        marginHorizontal: compact ? 1 : 2,
      }}
    />
  );

  return (
    <View style={{ flex: 1, position: "relative", backgroundColor: theme.colors.surface0 }}>
      {/* Toolbar */}
      <View
        style={{
          flexDirection: "row",
          flexWrap: "wrap",
          alignItems: "center",
          justifyContent: "space-between",
          paddingHorizontal: compact ? 8 : 12,
          paddingVertical: 7,
          gap: compact ? 6 : 8,
          backgroundColor: theme.colors.surface1,
          borderBottomWidth: 1,
          borderBottomColor: theme.colors.border,
          zIndex: 20,
        }}
      >
        {/* Left: format badge + filename */}
        <View style={{ flexDirection: "row", alignItems: "center", gap: 8, flexShrink: 1 }}>
          <View
            style={{
              height: 22,
              paddingHorizontal: 7,
              borderRadius: 6,
              justifyContent: "center",
              backgroundColor: theme.colors.surface2,
              borderWidth: 1,
              borderColor: theme.colors.border,
            }}
          >
            <Text style={{ color: theme.colors.accent, fontSize: 10, fontWeight: "700", letterSpacing: 0.4 }}>
              {doc.sourceFormat.toUpperCase()}
            </Text>
          </View>
          {!compact && (
            <Text style={{ color: theme.colors.foreground, fontSize: 13, fontWeight: "600" }} numberOfLines={1}>
              {fileName}
            </Text>
          )}
        </View>

        {/* Center: page navigation (paged mode only) */}
        {!isVectorMode && (
          <View style={{ flexDirection: "row", alignItems: "center", gap: 4 }}>
            <Pressable
              onPress={() => goToPage(currentPage - 1)}
              disabled={currentPage <= 1}
              style={toolBtnStyle(false, currentPage <= 1)}
            >
              <Icon name="ChevronLeft" size={15} color={theme.colors.foreground} />
            </Pressable>

            <View style={{ flexDirection: "row", alignItems: "center", gap: 4, paddingHorizontal: 2 }}>
              <TextInput
                value={pageInput}
                onChangeText={setPageInput}
                onFocus={() => {
                  inputFocusedRef.current = true;
                }}
                onSubmitEditing={() => {
                  inputFocusedRef.current = false;
                  handleJumpSubmit();
                }}
                onBlur={() => {
                  inputFocusedRef.current = false;
                  handleJumpSubmit();
                }}
                keyboardType="numeric"
                style={{
                  width: compact ? 38 : 42,
                  height: 28,
                  textAlign: "center",
                  fontSize: 12,
                  fontWeight: "600",
                  color: theme.colors.foreground,
                  backgroundColor: theme.colors.surface0,
                  borderWidth: 1,
                  borderColor: theme.colors.border,
                  borderRadius: 7,
                  paddingVertical: 0,
                }}
              />
              <Text style={{ color: theme.colors.foregroundMuted, fontSize: 12 }}>/ {doc.pageCount}</Text>
            </View>

            <Pressable
              onPress={() => goToPage(currentPage + 1)}
              disabled={currentPage >= doc.pageCount}
              style={toolBtnStyle(false, currentPage >= doc.pageCount)}
            >
              <Icon name="ChevronRight" size={15} color={theme.colors.foreground} />
            </Pressable>
          </View>
        )}

        {/* Right: zoom, tools & compact view-mode selector */}
        <View style={{ flexDirection: "row", alignItems: "center", gap: compact ? 4 : 5 }}>
          {!isVectorMode && (
            <>
              <Pressable
                onPress={handleZoomOut}
                disabled={zoom <= MIN_ZOOM + 0.005}
                style={toolBtnStyle(false, zoom <= MIN_ZOOM + 0.005)}
              >
                <Icon name="ZoomOut" size={14} color={theme.colors.foreground} />
              </Pressable>
              <Pressable
                onPress={() => applyZoomAnchored(1.0)}
                style={{
                  height: 28,
                  minWidth: compact ? 40 : 44,
                  paddingHorizontal: 4,
                  borderRadius: 7,
                  justifyContent: "center",
                  alignItems: "center",
                }}
              >
                <Text style={{ color: theme.colors.foreground, fontSize: 12, fontWeight: "500" }}>
                  {Math.round(zoom * 100)}%
                </Text>
              </Pressable>
              <Pressable
                onPress={handleZoomIn}
                disabled={zoom >= MAX_ZOOM - 0.005}
                style={toolBtnStyle(false, zoom >= MAX_ZOOM - 0.005)}
              >
                <Icon name="ZoomIn" size={14} color={theme.colors.foreground} />
              </Pressable>

              {divider}

              <Pressable onPress={() => setShowThumbs((v) => !v)} style={toolBtnStyle(showThumbs)}>
                <Icon
                  name="PanelLeft"
                  size={14}
                  color={showThumbs ? theme.colors.accentForeground : theme.colors.foreground}
                />
              </Pressable>
            </>
          )}

          <Pressable onPress={handleToggleSearch} style={toolBtnStyle(showSearch && !isVectorMode)}>
            <Icon
              name="Search"
              size={14}
              color={showSearch && !isVectorMode ? theme.colors.accentForeground : theme.colors.foreground}
            />
          </Pressable>

          {!isVectorMode && (
            <Pressable onPress={() => void handleCopyText()} style={toolBtnStyle()}>
              <Icon name="Copy" size={14} color={theme.colors.foreground} />
            </Pressable>
          )}

          {divider}

          <Pressable
            onPress={() => setShowModeMenu((v) => !v)}
            style={{
              height: 28,
              paddingHorizontal: 8,
              borderRadius: 7,
              flexDirection: "row",
              alignItems: "center",
              gap: 4,
              backgroundColor: showModeMenu ? theme.colors.accent : theme.colors.surface2,
              borderWidth: 1,
              borderColor: showModeMenu ? theme.colors.accent : theme.colors.border,
            }}
          >
            <Icon
              name="Layers"
              size={13}
              color={showModeMenu ? theme.colors.accentForeground : theme.colors.foregroundMuted}
            />
            <Text
              style={{
                fontSize: 11,
                fontWeight: "600",
                color: showModeMenu ? theme.colors.accentForeground : theme.colors.foreground,
              }}
            >
              {modePillLabel}
            </Text>
            <Icon
              name="ChevronDown"
              size={12}
              color={showModeMenu ? theme.colors.accentForeground : theme.colors.foregroundMuted}
            />
          </Pressable>
        </View>
      </View>

      {/* Lightweight Mode Popover Menu */}
      {showModeMenu && (
        <>
          <Pressable
            onPress={() => setShowModeMenu(false)}
            style={{
              position: "absolute",
              top: 0,
              left: 0,
              right: 0,
              bottom: 0,
              zIndex: 25,
            }}
          />
          <View
            style={{
              position: "absolute",
              top: 46,
              right: compact ? 8 : 12,
              width: 236,
              padding: 6,
              borderRadius: 10,
              backgroundColor: theme.colors.surface1,
              borderWidth: 1,
              borderColor: theme.colors.border,
              gap: 3,
              zIndex: 30,
              shadowColor: "#000000",
              shadowOpacity: 0.16,
              shadowRadius: 12,
              shadowOffset: { width: 0, height: 4 },
              elevation: 8,
            }}
          >
            {(
              [
                {
                  key: "auto" as const,
                  title: "自适应（推荐）",
                  desc: "小文件原样矢量，大文档逐页秒出",
                  disabled: false,
                },
                {
                  key: "vector" as const,
                  title: "原样矢量 PDF",
                  desc: exceedsManualLimit
                    ? "文件超过 25 MB，仅支持逐页流式"
                    : !trackDecision.canForceVector
                      ? "当前平台暂不支持原样矢量模式"
                      : Platform.OS === "ios" && doc.sourceFormat.toLowerCase() !== "pdf"
                        ? "使用 iOS 原生 QuickLook 矢量渲染"
                        : "保留原始排版与矢量缩放（≤25 MB）",
                  disabled: !trackDecision.canForceVector,
                },
                {
                  key: "paged" as const,
                  title: "逐页流式",
                  desc: "按页按需高清渲染，支持全文搜索",
                  disabled: false,
                },
              ] as const
            ).map((opt) => {
              const active = preferredMode === opt.key;
              return (
                <Pressable
                  key={opt.key}
                  disabled={opt.disabled}
                  onPress={() => {
                    if (opt.key === "vector") {
                      setVectorFailed(false);
                    }
                    setPreferredMode(opt.key);
                    setShowModeMenu(false);
                  }}
                  style={{
                    flexDirection: "row",
                    alignItems: "center",
                    justifyContent: "space-between",
                    paddingHorizontal: 9,
                    paddingVertical: 7,
                    borderRadius: 7,
                    backgroundColor: active ? theme.colors.surface2 : "transparent",
                    opacity: opt.disabled ? 0.45 : 1,
                    gap: 8,
                  }}
                >
                  <View style={{ flex: 1, gap: 1 }}>
                    <Text
                      style={{
                        fontSize: 12,
                        fontWeight: active ? "700" : "600",
                        color: active ? theme.colors.accent : theme.colors.foreground,
                      }}
                    >
                      {opt.title}
                    </Text>
                    <Text style={{ fontSize: 10, color: theme.colors.foregroundMuted }} numberOfLines={2}>
                      {opt.desc}
                    </Text>
                  </View>
                  {active && <Icon name="Check" size={14} color={theme.colors.accent} />}
                </Pressable>
              );
            })}
          </View>
        </>
      )}

      {/* Search Bar */}
      {showSearch && !isVectorMode && (
        <View
          style={{
            paddingHorizontal: 14,
            paddingVertical: 8,
            backgroundColor: theme.colors.surface1,
            borderBottomWidth: 1,
            borderBottomColor: theme.colors.border,
            gap: 8,
          }}
        >
          <View style={{ flexDirection: "row", alignItems: "center", gap: 8 }}>
            <TextInput
              value={searchQuery}
              onChangeText={(txt) => {
                setSearchQuery(txt);
                if (trackDecision.mode === "vector" && txt.trim().length > 0) {
                  setPreferredMode("paged");
                }
              }}
              onSubmitEditing={() => void handleSearch()}
              placeholder="搜索文档文本..."
              placeholderTextColor={theme.colors.foregroundMuted}
              style={{
                flex: 1,
                height: 32,
                paddingHorizontal: 10,
                borderRadius: 7,
                backgroundColor: theme.colors.surface0,
                borderWidth: 1,
                borderColor: theme.colors.border,
                color: theme.colors.foreground,
                fontSize: 13,
              }}
            />
            <Pressable
              onPress={() => void handleSearch()}
              style={{
                height: 32,
                paddingHorizontal: 12,
                borderRadius: 7,
                justifyContent: "center",
                backgroundColor: theme.colors.accent,
              }}
            >
              <Text style={{ color: theme.colors.accentForeground, fontSize: 12, fontWeight: "600" }}>
                {searching ? "搜索中..." : "搜索"}
              </Text>
            </Pressable>
          </View>
          {searchTotal !== null && (
            <View style={{ gap: 4 }}>
              <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>
                共找到 {searchTotal} 处匹配{searchTotal > 50 ? "（显示前 50 处）" : ""}
              </Text>
              <ScrollView style={{ maxHeight: 130 }} contentContainerStyle={{ gap: 4 }}>
                {searchResults.map((m, idx) => (
                  <Pressable
                    key={`${m.page}-${idx}`}
                    onPress={() => goToPage(m.page)}
                    style={{
                      padding: 6,
                      borderRadius: 5,
                      backgroundColor: theme.colors.surface2,
                      flexDirection: "row",
                      gap: 8,
                    }}
                  >
                    <Text style={{ color: theme.colors.accent, fontSize: 11, fontWeight: "700" }}>P.{m.page}</Text>
                    <Text style={{ color: theme.colors.foreground, fontSize: 11, flex: 1 }} numberOfLines={1}>
                      {m.snippet}
                    </Text>
                  </Pressable>
                ))}
              </ScrollView>
            </View>
          )}
        </View>
      )}

      {/* Body: Track A (Vector DocumentFrame) vs Track B (Paged WebP/JPEG Stream) */}
      {isVectorMode ? (
        <View style={{ flex: 1 }}>
          {vectorLoading || !vectorUrl ? (
            <Loading />
          ) : (
            <DocumentFrameErrorBoundary
              onError={() => {
                setVectorFailed(true);
                toast.show("当前容器不支持直接渲染原样 PDF，已自动切换为逐页高清流式模式", { variant: "info" });
              }}
            >
              <DocumentFrame url={vectorUrl} testID="office-reader-vector-frame" />
            </DocumentFrameErrorBoundary>
          )}
        </View>
      ) : (
        <View ref={gestureHostRef as never} style={{ flex: 1, flexDirection: "row" }}>
          {showThumbs && (
            <View
              style={{
                width: compact ? 110 : 156,
                backgroundColor: theme.colors.surface1,
                borderRightWidth: 1,
                borderRightColor: theme.colors.border,
              }}
            >
              <ScrollView contentContainerStyle={{ padding: 8, gap: 8 }}>
                {doc.pages.map((p) => {
                  const active = p.page === currentPage;
                  const uri = thumbMap[p.page];
                  return (
                    <Pressable
                      key={p.page}
                      onPress={() => goToPage(p.page)}
                      style={{
                        padding: 4,
                        borderRadius: 6,
                        borderWidth: active ? 2 : 1,
                        borderColor: active ? theme.colors.accent : theme.colors.border,
                        backgroundColor: theme.colors.surface0,
                        alignItems: "center",
                        gap: 4,
                      }}
                    >
                      {uri ? (
                        <Image
                          source={{ uri }}
                          style={{
                            width: compact ? 84 : 124,
                            height: Math.round((compact ? 84 : 124) * (p.heightPt / p.widthPt)),
                            backgroundColor: "#ffffff",
                          }}
                          resizeMode="contain"
                        />
                      ) : (
                        <View
                          style={{
                            width: compact ? 84 : 124,
                            height: 100,
                            justifyContent: "center",
                            alignItems: "center",
                            backgroundColor: theme.colors.surface2,
                          }}
                        >
                          <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>{p.page}</Text>
                        </View>
                      )}
                      <Text style={{ color: active ? theme.colors.accent : theme.colors.foregroundMuted, fontSize: 11 }}>
                        第 {p.page} 页
                      </Text>
                    </Pressable>
                  );
                })}
              </ScrollView>
            </View>
          )}

          <ScrollView
            ref={scrollContainerRef as never}
            style={{ flex: 1 }}
            scrollEnabled={!isPinching}
            scrollEventThrottle={16}
            onLayout={handleScrollViewLayout}
            onContentSizeChange={handleContentSizeChange}
            onScrollBeginDrag={handleScrollBeginDrag}
            onScroll={handleScroll}
            onScrollEndDrag={handleScroll}
            onMomentumScrollEnd={handleScroll}
            onTouchStart={handleNativeTouchStart}
            onTouchMove={handleNativeTouchMove}
            onTouchEnd={handleNativeTouchEnd}
            onTouchCancel={handleNativeTouchEnd}
            contentContainerStyle={{
              paddingVertical: contentPaddingVertical,
              paddingHorizontal: horizontalPadding,
              alignItems: "center",
            }}
          >
            <ScrollView
              ref={hScrollContainerRef as never}
              horizontal
              scrollEnabled={!isPinching && zoom > 1.0}
              showsHorizontalScrollIndicator={zoom > 1.0}
              scrollEventThrottle={16}
              onLayout={(e) => {
                const w = e.nativeEvent.layout.width;
                if (w > 0) viewportWidthRef.current = w;
              }}
              onScroll={(e) => {
                scrollXRef.current = Math.max(0, e.nativeEvent.contentOffset.x);
                markScrolling();
              }}
              onScrollEndDrag={(e) => {
                scrollXRef.current = Math.max(0, e.nativeEvent.contentOffset.x);
                markScrolling();
              }}
              onMomentumScrollEnd={(e) => {
                scrollXRef.current = Math.max(0, e.nativeEvent.contentOffset.x);
                markScrolling();
              }}
              contentContainerStyle={{ alignItems: "center" }}
            >
              <View style={{ alignItems: "center" }}>
                {pageLayouts.map(({ dim, displayWidth, displayHeight, pageDpi, pagePreviewDpi, isDpiCapped, pageLeftX, estimatedTopY }) => {
                  const isNearViewport = dim.page >= windowMin && dim.page <= windowMax;
                  const isVisible = dim.page >= visibleRange.min && dim.page <= visibleRange.max;
                  return (
                    <PageSlot
                      key={dim.page}
                      docId={doc.docId}
                      pageCount={doc.pageCount}
                      dim={dim}
                      dpi={pageDpi}
                      previewDpi={pagePreviewDpi}
                      isDpiCapped={isDpiCapped}
                      zoom={zoom}
                      displayWidth={displayWidth}
                      displayHeight={displayHeight}
                      pageLeftX={pageLeftX}
                      estimatedTopY={estimatedTopY}
                      isNearViewport={isNearViewport}
                      isVisible={isVisible}
                      isCurrentPage={dim.page === currentPage}
                      isScrollSettled={isScrollSettled}
                      isRegionSettled={isRegionSettled}
                      isScannedDoc={isScannedDoc}
                      theme={theme}
                      imageCacheRef={imageCacheRef}
                      latestImageCacheRef={latestImageCacheRef}
                      textCacheRef={textCacheRef}
                      scrollXRef={scrollXRef}
                      scrollYRef={scrollYRef}
                      viewportWidthRef={viewportWidthRef}
                      viewportHeightRef={viewportHeightRef}
                      pageMeasurementsRef={pageMeasurementsRef}
                      requestPageImage={requestPageImage}
                      requestPageRegion={requestPageRegion}
                      cancelQueuedPageImage={cancelQueuedPageImage}
                      onSettledCurrentPage={handleSettledCurrentPage}
                      getPageTextLayer={getPageTextLayer}
                      onTextLayerEmptyResult={handleTextLayerEmptyResult}
                      onToggleSmartZoom={handleToggleSmartZoom}
                      registerNode={registerPageNode}
                      onPageLayout={handlePageLayout}
                    />
                  );
                })}
              </View>
            </ScrollView>
          </ScrollView>
        </View>
      )}
    </View>
  );
}
