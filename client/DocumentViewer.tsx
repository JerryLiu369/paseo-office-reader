import type { PluginHostProps } from "@getpaseo/plugin/client";
import { useRpc } from "@getpaseo/plugin/client";
import { Icon, ScrollView, TextInput, copyText, useToast } from "@getpaseo/plugin/client/ui";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { ActivityIndicator, Image, Platform, Pressable, Text, View, useWindowDimensions } from "react-native";
import type { OpenDocumentResult } from "../shared/contracts";
import { getPageTextRpc, renderPageRpc, searchPdfRpc } from "../shared/contracts";

type PdfDoc = Extract<OpenDocumentResult, { mode: "pdf" }>;
type Theme = PluginHostProps["theme"];

interface CachedClientPage {
  dataUri: string;
  widthPt: number;
  heightPt: number;
  cacheHit: boolean;
  renderMs: number;
}

const ZOOM_LEVELS = [0.75, 1.0, 1.25, 1.5, 2.0] as const;
const MAX_CLIENT_CACHE = 24;

function dpiForZoom(zoom: number): number {
  if (zoom <= 0.75) return 110;
  if (zoom <= 1.0) return 144;
  if (zoom <= 1.25) return 175;
  if (zoom <= 1.5) return 200;
  return 240;
}

export function DocumentViewer({
  doc,
  fileName,
  theme,
  compact,
}: {
  doc: PdfDoc;
  fileName: string;
  theme: Theme;
  compact: boolean;
}) {
  const renderPage = useRpc(renderPageRpc);
  const searchPdf = useRpc(searchPdfRpc);
  const getPageText = useRpc(getPageTextRpc);
  const toast = useToast();
  const { width: windowWidth } = useWindowDimensions();

  const [currentPage, setCurrentPage] = useState(1);
  const [pageInput, setPageInput] = useState("1");
  const [zoomIdx, setZoomIdx] = useState(1);
  const [showThumbs, setShowThumbs] = useState(false);
  const [showSearch, setShowSearch] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  const [searching, setSearching] = useState(false);
  const [searchResults, setSearchResults] = useState<Array<{ page: number; snippet: string }>>([]);
  const [searchTotal, setSearchTotal] = useState<number | null>(null);

  const [pageData, setPageData] = useState<CachedClientPage | null>(null);
  const [loadingPage, setLoadingPage] = useState(true);
  const [pageError, setPageError] = useState<string | null>(null);
  const [thumbMap, setThumbMap] = useState<Record<number, string>>({});

  const clientCacheRef = useRef<Map<string, CachedClientPage>>(new Map());
  const zoom = ZOOM_LEVELS[zoomIdx];
  const dpi = dpiForZoom(zoom);

  useEffect(() => {
    setCurrentPage(1);
    setPageInput("1");
    setPageData(null);
    setThumbMap({});
    setSearchResults([]);
    setSearchTotal(null);
    clientCacheRef.current.clear();
  }, [doc.docId]);

  const putClientCache = useCallback((key: string, val: CachedClientPage) => {
    const cache = clientCacheRef.current;
    if (cache.has(key)) cache.delete(key);
    else if (cache.size >= MAX_CLIENT_CACHE) {
      const oldest = cache.keys().next().value;
      if (oldest !== undefined) cache.delete(oldest);
    }
    cache.set(key, val);
  }, []);

  useEffect(() => {
    let cancelled = false;
    const key = `${doc.docId}|${currentPage}|${dpi}`;
    const cached = clientCacheRef.current.get(key);

    if (cached) {
      setPageData(cached);
      setLoadingPage(false);
      setPageError(null);
      if (currentPage + 1 <= doc.pageCount) {
        const nextKey = `${doc.docId}|${currentPage + 1}|${dpi}`;
        if (!clientCacheRef.current.has(nextKey)) {
          void renderPage({ docId: doc.docId, page: currentPage + 1, dpi, prefetch: true })
            .then((res) => putClientCache(nextKey, res))
            .catch(() => {});
        }
      }
      return;
    }

    setLoadingPage(true);
    setPageError(null);
    void renderPage({ docId: doc.docId, page: currentPage, dpi, prefetch: true })
      .then((res) => {
        if (cancelled) return;
        putClientCache(key, res);
        setPageData(res);
        setLoadingPage(false);
        if (currentPage + 1 <= doc.pageCount) {
          const nextKey = `${doc.docId}|${currentPage + 1}|${dpi}`;
          if (!clientCacheRef.current.has(nextKey)) {
            void renderPage({ docId: doc.docId, page: currentPage + 1, dpi, prefetch: false })
              .then((nextRes) => putClientCache(nextKey, nextRes))
              .catch(() => {});
          }
        }
      })
      .catch((err) => {
        if (cancelled) return;
        setPageError(err instanceof Error ? err.message : String(err));
        setLoadingPage(false);
      });

    return () => {
      cancelled = true;
    };
  }, [doc.docId, doc.pageCount, currentPage, dpi, renderPage, putClientCache]);

  // Lazy load visible thumbnails around currentPage when thumbnail panel is open
  useEffect(() => {
    if (!showThumbs) return;
    let cancelled = false;
    const start = Math.max(1, currentPage - 4);
    const end = Math.min(doc.pageCount, currentPage + 6);
    for (let p = start; p <= end; p++) {
      if (thumbMap[p]) continue;
      void renderPage({ docId: doc.docId, page: p, dpi: 54, prefetch: false })
        .then((res) => {
          if (cancelled) return;
          setThumbMap((prev) => (prev[p] ? prev : { ...prev, [p]: res.dataUri }));
        })
        .catch(() => {});
    }
    return () => {
      cancelled = true;
    };
  }, [showThumbs, currentPage, doc.docId, doc.pageCount, thumbMap, renderPage]);

  const goToPage = useCallback(
    (next: number) => {
      const clamped = Math.max(1, Math.min(doc.pageCount, next));
      setCurrentPage(clamped);
      setPageInput(String(clamped));
    },
    [doc.pageCount],
  );

  // Web keyboard navigation
  useEffect(() => {
    if (Platform.OS !== "web") return;
    const g = globalThis as unknown as {
      addEventListener?: (t: string, fn: (e: { key?: string; target?: { tagName?: string } | null; preventDefault?: () => void }) => void) => void;
      removeEventListener?: (t: string, fn: (e: { key?: string; target?: { tagName?: string } | null; preventDefault?: () => void }) => void) => void;
    };
    if (typeof g.addEventListener !== "function" || typeof g.removeEventListener !== "function") return;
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
  }, [currentPage, goToPage]);

  const handleJumpSubmit = () => {
    const parsed = Number.parseInt(pageInput.trim(), 10);
    if (Number.isFinite(parsed)) {
      goToPage(parsed);
    } else {
      setPageInput(String(currentPage));
    }
  };

  const handleSearch = async () => {
    const q = searchQuery.trim();
    if (!q) return;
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

  const currentDim = doc.pages[currentPage - 1] ?? { page: currentPage, widthPt: 595.28, heightPt: 841.89 };
  const availableWidth = Math.max(280, windowWidth - (showThumbs && !compact ? 220 : 48));
  const baseWidth = Math.min(availableWidth, 860);
  const displayWidth = Math.round(baseWidth * zoom);
  const displayHeight = Math.round(displayWidth * (currentDim.heightPt / currentDim.widthPt));

  const engineLabel = useMemo(() => {
    if (doc.sourceFormat === "pdf") return "Poppler";
    return doc.cacheHit ? "LibreOffice · 磁盘缓存命中" : `LibreOffice · ${(doc.convertMs / 1000).toFixed(1)}s`;
  }, [doc.sourceFormat, doc.cacheHit, doc.convertMs]);

  return (
    <View style={{ flex: 1, backgroundColor: theme.colors.surface0 }}>
      {/* Toolbar */}
      <View
        style={{
          flexDirection: "row",
          flexWrap: "wrap",
          alignItems: "center",
          justifyContent: "space-between",
          paddingHorizontal: compact ? 10 : 14,
          paddingVertical: 8,
          gap: 8,
          backgroundColor: theme.colors.surface1,
          borderBottomWidth: 1,
          borderBottomColor: theme.colors.border,
        }}
      >
        {/* Left: format + engine badge */}
        <View style={{ flexDirection: "row", alignItems: "center", gap: 8, flexShrink: 1 }}>
          <View
            style={{
              paddingHorizontal: 7,
              paddingVertical: 2,
              borderRadius: 5,
              backgroundColor: theme.colors.accent,
            }}
          >
            <Text style={{ color: theme.colors.accentForeground, fontSize: 11, fontWeight: "700" }}>
              {doc.sourceFormat.toUpperCase()}
            </Text>
          </View>
          {!compact && (
            <Text style={{ color: theme.colors.foreground, fontSize: 13, fontWeight: "600" }} numberOfLines={1}>
              {fileName}
            </Text>
          )}
          <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>{engineLabel}</Text>
        </View>

        {/* Center: page navigation */}
        <View style={{ flexDirection: "row", alignItems: "center", gap: 6 }}>
          <Pressable
            onPress={() => goToPage(currentPage - 1)}
            disabled={currentPage <= 1}
            style={{
              paddingHorizontal: 8,
              paddingVertical: 4,
              borderRadius: 6,
              backgroundColor: theme.colors.surface2,
              opacity: currentPage <= 1 ? 0.4 : 1,
            }}
          >
            <Icon name="ChevronLeft" size={16} color={theme.colors.foreground} />
          </Pressable>

          <View style={{ flexDirection: "row", alignItems: "center", gap: 4 }}>
            <TextInput
              value={pageInput}
              onChangeText={setPageInput}
              onSubmitEditing={handleJumpSubmit}
              onBlur={handleJumpSubmit}
              keyboardType="numeric"
              style={{
                width: 44,
                height: 26,
                textAlign: "center",
                fontSize: 12,
                color: theme.colors.foreground,
                backgroundColor: theme.colors.surface0,
                borderWidth: 1,
                borderColor: theme.colors.border,
                borderRadius: 5,
                paddingVertical: 0,
              }}
            />
            <Text style={{ color: theme.colors.foregroundMuted, fontSize: 12 }}>/ {doc.pageCount}</Text>
          </View>

          <Pressable
            onPress={() => goToPage(currentPage + 1)}
            disabled={currentPage >= doc.pageCount}
            style={{
              paddingHorizontal: 8,
              paddingVertical: 4,
              borderRadius: 6,
              backgroundColor: theme.colors.surface2,
              opacity: currentPage >= doc.pageCount ? 0.4 : 1,
            }}
          >
            <Icon name="ChevronRight" size={16} color={theme.colors.foreground} />
          </Pressable>
        </View>

        {/* Right: zoom & tools */}
        <View style={{ flexDirection: "row", alignItems: "center", gap: 6 }}>
          <Pressable
            onPress={() => setZoomIdx((i) => Math.max(0, i - 1))}
            disabled={zoomIdx <= 0}
            style={{
              paddingHorizontal: 7,
              paddingVertical: 4,
              borderRadius: 6,
              backgroundColor: theme.colors.surface2,
              opacity: zoomIdx <= 0 ? 0.4 : 1,
            }}
          >
            <Icon name="ZoomOut" size={15} color={theme.colors.foreground} />
          </Pressable>
          <Text style={{ color: theme.colors.foreground, fontSize: 12, minWidth: 38, textAlign: "center" }}>
            {Math.round(zoom * 100)}%
          </Text>
          <Pressable
            onPress={() => setZoomIdx((i) => Math.min(ZOOM_LEVELS.length - 1, i + 1))}
            disabled={zoomIdx >= ZOOM_LEVELS.length - 1}
            style={{
              paddingHorizontal: 7,
              paddingVertical: 4,
              borderRadius: 6,
              backgroundColor: theme.colors.surface2,
              opacity: zoomIdx >= ZOOM_LEVELS.length - 1 ? 0.4 : 1,
            }}
          >
            <Icon name="ZoomIn" size={15} color={theme.colors.foreground} />
          </Pressable>

          <Pressable
            onPress={() => setShowThumbs((v) => !v)}
            style={{
              paddingHorizontal: 8,
              paddingVertical: 4,
              borderRadius: 6,
              backgroundColor: showThumbs ? theme.colors.accent : theme.colors.surface2,
            }}
          >
            <Icon name="PanelLeft" size={15} color={showThumbs ? theme.colors.accentForeground : theme.colors.foreground} />
          </Pressable>

          <Pressable
            onPress={() => setShowSearch((v) => !v)}
            style={{
              paddingHorizontal: 8,
              paddingVertical: 4,
              borderRadius: 6,
              backgroundColor: showSearch ? theme.colors.accent : theme.colors.surface2,
            }}
          >
            <Icon name="Search" size={15} color={showSearch ? theme.colors.accentForeground : theme.colors.foreground} />
          </Pressable>

          <Pressable
            onPress={() => void handleCopyText()}
            style={{
              paddingHorizontal: 8,
              paddingVertical: 4,
              borderRadius: 6,
              backgroundColor: theme.colors.surface2,
            }}
          >
            <Icon name="Copy" size={15} color={theme.colors.foreground} />
          </Pressable>
        </View>
      </View>

      {/* Search Bar */}
      {showSearch && (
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
              onChangeText={setSearchQuery}
              onSubmitEditing={() => void handleSearch()}
              placeholder="搜索文档文本..."
              placeholderTextColor={theme.colors.foregroundMuted}
              style={{
                flex: 1,
                height: 32,
                paddingHorizontal: 10,
                borderRadius: 6,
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
                paddingHorizontal: 12,
                paddingVertical: 6,
                borderRadius: 6,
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

      {/* Body: Optional Thumbnails + Main Page */}
      <View style={{ flex: 1, flexDirection: "row" }}>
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

        <ScrollView style={{ flex: 1 }} contentContainerStyle={{ padding: compact ? 10 : 20, alignItems: "center" }}>
          <ScrollView horizontal={zoom > 1.0} contentContainerStyle={{ alignItems: "center" }}>
            <View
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
              }}
            >
              {pageData ? (
                <Image
                  source={{ uri: pageData.dataUri }}
                  style={{ width: displayWidth, height: displayHeight }}
                  resizeMode="contain"
                />
              ) : loadingPage ? (
                <View style={{ gap: 8, alignItems: "center" }}>
                  <ActivityIndicator size="small" color={theme.colors.accent} />
                  <Text style={{ color: "#666666", fontSize: 12 }}>正在渲染第 {currentPage} 页...</Text>
                </View>
              ) : (
                <Text style={{ color: theme.colors.statusDanger, fontSize: 13, padding: 16 }}>
                  {pageError || "页面渲染失败"}
                </Text>
              )}
            </View>
          </ScrollView>
          {pageData && (
            <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11, marginTop: 8 }}>
              第 {currentPage} / {doc.pageCount} 页 · {dpi} DPI ·{" "}
              {pageData.cacheHit ? "内存缓存命中" : `渲染 ${pageData.renderMs}ms`}
            </Text>
          )}
        </ScrollView>
      </View>
    </View>
  );
}
