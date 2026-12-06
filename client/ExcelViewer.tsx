import type { PluginHostProps } from "@getpaseo/plugin/client";
import { useRpc } from "@getpaseo/plugin/client";
import { Icon, ScrollView, useToast } from "@getpaseo/plugin/client/ui";
import { useEffect, useMemo, useState } from "react";
import { ActivityIndicator, Pressable, Text, View } from "react-native";
import type { CellMerge, CellStyle, OpenDocumentResult, SheetWindow } from "../shared/contracts";
import { getSheetRpc } from "../shared/contracts";

type ExcelDoc = Extract<OpenDocumentResult, { mode: "excel" }>;
type Theme = PluginHostProps["theme"];

const PAGE_SIZE = 200;

function colIndexToLetter(index: number): string {
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function parseColorToRgb(color: string | undefined): [number, number, number] | null {
  if (!color) return null;
  const trimmed = color.trim();
  if (trimmed.startsWith("#")) {
    const hex = trimmed.slice(1);
    if (hex.length === 3) {
      return [
        Number.parseInt(hex[0] + hex[0], 16),
        Number.parseInt(hex[1] + hex[1], 16),
        Number.parseInt(hex[2] + hex[2], 16),
      ];
    }
    if (hex.length === 6 || hex.length === 8) {
      const offset = hex.length === 8 ? 2 : 0;
      const r = Number.parseInt(hex.slice(offset, offset + 2), 16);
      const g = Number.parseInt(hex.slice(offset + 2, offset + 4), 16);
      const b = Number.parseInt(hex.slice(offset + 4, offset + 6), 16);
      if (Number.isFinite(r) && Number.isFinite(g) && Number.isFinite(b)) return [r, g, b];
    }
  }
  const rgbMatch = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(trimmed);
  if (rgbMatch) {
    return [Number(rgbMatch[1]), Number(rgbMatch[2]), Number(rgbMatch[3])];
  }
  return null;
}

function relativeLuminance([r, g, b]: [number, number, number]): number {
  const lin = (c: number) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
}

function contrastRatio(l1: number, l2: number): number {
  const hi = Math.max(l1, l2);
  const lo = Math.min(l1, l2);
  return (hi + 0.05) / (lo + 0.05);
}

function resolveReadableForeground(
  bgColor: string,
  desiredFg: string | undefined,
  themeFg: string,
): string {
  const bgRgb = parseColorToRgb(bgColor);
  if (!bgRgb) return desiredFg ?? themeFg;
  const bgLum = relativeLuminance(bgRgb);

  const candidate = desiredFg ?? themeFg;
  const candRgb = parseColorToRgb(candidate);
  if (candRgb && contrastRatio(bgLum, relativeLuminance(candRgb)) >= 4.5) {
    return candidate;
  }

  const themeRgb = parseColorToRgb(themeFg);
  if (themeRgb && contrastRatio(bgLum, relativeLuminance(themeRgb)) >= 4.5) {
    return themeFg;
  }

  return bgLum > 0.179 ? "#111827" : "#F9FAFB";
}

function isNumericDisplay(val: string): boolean {
  const t = val.trim();
  if (!t) return false;
  return /^(?:[-+]?[$¥€£]?\s*\d[\d,]*(?:\.\d+)?%?|\d{4}-\d{2}(?:-\d{2})?(?:\s+\d{2}:\d{2}(?::\d{2})?)?|\d{2}:\d{2}(?::\d{2})?)$/.test(
    t,
  );
}

export function ExcelViewer({
  doc,
  fileName,
  theme,
  compact,
}: {
  doc: ExcelDoc;
  fileName: string;
  theme: Theme;
  compact: boolean;
}) {
  const getSheet = useRpc(getSheetRpc);
  const toast = useToast();
  const [activeSheet, setActiveSheet] = useState(doc.activeSheetIndex);
  const [rowOffset, setRowOffset] = useState(doc.sheetData.rowOffset);
  const [windowData, setWindowData] = useState<SheetWindow>(doc.sheetData);
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    setActiveSheet(doc.activeSheetIndex);
    setRowOffset(doc.sheetData.rowOffset);
    setWindowData(doc.sheetData);
  }, [doc.docId, doc.activeSheetIndex, doc.sheetData]);

  const loadWindow = async (sheetIndex: number, offset: number) => {
    setLoading(true);
    try {
      const next = await getSheet({
        docId: doc.docId,
        sheetIndex,
        rowOffset: offset,
        rowLimit: PAGE_SIZE,
      });
      setActiveSheet(sheetIndex);
      setRowOffset(offset);
      setWindowData(next);
    } catch (err) {
      toast.error(err instanceof Error ? err.message : "加载工作表失败");
    } finally {
      setLoading(false);
    }
  };

  const totalCols = Math.max(1, windowData.totalCols);
  const colWidths = Array.from({ length: totalCols }, (_, c) => windowData.colWidths[c] ?? 112);

  const mergeLookup = useMemo(() => {
    const map = new Map<string, CellMerge>();
    for (const mg of windowData.merges) {
      for (let r = mg.sRow; r <= mg.eRow; r++) {
        if (r < rowOffset || r >= rowOffset + windowData.rows.length) continue;
        for (let c = mg.sCol; c <= mg.eCol; c++) {
          map.set(`${r}:${c}`, mg);
        }
      }
    }
    return map;
  }, [windowData.merges, rowOffset, windowData.rows.length]);

  const getCellStyle = (absRow: number, col: number): CellStyle | undefined => {
    const localRow = absRow - rowOffset;
    if (localRow < 0 || !windowData.styleRows || !windowData.styles) return undefined;
    const sIdx = windowData.styleRows[localRow]?.[col];
    if (sIdx === null || sIdx === undefined) return undefined;
    return windowData.styles[sIdx];
  };

  return (
    <View style={{ flex: 1, backgroundColor: theme.colors.surface0 }}>
      {/* Top Bar */}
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
        <View style={{ flexDirection: "row", alignItems: "center", gap: 8 }}>
          <View
            style={{
              paddingHorizontal: 7,
              paddingVertical: 2,
              borderRadius: 5,
              backgroundColor: theme.colors.statusSuccess,
            }}
          >
            <Text style={{ color: "#ffffff", fontSize: 11, fontWeight: "700" }}>
              {doc.sourceFormat.toUpperCase()}
            </Text>
          </View>
          {!compact && (
            <Text style={{ color: theme.colors.foreground, fontSize: 13, fontWeight: "600" }} numberOfLines={1}>
              {fileName}
            </Text>
          )}
          <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>
            {windowData.totalRows} 行 × {windowData.totalCols} 列
          </Text>
        </View>

        {windowData.totalRows > PAGE_SIZE && (
          <View style={{ flexDirection: "row", alignItems: "center", gap: 6 }}>
            <Pressable
              onPress={() => void loadWindow(activeSheet, Math.max(0, rowOffset - PAGE_SIZE))}
              disabled={rowOffset <= 0 || loading}
              style={{
                paddingHorizontal: 8,
                paddingVertical: 4,
                borderRadius: 6,
                backgroundColor: theme.colors.surface2,
                opacity: rowOffset <= 0 ? 0.4 : 1,
              }}
            >
              <Icon name="ChevronLeft" size={14} color={theme.colors.foreground} />
            </Pressable>
            <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>
              {rowOffset + 1}-{Math.min(windowData.totalRows, rowOffset + windowData.rows.length)} / {windowData.totalRows}
            </Text>
            <Pressable
              onPress={() => void loadWindow(activeSheet, rowOffset + PAGE_SIZE)}
              disabled={rowOffset + PAGE_SIZE >= windowData.totalRows || loading}
              style={{
                paddingHorizontal: 8,
                paddingVertical: 4,
                borderRadius: 6,
                backgroundColor: theme.colors.surface2,
                opacity: rowOffset + PAGE_SIZE >= windowData.totalRows ? 0.4 : 1,
              }}
            >
              <Icon name="ChevronRight" size={14} color={theme.colors.foreground} />
            </Pressable>
          </View>
        )}
      </View>

      {/* Sheet Tabs */}
      <View
        style={{
          backgroundColor: theme.colors.surface1,
          borderBottomWidth: 1,
          borderBottomColor: theme.colors.border,
          paddingHorizontal: 10,
          paddingVertical: 6,
        }}
      >
        <ScrollView horizontal showsHorizontalScrollIndicator={false} contentContainerStyle={{ gap: 6 }}>
          {doc.sheets.map((s) => {
            const isActive = s.index === activeSheet;
            return (
              <Pressable
                key={s.index}
                onPress={() => void loadWindow(s.index, 0)}
                style={{
                  paddingHorizontal: 10,
                  paddingVertical: 5,
                  borderRadius: 6,
                  backgroundColor: isActive ? theme.colors.accent : theme.colors.surface2,
                }}
              >
                <Text
                  style={{
                    color: isActive ? theme.colors.accentForeground : theme.colors.foreground,
                    fontSize: 12,
                    fontWeight: isActive ? "600" : "400",
                  }}
                >
                  {s.name}
                </Text>
              </Pressable>
            );
          })}
          {loading && <ActivityIndicator size="small" color={theme.colors.accent} style={{ marginLeft: 8 }} />}
        </ScrollView>
      </View>

      {/* Spreadsheet Grid */}
      <ScrollView horizontal style={{ flex: 1 }}>
        <View style={{ flex: 1 }}>
          {/* Sticky Column Header Row */}
          <View
            style={{
              flexDirection: "row",
              backgroundColor: theme.colors.surface2,
              borderBottomWidth: 1,
              borderBottomColor: theme.colors.border,
            }}
          >
            <View
              style={{
                width: 48,
                paddingVertical: 6,
                alignItems: "center",
                borderRightWidth: 1,
                borderRightColor: theme.colors.border,
              }}
            >
              <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11, fontWeight: "600" }}>#</Text>
            </View>
            {colWidths.map((w, c) => (
              <View
                key={c}
                style={{
                  width: w,
                  paddingHorizontal: 8,
                  paddingVertical: 6,
                  borderRightWidth: 1,
                  borderRightColor: theme.colors.border,
                }}
              >
                <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11, fontWeight: "600" }}>
                  {colIndexToLetter(c)}
                </Text>
              </View>
            ))}
          </View>

          <ScrollView style={{ flex: 1 }}>
            {windowData.rows.length === 0 ? (
              <View style={{ padding: 24 }}>
                <Text style={{ color: theme.colors.foregroundMuted, fontSize: 13 }}>当前工作表为空</Text>
              </View>
            ) : (
              windowData.rows.map((row, rIdx) => {
                const absRow = rowOffset + rIdx;
                const isFirstHeader = absRow === 0;
                const defaultRowBg = isFirstHeader
                  ? theme.colors.surface2
                  : rIdx % 2 === 0
                    ? theme.colors.surface0
                    : theme.colors.surface1;

                const cells: React.ReactNode[] = [];
                for (let c = 0; c < colWidths.length; c++) {
                  const merge = mergeLookup.get(`${absRow}:${c}`);
                  if (merge && c > merge.sCol) {
                    continue;
                  }

                  const colSpan = merge ? Math.min(colWidths.length - c, merge.eCol - merge.sCol + 1) : 1;
                  let cellWidth = 0;
                  for (let k = 0; k < colSpan; k++) {
                    cellWidth += colWidths[c + k] ?? 112;
                  }

                  const isVerticalContinuation = Boolean(merge && absRow > merge.sRow);
                  const masterStyle = merge ? getCellStyle(merge.sRow, merge.sCol) : undefined;
                  const cellStyle = isVerticalContinuation ? masterStyle : getCellStyle(absRow, c);
                  const cellBg = cellStyle?.bg ?? defaultRowBg;
                  const hideBottomBorder = Boolean(merge && absRow < merge.eRow);

                  if (isVerticalContinuation) {
                    cells.push(
                      <View
                        key={c}
                        style={{
                          width: cellWidth,
                          paddingHorizontal: 8,
                          paddingVertical: 6,
                          backgroundColor: cellBg,
                          borderRightWidth: 1,
                          borderRightColor: theme.colors.border,
                          borderBottomWidth: 1,
                          borderBottomColor: hideBottomBorder ? cellBg : theme.colors.border,
                        }}
                      />,
                    );
                    continue;
                  }

                  const val = row[c] ?? "";
                  const align = cellStyle?.align ?? (isNumericDisplay(val) ? "right" : "left");
                  const isBold = cellStyle?.b ?? isFirstHeader;
                  const isItalic = cellStyle?.i ?? false;
                  const textColor = resolveReadableForeground(cellBg, cellStyle?.fg, theme.colors.foreground);

                  cells.push(
                    <View
                      key={c}
                      style={{
                        width: cellWidth,
                        paddingHorizontal: 8,
                        paddingVertical: 6,
                        backgroundColor: cellBg,
                        borderRightWidth: 1,
                        borderRightColor: theme.colors.border,
                        borderBottomWidth: 1,
                        borderBottomColor: hideBottomBorder ? cellBg : theme.colors.border,
                        justifyContent: "center",
                      }}
                    >
                      <Text
                        selectable
                        style={{
                          width: "100%",
                          color: textColor,
                          fontSize: 12,
                          fontWeight: isBold ? "700" : "400",
                          fontStyle: isItalic ? "italic" : "normal",
                          textAlign: align,
                        }}
                      >
                        {val}
                      </Text>
                    </View>
                  );
                }

                return (
                  <View
                    key={absRow}
                    style={{
                      flexDirection: "row",
                      backgroundColor: defaultRowBg,
                    }}
                  >
                    <View
                      style={{
                        width: 48,
                        paddingVertical: 6,
                        alignItems: "center",
                        justifyContent: "center",
                        backgroundColor: theme.colors.surface2,
                        borderRightWidth: 1,
                        borderRightColor: theme.colors.border,
                        borderBottomWidth: 1,
                        borderBottomColor: theme.colors.border,
                      }}
                    >
                      <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>{absRow + 1}</Text>
                    </View>
                    {cells}
                  </View>
                );
              })
            )}
          </ScrollView>
        </View>
      </ScrollView>
    </View>
  );
}
