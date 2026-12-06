import type { PluginHostProps } from "@getpaseo/plugin/client";
import { useRpc } from "@getpaseo/plugin/client";
import { Icon, ScrollView, useToast } from "@getpaseo/plugin/client/ui";
import { useEffect, useState } from "react";
import { ActivityIndicator, Pressable, Text, View } from "react-native";
import type { OpenDocumentResult, SheetWindow } from "../shared/contracts";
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
                return (
                  <View
                    key={absRow}
                    style={{
                      flexDirection: "row",
                      backgroundColor: isFirstHeader
                        ? theme.colors.surface1
                        : rIdx % 2 === 1
                          ? theme.colors.surface0
                          : theme.colors.surface1,
                      borderBottomWidth: 1,
                      borderBottomColor: theme.colors.border,
                    }}
                  >
                    <View
                      style={{
                        width: 48,
                        paddingVertical: 6,
                        alignItems: "center",
                        backgroundColor: theme.colors.surface2,
                        borderRightWidth: 1,
                        borderRightColor: theme.colors.border,
                      }}
                    >
                      <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>{absRow + 1}</Text>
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
                        <Text
                          selectable
                          style={{
                            color: theme.colors.foreground,
                            fontSize: 12,
                            fontWeight: isFirstHeader ? "600" : "400",
                          }}
                        >
                          {row[c] ?? ""}
                        </Text>
                      </View>
                    ))}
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
