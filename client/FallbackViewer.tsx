import type { PluginHostProps } from "@getpaseo/plugin/client";
import { Icon, ScrollView } from "@getpaseo/plugin/client/ui";
import { Text, View } from "react-native";
import type { OpenDocumentResult } from "../shared/contracts";

type FallbackDoc = Extract<OpenDocumentResult, { mode: "fallback" }>;
type Theme = PluginHostProps["theme"];

export function FallbackViewer({
  doc,
  fileName,
  theme,
  compact,
}: {
  doc: FallbackDoc;
  fileName: string;
  theme: Theme;
  compact: boolean;
}) {
  return (
    <View style={{ flex: 1, backgroundColor: theme.colors.surface0 }}>
      {/* Fallback Warning Banner */}
      <View
        style={{
          paddingHorizontal: compact ? 12 : 16,
          paddingVertical: 10,
          backgroundColor: theme.colors.surface1,
          borderBottomWidth: 1,
          borderBottomColor: theme.colors.statusWarning,
          gap: 4,
        }}
      >
        <View style={{ flexDirection: "row", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
          <View
            style={{
              flexDirection: "row",
              alignItems: "center",
              gap: 5,
              paddingHorizontal: 8,
              paddingVertical: 3,
              borderRadius: 6,
              backgroundColor: theme.colors.statusWarning,
            }}
          >
            <Icon name="AlertTriangle" size={13} color="#111111" />
            <Text style={{ color: "#111111", fontSize: 11, fontWeight: "700" }}>
              已回退轻量预览 · LibreOffice 不可用/转换失败
            </Text>
          </View>
          <Text style={{ color: theme.colors.foreground, fontSize: 13, fontWeight: "600" }} numberOfLines={1}>
            {fileName}
          </Text>
          <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11 }}>
            {doc.parseMs}ms
          </Text>
        </View>
        <Text style={{ color: theme.colors.foregroundMuted, fontSize: 12 }}>
          原因：{doc.fallbackReason}（安装 LibreOffice 与 Poppler 后可获得完整原版式渲染）
        </Text>
      </View>

      {/* Lightweight Structured Content */}
      <ScrollView
        style={{ flex: 1 }}
        contentContainerStyle={{
          padding: compact ? 14 : 24,
          gap: 12,
          maxWidth: 880,
          alignSelf: "center",
          width: "100%",
        }}
      >
        {doc.sections.length === 0 ? (
          <Text style={{ color: theme.colors.foregroundMuted, fontSize: 13 }}>未能提取到可显示内容。</Text>
        ) : (
          doc.sections.map((sec, idx) => {
            if (sec.type === "heading") {
              return (
                <Text
                  key={idx}
                  selectable
                  style={{
                    color: theme.colors.foreground,
                    fontSize: 17,
                    fontWeight: "700",
                    marginTop: 8,
                  }}
                >
                  {sec.text}
                </Text>
              );
            }

            if (sec.type === "slide") {
              return (
                <View
                  key={idx}
                  style={{
                    padding: 14,
                    borderRadius: 8,
                    backgroundColor: theme.colors.surface1,
                    borderWidth: 1,
                    borderColor: theme.colors.border,
                    gap: 6,
                  }}
                >
                  {sec.title && (
                    <Text selectable style={{ color: theme.colors.accent, fontSize: 14, fontWeight: "700" }}>
                      {sec.title}
                    </Text>
                  )}
                  <Text selectable style={{ color: theme.colors.foreground, fontSize: 13, lineHeight: 20 }}>
                    {sec.text}
                  </Text>
                </View>
              );
            }

            if (sec.type === "table" && sec.rows) {
              return (
                <ScrollView key={idx} horizontal>
                  <View
                    style={{
                      borderWidth: 1,
                      borderColor: theme.colors.border,
                      borderRadius: 6,
                      overflow: "hidden",
                    }}
                  >
                    {sec.rows.map((row, rIdx) => (
                      <View
                        key={rIdx}
                        style={{
                          flexDirection: "row",
                          backgroundColor: rIdx === 0 ? theme.colors.surface2 : theme.colors.surface1,
                          borderBottomWidth: rIdx < sec.rows!.length - 1 ? 1 : 0,
                          borderBottomColor: theme.colors.border,
                        }}
                      >
                        {row.map((cell, cIdx) => (
                          <View
                            key={cIdx}
                            style={{
                              minWidth: 100,
                              maxWidth: 240,
                              paddingHorizontal: 8,
                              paddingVertical: 6,
                              borderRightWidth: cIdx < row.length - 1 ? 1 : 0,
                              borderRightColor: theme.colors.border,
                            }}
                          >
                            <Text
                              selectable
                              style={{
                                color: theme.colors.foreground,
                                fontSize: 12,
                                fontWeight: rIdx === 0 ? "600" : "400",
                              }}
                            >
                              {cell}
                            </Text>
                          </View>
                        ))}
                      </View>
                    ))}
                  </View>
                </ScrollView>
              );
            }

            if (sec.type === "note") {
              return (
                <View
                  key={idx}
                  style={{
                    padding: 12,
                    borderRadius: 8,
                    backgroundColor: theme.colors.surface2,
                  }}
                >
                  <Text selectable style={{ color: theme.colors.foregroundMuted, fontSize: 13 }}>
                    {sec.text}
                  </Text>
                </View>
              );
            }

            return (
              <Text key={idx} selectable style={{ color: theme.colors.foreground, fontSize: 14, lineHeight: 22 }}>
                {sec.text}
              </Text>
            );
          })
        )}

        {doc.truncated && (
          <Text style={{ color: theme.colors.foregroundMuted, fontSize: 12, fontStyle: "italic" }}>
            轻量预览已截断过长内容，安装 LibreOffice 后可查看完整分页。
          </Text>
        )}
      </ScrollView>
    </View>
  );
}
