import type { PluginFilePanelProps } from "@getpaseo/plugin/client";
import { useRpc } from "@getpaseo/plugin/client";
import { useQuery } from "@tanstack/react-query";
import { useEffect, useState } from "react";
import { ActivityIndicator, Pressable, Text, View } from "react-native";
import { openDocumentRpc } from "../shared/contracts";
import { DocumentViewer } from "./DocumentViewer";
import { ExcelViewer } from "./ExcelViewer";
import { FallbackViewer } from "./FallbackViewer";

export function OfficeReaderPanel({ file, theme, layout }: PluginFilePanelProps) {
  const openDocument = useRpc(openDocumentRpc);
  const [diskRev, setDiskRev] = useState(0);

  useEffect(() => {
    return file.watch((ev) => {
      if (ev.type === "changed") {
        setDiskRev((r) => r + 1);
      }
    });
  }, [file]);

  const query = useQuery({
    queryKey: ["office-reader", "open", file.path, file.size, file.modifiedAt, diskRev],
    queryFn: () => openDocument({ path: file.path }),
    staleTime: 60_000,
    retry: false,
  });

  if (query.isPending) {
    const ext = file.name.split(".").pop()?.toLowerCase() ?? "";
    const isConvertingOffice = ext === "doc" || ext === "docx" || ext === "ppt" || ext === "pptx" || ext === "xls";
    return (
      <View
        style={{
          flex: 1,
          justifyContent: "center",
          alignItems: "center",
          padding: 24,
          gap: 10,
          backgroundColor: theme.colors.surface0,
        }}
      >
        <ActivityIndicator size="small" color={theme.colors.accent} />
        <Text style={{ color: theme.colors.foreground, fontSize: 13, fontWeight: "600" }}>
          {isConvertingOffice ? "正在转换文档版式…" : "正在加载文档…"}
        </Text>
        <Text style={{ color: theme.colors.foregroundMuted, fontSize: 11, textAlign: "center" }}>
          {isConvertingOffice ? "复杂排版或首次打开可能需要几秒" : "正在解析页面尺寸与结构"}
        </Text>
      </View>
    );
  }

  if (query.isError) {
    const msg = query.error instanceof Error ? query.error.message : String(query.error);
    return (
      <View
        style={{
          flex: 1,
          justifyContent: "center",
          alignItems: "center",
          padding: 24,
          gap: 12,
          backgroundColor: theme.colors.surface0,
        }}
      >
        <Text style={{ color: theme.colors.statusDanger, fontSize: 15, fontWeight: "600" }}>
          无法打开文档
        </Text>
        <Text style={{ color: theme.colors.foregroundMuted, fontSize: 13, textAlign: "center" }}>{msg}</Text>
        <Pressable
          onPress={() => void query.refetch()}
          style={{
            paddingHorizontal: 14,
            paddingVertical: 8,
            borderRadius: 6,
            backgroundColor: theme.colors.accent,
          }}
        >
          <Text style={{ color: theme.colors.accentForeground, fontSize: 13, fontWeight: "600" }}>重试</Text>
        </Pressable>
      </View>
    );
  }

  const doc = query.data;
  if (doc.mode === "pdf") {
    return (
      <DocumentViewer
        doc={doc}
        fileName={file.name}
        getFileUrl={typeof file.url === "function" ? () => file.url() : undefined}
        theme={theme}
        compact={layout.compact}
      />
    );
  }
  if (doc.mode === "excel") {
    return <ExcelViewer doc={doc} fileName={file.name} theme={theme} compact={layout.compact} />;
  }
  return <FallbackViewer doc={doc} fileName={file.name} theme={theme} compact={layout.compact} />;
}
