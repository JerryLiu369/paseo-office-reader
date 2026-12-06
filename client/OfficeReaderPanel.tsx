import type { PluginFilePanelProps } from "@getpaseo/plugin/client";
import { useRpc } from "@getpaseo/plugin/client";
import { Loading } from "@getpaseo/plugin/client/ui";
import { useQuery } from "@tanstack/react-query";
import { useEffect, useState } from "react";
import { Pressable, Text, View } from "react-native";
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
    return <Loading />;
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
