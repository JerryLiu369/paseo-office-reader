import type { PluginClientContext } from "@getpaseo/plugin/client";
import { OfficeReaderPanel } from "./client/OfficeReaderPanel";

export default function contribute(client: PluginClientContext) {
  client.addFilePanel({
    id: "office-reader",
    title: "Office Reader",
    icon: "FileText",
    files: {
      extensions: ["pdf", "docx", "doc", "xlsx", "xls", "pptx", "ppt"],
    },
    Component: OfficeReaderPanel,
  });

  return () => {};
}
