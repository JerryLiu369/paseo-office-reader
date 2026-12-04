import type { PluginServerContext } from "@getpaseo/plugin/server";
import {
  getPageTextLayerRpc,
  getPageTextRpc,
  getSheetRpc,
  openDocumentRpc,
  renderPageRpc,
  searchPdfRpc,
  toolStatusRpc,
} from "./shared/contracts";
import {
  handleGetPageText,
  handleGetPageTextLayer,
  handleGetSheet,
  handleOpenDocument,
  handleRenderPage,
  handleSearchPdf,
  handleToolStatus,
} from "./server/handlers";

export default function contribute(server: PluginServerContext) {
  server.handle(openDocumentRpc, handleOpenDocument);
  server.handle(renderPageRpc, handleRenderPage);
  server.handle(getSheetRpc, handleGetSheet);
  server.handle(searchPdfRpc, handleSearchPdf);
  server.handle(getPageTextRpc, handleGetPageText);
  server.handle(getPageTextLayerRpc, handleGetPageTextLayer);
  server.handle(toolStatusRpc, handleToolStatus);

  return () => {};
}
