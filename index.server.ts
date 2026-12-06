import type { PluginServerContext } from "@getpaseo/plugin/server";
import {
  getDocumentPdfRpc,
  getPageTextLayerRpc,
  getPageTextRpc,
  getSheetRpc,
  openDocumentRpc,
  renderPageRegionRpc,
  renderPageRpc,
  searchPdfRpc,
  toolStatusRpc,
} from "./shared/contracts";
import {
  handleGetPageText,
  handleGetDocumentPdf,
  handleGetPageTextLayer,
  handleGetSheet,
  handleOpenDocument,
  handleRenderPage,
  handleRenderPageRegion,
  handleSearchPdf,
  handleToolStatus,
} from "./server/handlers";

export default function contribute(server: PluginServerContext) {
  server.handle(openDocumentRpc, handleOpenDocument);
  server.handle(getDocumentPdfRpc, handleGetDocumentPdf);
  server.handle(renderPageRpc, handleRenderPage);
  server.handle(renderPageRegionRpc, handleRenderPageRegion);
  server.handle(getSheetRpc, handleGetSheet);
  server.handle(searchPdfRpc, handleSearchPdf);
  server.handle(getPageTextRpc, handleGetPageText);
  server.handle(getPageTextLayerRpc, handleGetPageTextLayer);
  server.handle(toolStatusRpc, handleToolStatus);

  return () => {};
}
