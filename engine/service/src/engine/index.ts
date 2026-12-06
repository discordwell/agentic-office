// The service's engine: the session, the one way a draft changes, the read-only projections, the render service, and
// the folder session. The main entry exports it whole.
export {
  openDeckSession,
  openDocSession,
  openMixedSession,
  openPdfSession,
  openSheetSession,
  type DeckSession,
  type DeckTool,
  type HeldFormat,
  type MixedSession,
  type PdfSession,
  type PdfTool,
  type SheetSession,
  type SheetTool,
} from "../session/index.ts";
export { outline, project, search } from "../core/projection/index.ts";
export { DEFAULT_LIMITS } from "../core/opc/limits.ts";
export * from "../render/index.ts";
export { folderFile, openFolderSession, type OpenedFolderSession } from "../folder/index.ts";
