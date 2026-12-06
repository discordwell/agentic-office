// The workbook's session: the turn kernel over the workbook FormatCore. The subpath is
// @agentic-office/service/session/sheet; the runtime binds its handlers to openSheetSession.
export { sheetCore, SHEET_WRITES, type SheetCore } from "./core.ts";
export { composeBatch, type BatchFacts, type Composed } from "./phases.ts";
export { sheetChecks } from "./checks.ts";
export {
  openSheetSession,
  sheetDoors,
  SHEET_BUDGET,
  type SheetFound,
  type SheetRead,
  type SheetSession,
} from "./session.ts";
export type { SheetCall, SheetParts, SheetState, SheetTool, SheetView } from "./types.ts";
