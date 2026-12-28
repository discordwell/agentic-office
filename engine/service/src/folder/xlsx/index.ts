// @agentic-office/service/folder/xlsx: a workbook's folder: its files laid out from the bytes, and a save of the lines
// changed in them, through the workbook session. The command keeps the folder on disk, the calls keep it in memory.
export { placedAt } from "./again.ts";
export { stoppedAt, type Lines } from "./being-written.ts";
export { NOTHING } from "./copies-first.ts";
export { NONE_CUT, type Cut } from "./cut-edits.ts";
export { bookRead } from "./file-sheets.ts";
export { collectEdits } from "./collect.ts";
export { aboutOf, keyOf } from "./line-keys.ts";
export { isEditable, layoutOf, modelOf, sheetPath, type LaidFile, type WorkbookLayout } from "./layout.ts";
export { saveBook, type Files, type Saved, type Saving } from "./save.ts";
export type { Sent } from "./send.ts";
export { withSorts, type Last } from "./sorts-last.ts";
export type { Laid, Limit, OpenTurn, SheetTurn } from "./turn.ts";
