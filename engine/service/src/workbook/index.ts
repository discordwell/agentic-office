// @agentic-office/service/workbook: the workbook reader and writer for tables, over the core's package layer, its
// workbook reader (core/sml), the starter and the cell writer.
import type { WorkbookReader, WorkbookWriter } from "@agentic-office/contracts";
import { openWorkbook } from "./read.ts";
import { writeWorkbook } from "./write.ts";

export const workbookReader: WorkbookReader = { open: openWorkbook };
export const workbookWriter: WorkbookWriter = { write: writeWorkbook };
export { openWorkbook, writeWorkbook };
export { sheetNames } from "./names.ts";
export { MAX_COLS, MAX_ROWS } from "./start.ts";
export { tableBook, type TableCell, type TableSheet } from "./tables.ts";
export { dateOfSerial, serialOfDate, serialOfInstant } from "./serial.ts";
