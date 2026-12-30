// @agentic-office/service/workbook: the workbook reader and writer for tables, over the core's package layer, its
// workbook reader (core/sml), the starter and the cell writer.

export { sheetNames } from "./names.ts";
export { MAX_COLS, MAX_ROWS } from "./start.ts";
export { tableBook, type TableCell, type TableSheet } from "./tables.ts";
export { serialOfDate, serialOfInstant } from "./serial.ts";
