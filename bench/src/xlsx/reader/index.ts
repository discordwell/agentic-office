// The bench's SpreadsheetML reader, on yauzl and saxes. It never imports the core.
export {
  areaName,
  areaOf,
  cellName,
  cellOf,
  columnName,
  columnNumber,
  MAX_COL,
  MAX_ROW,
  sqrefAreas,
} from "./a1.ts";
export type * from "./model.ts";
export { readWorkbook } from "./workbook.ts";
export { canon } from "./xml.ts";
