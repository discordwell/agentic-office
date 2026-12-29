// core/regions: region detection, column profiles, formula groups, departures, the workbook projection with its
// windows, and sheet.find's eight query kinds. The core subpath is @agentic-office/service/core/regions;
// session/sheet calls regionsOf, projectWorkbook and findCells, and other cores call regionsOf.
export { foundBefore } from "./alike.ts";
export { DETECTION } from "./detect.ts";
export { findCells, FIND_LIMIT, type FindContext, type FindResult } from "./find.ts";
export type { FindRefusal } from "./find-match.ts";
export { graphOf } from "./find-refs.ts";
export { isFilled, kindOf, valueOf } from "./grid.ts";
export { gridOf } from "./grid-rows.ts";
export { kindSeen } from "./seen.ts";
export { MAX_BREAK } from "./groups.ts";
export { projectWorkbook, type ReadContext, type ReadRefusal, type ReadResult } from "./project.ts";
export { isCounted, regionsOf } from "./regions.ts";
export { TOTAL_LABEL } from "./scan.ts";
export { shownText } from "./shown.ts";
export { listsIn, narrowed, sideLists, sumsUp, tablesIn, type SideList } from "./side-lists.ts";
export { tiesSaid } from "./tied.ts";
export { edgeOf, touchingColumns } from "./touching.ts";
export { listCells, listRange, ruleText, takes, validationAt } from "./validations.ts";
export { WINDOW_ROWS } from "./views.ts";
export { CELL_CAP } from "./window.ts";
export {
  cellNeed,
  columnWidth,
  cutOf,
  cutOff,
  runsLeft,
  INDENT_STEP,
  leastLines,
  lineHeight,
  narrowColumns,
  PADDING,
  showsHashes,
  standInOf,
  textNeed,
  widthFor,
  type NarrowColumn,
  type Cut,
  type StandIn,
} from "./widths.ts";
