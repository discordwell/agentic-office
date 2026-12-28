// core/book-pairs: which sheet, row and column of a newer workbook each of an older one's is, by what stands in them, and
// what the two differ in.
export { nextRowOf } from "./formulas.ts";
export { diffBooks, diffWithin, sameResult, sameTyped, type BookDiff, type CellDiff, type SheetDiff } from "./diff.ts";
export { namesOf, type BookMaps } from "./formulas.ts";
export { itemOf, type Axis } from "./items.ts";
export type { LineMap, Reordered, Run } from "./line-map.ts";
export { lookPairs, partsOf, type LookPairs } from "./look-pairs.ts";
export { lookOf } from "./looks.ts";
export { orderBoth, sortedBy, type SortedBy } from "./order.ts";
export { mapSheets, type KnownMoves, isWithin, rowsOf, rowsOfNow, UNMOVED_SHEET, type AxisMap, type SheetMap, type Span, type Strip } from "./sheet-map.ts";
export { pairSheets } from "./sheets.ts";
export { inputSign, numberSign, signOf, textSign } from "./signs.ts";
export { unsaidIn, type Unsaid, type UnsaidKind } from "./unsaid.ts";
export { settingsOf, printedAreas, type SettingDiff } from "./settings.ts";
export { thingsOf, type Both, type BookThings, type HiddenDiff, type LineDiff, type LookDiff, type LostKind, type PivotFacts, type ThingsDiff } from "./things.ts";
