// core/sheet-ops: set_cells, fill and format, and adding, hiding and unhiding sheets, each planned against the draft
export { formatProblem } from "./format.ts";
// and refused or written by its guards; then recalculation and the calculation chain. A whole save runs these with
// the operations of core/refs and tabs/ (session/sheet/phases.ts), and the kernel calls verifySheetEffect
// (core/sheet-write) on the reopened draft.
export { applySheetOps, type CellFact, type SheetOpsOutcome } from "./apply.ts";
export { circlesIn, readingOthers, wayRound } from "./circular.ts";
export { listAsOne, type ListAsOne } from "./list-as-one.ts";
export { columnXf, startXf } from "./classes.ts";
export { departuresAt } from "./departures.ts";
export { circularRefusal } from "./circular.ts";
export { checkFormula, unreadBy, type CheckedFormula } from "./formula.ts";
export { dateSerial, numberFromText } from "./values.ts";
export { allFree, freeCells, isFree } from "./free-cells.ts";
export { freeName, nameWhy, type SheetTabOp } from "./sheets.ts";
export type { CellOp, SheetCellOp, SheetDraft, SheetOpsContext } from "./types.ts";
export { coveredBy, type Covered } from "./chart-room.ts";
export { refreshCaches, storedAnew } from "./chart-caches.ts";
export { drawnOver, type Drawn, type Span } from "./chart-reach.ts";
export { lowTexts, type LowText } from "./low-rows.ts";
export { rowsOfTwo, splitRows, type SplitRow } from "./split-rows.ts";
export { rangesOf } from "./tabs/copy.ts";
export { figuresOf } from "./tabs/figures.ts";
export { compareTexts } from "../calc/text-order.ts";
export { following, readOf, refsIn, type Read, type Rows } from "./sort/reads.ts";
export { headingSaid, strayHeadings } from "./heading-texts.ts";
export { formOf } from "./taken/form.ts";
export { columnRead, lastRowTotals, oneFigure, totalsFrom, type OneFigure } from "./table-totals.ts";
export { givesPlain } from "./taken/take.ts";
