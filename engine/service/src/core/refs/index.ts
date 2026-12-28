// core/refs: mapForward, the reference-holder registry with the worksheet holders, the part holders of parts/ and
// the anchored rule, and inserting and deleting rows and columns. The sheet operations of core/sheet-ops/tabs ask the
// same registry for a rename or a delete.
export { applyLineOps, type LineOp, type LineOpsOutcome } from "./apply.ts";
export {
  HOLDERS,
  rewriteAll,
  type AnyChange,
  type BrokenRef,
  type HolderBook,
  type HolderChange,
  type HolderEdits,
  type HolderKind,
  type HolderOp,
  type HolderResult,
  type ReferenceHolder,
  type Rewritten,
  type SheetRemoval,
  type SheetRename,
  type TabChange,
} from "./holders.ts";
export { orderOf } from "./formulas.ts";
export { lineLabel } from "./guards.ts";
export { ownRefs } from "./column-formula.ts";
export { columnBlocks } from "./new-column.ts";
export { mapForward, mapRangeForward } from "./map.ts";
export { shiftSpan, type Change, type Grow } from "./span.ts";
export { noteShapes, type NoteShape } from "./parts/note-shapes.ts";
export { cutCells, landing, type Cut, type CutRefusal } from "./cut.ts";
