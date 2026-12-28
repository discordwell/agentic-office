// Writing revisions: new ones as the core's operations write them, numbered above every id in the package, and the
// review of existing ones by key.
export {
  deletedRuns,
  endsContainer,
  markSplice,
  newParagraphs,
  propsOf,
  withMark,
} from "./blocks.ts";
export { type ReviewChoice } from "./decide.ts";
export { idFloor, maxPackageId, RevisionIds } from "./ids.ts";
export { heldSplices } from "./held.ts";
export { paragraphSplices, type ParagraphEdit } from "./paragraph.ts";
export { acceptRevisions, acceptSteps, decideAll, decideRevisions, rejectRevisions, type Decided } from "./review.ts";
export { moveAsCut } from "./cut-moves.ts";
export { afterMoved, copiedMarks, movedAway, movesMarked, movesWhole, type MoveHalf } from "./moves.ts";
export {
  formattedRunProps,
  NOT_COPIED_LOOK,
  nextRunProps,
  runText,
  paragraphFormat,
  type ParagraphFormat,
  type RunFormat,
  type RunRewrite,
} from "./format.ts";
export { markFormat } from "./mark-format.ts";
export { rewriteFormattedRun } from "./format-runs.ts";
export { splitFormatsNumbered } from "./split-formats.ts";
export {
  changeProperties,
  idleChange,
  newPropertiesSplice,
  ownInserted,
  propertyChange,
  sameProperties,
  savedProperties,
  undoesChange,
  type PropertiesName,
  type PropertyWrite,
} from "./props.ts";
export {
  cellDeletion,
  bolded,
  cellInsertion,
  tagsRound,
  withControl,
  cellMerge,
  MARK_ITEMS,
  rowDeletion,
  rowInsertion,
  type CellLook,
  type RowOptions,
  type RunItem,
} from "./tables.ts";
export { heldByRuns } from "./own-runs.ts";
export { itemCopy } from "./item-copy.ts";
export { rowCopy, tableCopy } from "./table-copy.ts";
export { tableInsertion, type CellFinish, type TableLook } from "./table-insertion.ts";
