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
export { maxPackageId, RevisionIds } from "./ids.ts";
export { paragraphSplices, type ParagraphEdit } from "./paragraph.ts";
export { acceptRevisions, decideRevisions, rejectRevisions, type Decided } from "./review.ts";
export { moveParagraphs } from "./moves.ts";
export { numberingChange, type NumberingRef } from "./numbering.ts";
export {
  formattedRunProps,
  NOT_COPIED_LOOK,
  nextRunProps,
  paragraphFormat,
  type ParagraphFormat,
  type RunFormat,
  type RunRewrite,
} from "./format.ts";
export { rewriteFormattedRun } from "./format-runs.ts";
export {
  changeProperties,
  propertyChange,
  type PropertiesName,
  type PropertyWrite,
} from "./props.ts";
export {
  cellDeletion,
  cellInsertion,
  cellMerge,
  rowDeletion,
  rowInsertion,
  tableInsertion,
  type CellFinish,
  type CellLook,
  type RowOptions,
  type RunItem,
  type TableLook,
} from "./tables.ts";
