// The renderers of the read results: one function each, so the tools, the CLI and the tests read the same text from
// the same structure.
export { blockLines, opaqueLine, sectionLine, tableLine } from "./blocks.ts";
export {
  changedSinceLines,
  commentLine,
  DATA_NOTICE,
  everyPendingLine,
  headerLines,
  KIND_WORDS,
  metaItems,
  modeLine,
  NOT_SHOWN,
  pendingLine,
  plural,
  staysSaid,
  storyName,
  struckSaid,
  textLine,
  turnLine,
  underLines,
  type AuthorChanges,
} from "./lines.ts";
export { countsLine, headingLine, renderOutline } from "./outline.ts";
export { partChangedLine, placeWords, storyAt } from "./places.ts";
export { readEndLine, readFirstLine, renderProjection } from "./projection.ts";
export { notSearchedLine, renderSearch } from "./search.ts";
