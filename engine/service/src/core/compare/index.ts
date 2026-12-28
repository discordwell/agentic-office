// The compare engine: block alignment, the word diff inside paired blocks, change lists and redlines.
export { increasing } from "./align.ts";
export { compareDocs, compareSides, openSide, type Compared } from "./compare.ts";
export { redline } from "./redline.ts";
export { trackedSince, type Since, type SinceOutcome, type Untracked } from "./since.ts";
export { REWRITE_KEEPS } from "./words.ts";
export {
  cellLook,
  DEFAULTS,
  keyOf,
  ownLook,
  pagesLook,
  paraLook,
  plainLook,
  rowLook,
  runLooks,
  sideSaid,
  styleLooks,
  tableLook,
  turnsOf,
  turnsSaid,
  type Look,
  type LookIn,
  type ParaLook,
  type Stretch,
  type Turn,
} from "./look.ts";
export { pairLines, type Item, type Paired, type UnitKind } from "./pair-lines.ts";
