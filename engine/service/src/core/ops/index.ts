// The operations: replace_text with the word-level diff, insert_blocks and delete_blocks, and doc.format's set_style,
// set_list and format_runs, in tracked and direct mode.
export { applyNumbered, applyOps, applySteps, type NumberedOutcome } from "./apply.ts";
export { applyRegions, tokenize, wordDiff, wordRegions, type Region } from "./diff.ts";
export { layoutOf, type Layout, type Segment } from "./layout.ts";
export type { Numbered } from "./plan.ts";
export { expectSpans } from "./replace.ts";
export { longerQuote } from "./found-once.ts";
export { freshStyles, type FreshStyle } from "./fresh-styles.ts";
export { frameWords } from "./framed.ts";
export { formatFactsOf } from "./format-facts.ts";
export { declaredMarks } from "./format-runs.ts";
export { keptWhole } from "./table-keep.ts";
export { CELL_ROOM, figureColumns } from "./table-finish.ts";
export { offStops, stopsReached, type OffStop } from "./story-stops.ts";
export { brokenTables, type BrokenTable, type BrokenWord } from "./table-broken.ts";
export { wideTables, type TableFit, type WideTable } from "./table-room.ts";
