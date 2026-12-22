// @agentic-office/contracts/deck-view: the P-A and plain renderers of a DeckProjection and the renderer of a deck's
// doc.search, one function per result, so the tools, the CLI and the tests read the same text from one value.
export { chartLines } from "./chart.ts";
export { countFlags, shownFlags, slideCount, type FlagCounts } from "./flags.ts";
export { renderDeckProjection } from "./read.ts";
export { renderDeckSearch } from "./search.ts";
export {
  aboveZero,
  boxText,
  departureText,
  flagText,
  overflowWays,
  pastPlaceText,
  titleWrapsText,
  type SizeLine,
  widthsFact,
} from "./words.ts";
