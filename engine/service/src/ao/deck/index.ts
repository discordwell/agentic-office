// @agentic-office/service/ao/deck: a deck's folder files read and written, with no Node.
export { cellFacts, colorIn, widthsFact } from "./cells.ts";
export { chartLookOf, type ChartLook } from "./chart-look.ts";
export { deckText, PROPS, SIZE_KEY, sizeOf, themeText } from "./files.ts";
export {
  FOOTER_KEY,
  footerSaid,
  footLines,
  footOf,
  NUMBERS_KEY,
  numbersAsked,
  ranges,
  titleSlides,
  type Foot,
} from "./foot.ts";
export {
  axisRangeOf,
  EMPTY_POINT,
  formatsOf,
  lineTail,
  nbsp,
  newKind,
  pieceHeadOf,
  plainOf,
  STACK_LINES,
  wordsAt,
  type PieceHead,
} from "./parse-line.ts";
export { parseSlide, startsBlock } from "./parse.ts";
export {
  cellText,
  oneLine,
  PUT_BACK,
  slidePath,
  slideText,
  type FolderDeck,
  type FolderPiece,
} from "./render.ts";
export { withoutRepeats } from "./repeats.ts";
export { runFacts } from "./runs.ts";
export {
  allPieces,
  type CellNode,
  type ChartNode,
  type InchBox,
  type ItemNode,
  type Known,
  type ParaNode,
  type PieceNode,
  type RowNode,
  type SeriesNode,
  type SlideDoc,
  type Stray,
} from "./tree.ts";
export { paragraphEdits, wordEdit } from "./words.ts";
