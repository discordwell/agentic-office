// @agentic-office/service/ao/deck: a deck's folder files read and written, with no Node.
export { bracketedLook, factsIn, looksAfter, markedAs } from "./fact-runs.ts";
export { colourOf, factMeant } from "./fact-words.ts";
export { arrowOf, isArrowLine, type ArrowEnd, type ArrowName, type ArrowSide } from "./arrow-line.ts";
export { widthsFact } from "@agentic-office/contracts/deck-view";
export { cellFacts, cellFill, colorIn } from "./cells.ts";
export { backgroundIn, type Background } from "./background.ts";
export { anchoredAsked, anchoredFacts, anchoredMeant, isAnchored } from "./anchored.ts";
export { isOutline, outlineAsked, outlineFact } from "./outline.ts";
export { isLines, linesAsked, linesFact, linesText, type LinesAsked } from "./cell-lines.ts";
export { asksWords, placesAsked, type SeriesAsks } from "../chart-series-asks.ts";
export { CHART_FORMS, endsOf, GRIDLINES, isGridlines, labelsAsked, settingWhy } from "../chart-settings.ts";
export { folderLists } from "./chart-lists.ts";
export { chartLookOf, chartWords, type ChartLook, type ChartWords } from "./chart-look.ts";
export { chartFigures, chartTable, chartView } from "../../core/pieces/chart.ts";
export { chartRows, isLong, rowsFile, rowsOf, rowsRead, type ChartRows, type ChartTable } from "./chart-rows.ts";
export { chartNumber, EMPTY_POINT, noNumberWhy } from "./chart-number.ts";
export { departureWords, eitherOf, lookWords, sizesOf } from "./flag-words.ts";
export { deckText, PROPS, rowsText, SIZE_KEY, sizeOf, themeText } from "./files.ts";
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
export { isFirstLook, LOOK_CHOICES, LOOK_KEY, LOOK_WORDS, lookAsked, lookHeld, lookRead, lookSaid } from "./look-line.ts";
export { onePair } from "../../core/starters/look-colours.ts";
export { isTotalled } from "../../core/totals.ts";
export { unnumbered } from "./marks.ts";
export {
  CENTRE,
  formatsOf,
  holdsBox,
  lineTail,
  nbsp,
  newKind,
  noBoxWhy,
  pieceHeadOf,
  plainOf,
  STACK_LINES,
  wordsAt,
  wordsIn,
  type PieceHead,
} from "./parse-line.ts";
export { isShapeName } from "../../core/pieces/labels.ts";
export { LEGEND_WORDS, legendWords } from "../../core/charts/index.ts";
export { holderOf, ownLines, startsBlock, type Holder } from "./new-lines.ts";
export { blockHeads, headOf, ITEM_KEYS, MEANT_KEYS, parseSlide } from "./parse.ts";
export {
  bulletShown,
  cellText,
  flagLine,
  flagOn,
  piecesByAnchor,
  type FolderDeck,
  type FolderPiece,
  type FolderSlide,
  HIDES_MASTER,
  listItem,
  oneLine,
  PUT_BACK,
  slideLines,
  slidePath,
  slideText,
  type PlacedLine,
} from "./render.ts";
export { runFacts } from "./runs.ts";
export {
  allPieces,
  type CellNode,
  type ChartNode,
  type HeadNode,
  type InchBox,
  type ItemNode,
  type Known,
  type ListNumber,
  type ParaNode,
  type PieceNode,
  type RowNode,
  type SeriesNode,
  type SlideDoc,
  type SlideSize,
  type Stray,
} from "./tree.ts";
export { paragraphEdits, wordEdit } from "./words.ts";
