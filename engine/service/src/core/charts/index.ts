// core/charts: DrawingML charts for every format that holds one (a deck's chart piece, a worksheet's chart): the one
// reader of a chart part, and where its data lives.
export type * from "./model.ts";
export { A, CHART, CHART_EX, onFirst, readChart, textOf } from "./read.ts";
export {
  cacheDifferences,
  cellPoint,
  chartSource,
  formulasRead,
  openEmbedded,
  pointShown,
  refCells,
  type CacheDifference,
  type ChartSource,
  type EmbeddedBook,
  type RefCells,
} from "./data.ts";
export { writtenBook, type BookCell, type BookWritten } from "./book-write.ts";
export { chartWords, goneWords, stretchesLeft } from "./gone-words.ts";
export {
  chartTextItems,
  innerText,
  itemSplices,
  pointV,
  type ChartTextItem,
  type TextCell,
  type TextWrite,
} from "./texts.ts";
export { type BlockMove } from "./book-tables.ts";
export { asKept, inNewOrder, looksMoved, newInPlace, type LooksBy } from "./series-order.ts";
export { axisTitleXml } from "./new-text.ts";
export { axisTitleSplices, sideOf } from "./axis-title.ts";
export { firstAtOf, firstAtSplices } from "./first-at.ts";
export { chartFromBook, linkedBook, type FromBook, type LinkedBook } from "./from-book.ts";
export { dressed, endsSplices, gridlinesOf, type DressIn } from "./dress.ts";
export { EMU_PT, labelRoom, labelsFitted, type Frame, type LabelRoom } from "./label-room.ts";
export { labelsCross, type Crossing } from "./labels-cross.ts";
export { heldBy, leavesHidden, type HeldBy } from "./held-by.ts";
export { isTyped, pointLooks } from "./point-looks.ts";
export { pointText } from "./point-text.ts";
export { allStay, pointsByX, standsFor, type PointsFrom } from "./points.ts";
export { pastEnds, type PastEnd } from "./past-ends.ts";
export { labelledSeries } from "./series-labels.ts";
export { unsaidIn, type LabelPart, type Unsaid } from "./unsaid.ts";
export { inkSplices, seriesInked } from "./series-ink.ts";
export { categoryPoints } from "./category-values.ts";
export { kindOfPlaces, placeSeries, placesOf, secondValueAxis } from "./combine.ts";
export {
  figuresSource,
  figuresWritten,
  kindKept,
  ownX,
  type FigureRow,
  type Figures,
  type NotWritten,
} from "./figures.ts";
export {
  axisFormatSplice,
  labelFormatSplices,
  valueFormatsOf,
  type ValueFormats,
} from "./format.ts";
export {
  boundPrefix,
  paletteOf,
  seriesColours,
  type Colour,
  type Palette,
} from "./colours.ts";
export { OFFICE_GROUND, paintOf, ruleColour, type OnDark, type Paint } from "./paint.ts";
export { apart, hexOf, type Ground } from "./shades.ts";
export { themeGround } from "./theme-ground.ts";
export { besideOf, byX, categoriesShown, chartShown, figuresKept, hiddenNames, titleShown, type Beside, type ChartShown } from "./shown.ts";
export { freshPlaces, idxOf, keptColour, perPoint } from "./series-look.ts";
export { legendSplices, LEGEND_WORDS, legendWords } from "./legend.ts";
export { GROUPING, stackSplices } from "./stack.ts";
export { namesOnBars } from "./names-on-bars.ts";
export { categoryAxis, tickLabelsAt, tickLabelSplice } from "./tick-labels.ts";
export { hourAxisSplices } from "./time-axis.ts";
export { groundSplices, valueLabelSplices } from "./value-labels.ts";
export { groundFill, groundTexts, inInk, inked, oneInk, type GroundText } from "./text-ink.ts";
export { unsizedTitles } from "./unsized-titles.ts";
export { chartTextSizes, sizeSet, textSplices, type ChartTextSize } from "./text-sizes.ts";
export { titleWords } from "./title-words.ts";
export {
  takenLook,
  type AxisLook,
  type FrameLook,
  type TakenLook,
  type LineLook,
  type TextLook,
} from "./taken-look.ts";
export {
  newChartXml,
  newRefs,
  NEW_SHEET,
  seriesXml,
  nameXml,
  catXml,
  valXml,
  xValXml,
  yValXml,
  type NewCategories,
  type NewChart,
  type NewKind,
  type NewPoints,
  type NewSeries,
} from "./new.ts";
