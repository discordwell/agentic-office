// @agentic-office/service/ao/xlsx: a workbook's folder files laid out, compared and turned into calls, with no
// Node.
export { appeared } from "./appeared.ts";
export { batchesOf } from "./batches.ts";
export { blockOf, blocksOf, type Block } from "./blocks.ts";
export { goneBeside } from "./gone-beside.ts";
export { bookText, nameLine, namesText, tableLine, repeatWords, sheetLinesOf, usedOf, wordsOf, type SheetLine } from "./book.ts";
export { addressesOf, CELLS, chunks, item, readsSheet, saysMore, withMore, type Call, type Item } from "./calls.ts";
export { anchored, mapped, origin, placed, valuesChanged } from "./changed.ts";
export { cameOut } from "./came-out.ts";
export { chartTextsAt, chartTextsNew, chartTextsSaid, readsUnvalued, type ChartTexts } from "./chart-texts.ts";
export { chartEntries } from "./chart-lines.ts";
export { chartsLayout, type ChartsLayout } from "./charts.ts";
export { errorsNow } from "./errors-now.ts";
export { figureIn, type Figure } from "./figure-in.ts";
export { faintAmong, faintLine, faintLines, faintStyled } from "./contrast.ts";
export {
  cutAmong,
  cutLine,
  cutSaid,
  cutWritten,
  hashFresh,
  hashLine,
  hashRows,
  hashSaid,
  IN_FOLDER,
  ONE_LINE,
  orWrapped,
  standInSaid,
  type CutColumn,
  type NotWhole,
  type ColumnRun,
  type Ways,
} from "./cut.ts";
export { bookCopied, copiesAsked, copyCall, isCopy, type CopyEdit } from "./copy-lines.ts";
export { linesOf, withBookWords, type Held } from "./book-lines.ts";
export { setUpPut } from "./set-up-lines.ts";
export { bookEdits } from "./diff-book.ts";
export { same } from "./diff-ctx.ts";
export { sortFound } from "./sort-lines.ts";
export { sortedSaid } from "./sorted-said.ts";
export { chartsEdits } from "./diff-charts.ts";
export { looksEdits } from "./diff-looks.ts";
export { sheetEdits } from "./diff.ts";
export { drawingsOf } from "./drawings.ts";
export {
  goesLate,
  newLine,
  type Collected,
  type From,
  type Problem,
  type SheetEdit,
  type SortLine,
} from "./edits.ts";
export { factsAfter, type Facts } from "./facts-after.ts";
export { validationWords } from "./facts.ts";
export { apart, messagesSaid } from "./takes-words.ts";
export { fillWires } from "./fills.ts";
export { formatCalls } from "./format-calls.ts";
export { offListLines } from "./lists.ts";
export { xlsxGuide } from "./guide.ts";
export { sheetPath } from "./sheet-path.ts";
export { writtenAgain } from "./inserted.ts";
export { columnPut, newColumns } from "./new-column.ts";
export { otherHeading } from "./other-heading.ts";
export { newLineFormula, type NewCell, type Place } from "./new-formula.ts";
export { nothingRead } from "./nothing-read.ts";
export { editsBySheet, nowNamed } from "./now-named.ts";
export { areasOf } from "./areas.ts";
export { atWidths } from "./at-widths.ts";
export { asDigit } from "./width-cost.ts";
export { columnsCapped } from "./small-print.ts";
export { writtenCells } from "./written-cells.ts";
export { plusFormulas, runCell, runOf } from "./plus-formulas.ts";
export { countLooks } from "./count-looks.ts";
export { saidAgain } from "./said-again.ts";
export { newRowsNote } from "./plus-rows.ts";
export { asTyped, lineWords, type AsTyped } from "./as-typed.ts";
export { aboveYields } from "./row-below.ts";
export { addressed, insertAt, keptAt, newCellAt, newRowAt, STILL_LINE, stillLine } from "./kept-at.ts";
export { keyed, lineKey, newLinesOf, type Keyed, type NewLines } from "./new-lines.ts";
export { lateRules, nthLeft, ruleFrom } from "./late-rules.ts";
export { lateLooks, lookedCells, lookPlace } from "./new-looks.ts";
export { lateViews, viewPlace } from "./late-views.ts";
export { fromFirstRow } from "./first-row.ts";
export { lineOp, opNamed } from "./line-ops.ts";
export { bracketsInLine, bracketsSaid } from "./brackets.ts";
export { rowsJoining, type Joining } from "./joins.ts";
export type { Span } from "./line-spans.ts";
export { linePlaces, type LinePlaces } from "./line-places.ts";
export { linkLook } from "./links.ts";
export { linesMoved } from "./lines-moved.ts";
export { lookOf, looksLayout, PLAIN, wordsOfClass, type LooksLayout } from "./looks.ts";
export { rulesMade } from "./rules-made.ts";
export { looksKept } from "./looks-kept.ts";
export { looksNotHeld } from "./looks-held.ts";
export { stateLooks } from "./state-looks.ts";
export { tablesWidened } from "./table-beside.ts";
export { stateIn, statesStanding, type StateGiven, type StateStands } from "./state-stands.ts";
export { noFormatSaid } from "./no-format.ts";
export { headingEdits, headingRanges, headingsSaid, leftHeadings, leftHeadingsSaid } from "./headings-right.ts";
export {
  setInColumns,
  setInEdits,
  setInRanges,
  setInSaid,
  touchingSaid,
} from "./set-in.ts";
export { drawnSince, chartsPlaced } from "./chart-near.ts";
export { chartsWhole, chartWords } from "./chart-room.ts";
export { mergeCuts, mergeCutsNew, mergeLine, mergeNote, mergeSaid, mergeWidths } from "./cut-merge.ts";
export { listAlone, withoutSaid } from "./list-alone.ts";
export { filledLines, pagesEmpty } from "./print-line.ts";
export { bookLine, printsSmall, smallPrint, withoutCause } from "./small-print.ts";
export { headedLefts, headedRows, headingArea, headingLine, parseSheet, rowCells, type Headed, type Parsed } from "./parse.ts";
export { besideText, leftsOf, listsBeside, type Unwritten } from "./lists-beside.ts";
export { whyNot } from "./refusals.ts";
export { fromFormatFile, fromSheetFile, givenBy, lookAsText, type Elsewhere, type Given } from "./elsewhere.ts";
export { withoutLetters } from "./letter-line.ts";
export { withRows } from "./row-numbers.ts";
export { withRowsPutIn } from "./rows-renumbered.ts";
export { withCells } from "./side-by-side.ts";
export { EACH } from "./rule-groups.ts";
export { namesHandedOn, type SheetFiles } from "./sheet-names.ts";
export { besideAt, besideLines, cellKey, emptyLayout, lineText, linkGoes, noteKey, noteText, rowKey, sheetFrame, sheetLayout, type SheetLayout } from "./sheet.ts";
export { rulesOf } from "./looks.ts";
export { saidWithSigns, withoutSigns, withSigns } from "./spaces.ts";
export { cellText, formulaPart, isoOf, roundedOf, typedPlain, unescaped } from "./text.ts";
export { typedSaid } from "./typed-said.ts";
export { unfilledLines } from "./unfilled.ts";
export { leftOutLine, rowsLeftOut } from "./left-out.ts";
export { leavesFigures, shortTotals } from "./part-totals.ts";
export { lostRow, type LostRow } from "./lost-rows.ts";
export { newTableTotals, tableTotals, totalLine, type TableTotal } from "./table-totals.ts";
export { unnamedColumns, unnamedLine, unnamedSaid } from "./unnamed-columns.ts";
export { isGap, isGapAmongValues } from "./gaps.ts";
export { unvalued } from "./unvalued.ts";
export { waitingEdits, type Waiting } from "./waiting.ts";
