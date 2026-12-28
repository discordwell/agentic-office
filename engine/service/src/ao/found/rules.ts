// The rules of `ao check` that need nothing but the two files, for each kind of file: what a change lost, broke or left
// behind beside what the words and the cells say by themselves (ao/check). A new one is a file of its own and a line here.
import { barePages, bothTicked, boundBehind, closedGaps, daysTurnedIn, fromWeb, halfTurned, headAgain, joinedForms, leftNumbers, letterForPounds, linksNowhere, lookupsBehind, noteBoxes, numbersApart, oddItems, partedFrom, putTwice, sheetWordsBehind, typedBullets, unevenRows, untitled } from "../check/index.ts";
import { bareCols } from "./book-bare-cols.ts";
import { bareRows } from "./book-bare-rows.ts";
import { besideFilter } from "./book-beside-filter.ts";
import { choicesAmiss } from "./book-choices-amiss.ts";
import { circles } from "./book-circles.ts";
import { coloursAmiss } from "./book-colours-amiss.ts";
import { copiedSheets } from "./book-copied-sheet.ts";
import { countedTwice } from "./book-counted-twice.ts";
import { cutSince } from "./book-cut.ts";
import { oddDates } from "./book-date-form.ts";
import { daysAsWords } from "./book-days-as-words.ts";
import { edgesOver } from "./book-edge-texts.ts";
import { emptyFirst } from "./book-empty-first.ts";
import { endsAbove } from "./book-ends-above.ts";
import { strayFaces } from "./book-faces.ts";
import { farRows } from "./book-far-rows.ts";
import { filledPlain } from "./book-filled-form.ts";
import { filterBehind } from "./book-filter-behind.ts";
import { firstAlone } from "./book-first-alone.ts";
import { fixedSpill } from "./book-fixed-spill.ts";
import { frozenHigh } from "./book-frozen-high.ts";
import { groupedSheets } from "./book-grouped.ts";
import { headMoney } from "./book-head-money.ts";
import { leftLooks } from "./book-left-look.ts";
import { listsShort } from "./book-list-grown.ts";
import { listOrderFindings } from "./book-list-order.ts";
import { listsOpen } from "./book-lists-open.ts";
import { looksBehind } from "./book-looks-behind.ts";
import { lostBold } from "./book-lost-bold.ts";
import { lostSentences } from "./book-lost-sentence.ts";
import { lowRows } from "./book-low.ts";
import { minusForms } from "./book-minus.ts";
import { misread } from "./book-misread.ts";
import { newHidden } from "./book-new-hidden.ts";
import { nextSheetFindings } from "./book-next-sheet.ts";
import { notesTyped } from "./book-note-typed.ts";
import { plainNumbers } from "./book-number-form.ts";
import { oddFormulas } from "./book-odd-formulas.ts";
import { offRules } from "./book-off-rules.ts";
import { oneCells } from "./book-one-cell.ts";
import { otherFaces } from "./book-other-face.ts";
import { cellsOn } from "./book-places.ts";
import { plainTotals } from "./book-plain-totals.ts";
import { plusTotals } from "./book-plus-totals.ts";
import { unprefixed } from "./book-prefix.ts";
import { printed } from "./book-print.ts";
import { programWords } from "./book-program-words.ts";
import { putTwiceInBook } from "./book-put-twice.ts";
import { rawDays } from "./book-raw-days.ts";
import { rawShares } from "./book-raw-shares.ts";
import { errorWords, unstyled } from "./book-resaved.ts";
import { rowCounters } from "./book-row-counter.ts";
import { rowsOff } from "./book-rows-off.ts";
import { rulesRowOff } from "./book-rule-row-off.ts";
import { shortRows } from "./book-short-rows.ts";
import { shortRules } from "./book-short-rules.ts";
import { shortSums } from "./book-short-totals.ts";
import { smallHeads } from "./book-small-heads.ts";
import { splitLabels } from "./book-split-rows.ts";
import { stayedCells } from "./book-stayed-cells.ts";
import { strips } from "./book-strips.ts";
import { tableColumns } from "./book-table-columns.ts";
import { textFigures } from "./book-text-figures.ts";
import { typedSums } from "./book-typed-sums.ts";
import { uncounted } from "./book-uncounted.ts";
import { underTotal } from "./book-under-total.ts";
import { unmarkedSheets } from "./book-unmarked-sheets.ts";
import { unreadRules } from "./book-unread-rules.ts";
import { unreadFormulas } from "./book-unread.ts";
import { wholePercents } from "./book-whole-percents.ts";
import { wordLooks } from "./book-word-looks.ts";
import { wordsAsFormulas } from "./book-words-formula.ts";
import { chartAlts } from "./deck-chart-alts.ts";
import { chartColours } from "./deck-chart-colours.ts";
import { chartFormats } from "./deck-chart-formats.ts";
import { chartMarks } from "./deck-chart-marks.ts";
import { chartKeys, chartNames } from "./deck-chart-names.ts";
import { chartTold } from "./deck-chart-told.ts";
import { deckCharts } from "./deck-charts.ts";
import { drawnAlts } from "./deck-drawn-alts.ts";
import { flatPlaces } from "./deck-flat-places.ts";
import { footKeepsTitle } from "./deck-foot-title.ts";
import { letterHeads } from "./deck-letter-heads.ts";
import { wordsLost } from "./deck-lost-words.ts";
import { deckMarkup } from "./deck-markup.ts";
import { narrowLayouts } from "./deck-narrow-layouts.ts";
import { newFoot } from "./deck-new-foot.ts";
import { nextTold } from "./deck-next-told.ts";
import { noTitles } from "./deck-no-titles.ts";
import { offAnchor } from "./deck-off-anchor.ts";
import { oneChart } from "./deck-one-chart.ts";
import { slidesTwice } from "./deck-put-twice.ts";
import { footsApart } from "./deck-running-apart.ts";
import { scaledTwice } from "./deck-scaled-twice.ts";
import { apartInShow } from "./deck-show.ts";
import { slidesLeft } from "./deck-slides-left.ts";
import { stretchedPictures } from "./deck-stretched.ts";
import { tableCells } from "./deck-table-cells.ts";
import { twoMarks } from "./deck-two-marks.ts";
import { typedNumbers } from "./deck-typed-numbers.ts";
import { insideWordsInBook, insideWordsInDeck, insideWordsInPdf, insideWordsInWord } from "./inside-words.ts";
import { labelGone } from "./label-gone.ts";
import { linksApartInBook, linksApartInDeck, linksApartInPdf, linksApartInWord } from "./links-apart.ts";
import { fresh } from "./look.ts";
import { offRowsInBook, offTotalsInDeck, offTotalsInPdf, offTotalsInWord } from "./off-totals.ts";
import { bareFonts } from "./pdf-bare-fonts.ts";
import { answeredBeside } from "./pdf-beside-fields.ts";
import { contentsApart } from "./pdf-contents.ts";
import { unshownParts } from "./pdf-cut-answers.ts";
import { dimWords } from "./pdf-dim-words.ts";
import { headless } from "./pdf-headless.ts";
import { holesLeft } from "./pdf-holes.ts";
import { leftWords } from "./pdf-left-words.ts";
import { linesCross } from "./pdf-lines-through.ts";
import { newFrames } from "./pdf-link-frames.ts";
import { lostMinus } from "./pdf-lost-minus.ts";
import { unlikeBeside } from "./pdf-new-page.ts";
import { notesMet } from "./pdf-notes-met.ts";
import { notesOff } from "./pdf-notes-off.ts";
import { notesOnWords } from "./pdf-notes-on-words.ts";
import { notesTwice } from "./pdf-notes-twice.ts";
import { setOverPage } from "./pdf-notes.ts";
import { numbersAsText } from "./pdf-number-text.ts";
import { oddAnswers } from "./pdf-odd-answers.ts";
import { pageNumbers } from "./pdf-page-numbers.ts";
import { pagesAskew } from "./pdf-pages.ts";
import { raggedAmounts } from "./pdf-ragged.ts";
import { runningApart } from "./pdf-running-apart.ts";
import { inOneLayer } from "./pdf-second-layer.ts";
import { lostSigns } from "./pdf-signs.ts";
import { smallNotes } from "./pdf-small-notes.ts";
import { undrawnTicks } from "./pdf-ticks.ts";
import { tinyAnswers } from "./pdf-tiny-answers.ts";
import { unprinted } from "./pdf-unprinted.ts";
import { notesSigned, pagesSigned, wordsSigned } from "./signed-words.ts";
import { smallStartsInDeck, smallStartsInWord } from "./small-starts.ts";
import { stuttersInBook, stuttersInDeck, stuttersInPdf, stuttersInWord } from "./stutter.ts";
import { answerFindings } from "./word-answers.ts";
import { bareAnswerFindings } from "./word-bare-answers.ts";
import { citedNames } from "./word-cited-names.ts";
import { columnTopFindings } from "./word-column-tops.ts";
import { controlsOffFindings } from "./word-controls-off.ts";
import { countingFindings } from "./word-counting.ts";
import { emptiedFindings } from "./word-emptied.ts";
import { errorTextFindings } from "./word-error-text.ts";
import { flatEquationFindings } from "./word-flat-equations.ts";
import { gridFindings, pastInWord } from "./word-grid.ts";
import { headKeepsTitle } from "./word-head-title.ts";
import { languageFindings } from "./word-language.ts";
import { lettersUnlike } from "./word-letters-alike.ts";
import { lettersRunOn } from "./word-letters.ts";
import { lostCaptionFindings } from "./word-lost-captions.ts";
import { lostDois } from "./word-lost-dois.ts";
import { markFindings } from "./word-marks.ts";
import { markupFindings } from "./word-markup.ts";
import { noteLookFindings } from "./word-note-looks.ts";
import { numberSizeFindings } from "./word-number-size.ts";
import { oldStopFindings } from "./word-old-stops.ts";
import { pictureFindings } from "./word-pictures.ts";
import { plainContentsFindings } from "./word-plain-contents.ts";
import { headsApart } from "./word-running-apart.ts";
import { softHyphenFindings } from "./word-soft-hyphens.ts";
import { struckCommentFindings } from "./word-struck-comments.ts";
import { tableFindings } from "./word-tables.ts";
import { typedCountFindings } from "./word-typed-counts.ts";
import { typedPageFindings } from "./word-typed-page.ts";
import { unseenFindings } from "./word-unseen.ts";
import { wrongDaysInBook, wrongDaysInDeck, wrongDaysInPdf, wrongDaysInWord } from "./wrong-days.ts";
import { lostInReading } from "./book-lost-in-reading.ts";
import { longNumbers } from "./book-long-numbers.ts";
import { typedTotals } from "./book-typed-totals.ts";
import { oldPreview } from "./deck-old-preview.ts";
import { cutRowFindings } from "./word-cut-rows.ts";
import type { BookLook, DeckLook, Finder, PdfLook, WordLook } from "./look.ts";

export const WORD_RULES: readonly Finder<WordLook>[] = [
  errorTextFindings,
  unseenFindings,
  answerFindings,
  controlsOffFindings,
  markFindings,
  countingFindings,
  plainContentsFindings,
  bareAnswerFindings,
  tableFindings,
  gridFindings,
  pastInWord,
  ({ was, now }) => unevenRows(was, now),
  markupFindings,
  pictureFindings,
  typedPageFindings,
  headKeepsTitle,
  numberSizeFindings,
  noteLookFindings,
  lostDois,
  citedNames,
  flatEquationFindings,
  columnTopFindings,
  languageFindings,
  softHyphenFindings,
  struckCommentFindings,
  emptiedFindings,
  oldStopFindings,
  offTotalsInWord,
  typedCountFindings,
  ({ was, now }) => (was === null ? [] : leftNumbers(was, now)),
  lostCaptionFindings,
  headsApart,
  smallStartsInWord,
  wordsSigned,
  wrongDaysInWord,
  ({ was, now }) => (was === null ? [] : untitled(was, now)),
  insideWordsInWord,
  stuttersInWord,
  linksApartInWord,
  ({ was, now }) => boundBehind(was, now),
  ({ was, now }) => (was === null ? [] : barePages(was, now)),
  ({ was, now }) => (was === null ? [] : closedGaps(was, now)),
  ({ was, now }) => (was === null ? [] : [...putTwice(was, now), ...partedFrom(was, now)]),
  ({ was, now }) => headAgain(was, now),
  (at) => fresh(at, fromWeb),
  (at) => fresh(at, halfTurned),
  (at) => fresh(at, bothTicked),
  (at) => fresh(at, daysTurnedIn),
  ({ was, now }) => numbersApart(was, now),
  lettersRunOn,
  lettersUnlike,
  ({ was, now }) => (was === null ? letterForPounds(now) : []),
  // A file whose bullets were typed before keeps its way.
  ({ was, now }) => (was !== null && typedBullets(was).length > 0 ? [] : typedBullets(now)),
  ({ was, now }) => (was === null ? [] : oddItems(was, now)),
  ({ was, now }) => labelGone("docx", was, now),
  cutRowFindings,
];

const lookups: Finder<BookLook> = ({ was, now }) => [...(was === null ? [] : [...lookupsBehind(was.model, now.model, cellsOn), ...sheetWordsBehind(was.model, now.model, cellsOn)]), ...linksNowhere(was?.model ?? null, now.model, cellsOn)];
export const BOOK_RULES: readonly Finder<BookLook>[] = [
  emptyFirst,
  notesSigned,
  notesTyped,
  groupedSheets,
  lostSentences,
  insideWordsInBook,
  stuttersInBook,
  linksApartInBook,
  unreadFormulas,
  wordsAsFormulas,
  tableColumns,
  unreadRules,
  unprefixed,
  besideFilter,
  circles,
  oneCells,
  firstAlone,
  fixedSpill,
  shortSums,
  plusTotals,
  shortRows,
  countedTwice,
  misread,
  putTwiceInBook,
  underTotal,
  farRows,
  typedSums,
  endsAbove,
  shortRules,
  rulesRowOff,
  coloursAmiss,
  choicesAmiss,
  oddFormulas,
  offRules,
  uncounted,
  rowsOff,
  lookups,
  filterBehind,
  looksBehind,
  stayedCells,
  listsShort,
  listsOpen,
  errorWords,
  unstyled,
  strayFaces,
  otherFaces,
  textFigures,
  daysAsWords,
  copiedSheets,
  nextSheetFindings,
  wholePercents,
  rawShares,
  rawDays,
  oddDates,
  minusForms,
  headMoney,
  plainNumbers,
  filledPlain,
  bareRows,
  newHidden,
  offRowsInBook,
  bareCols,
  plainTotals,
  lostBold,
  leftLooks,
  listOrderFindings,
  ({ was, now }) => noteBoxes(was, now, cellsOn),
  rowCounters,
  programWords,
  cutSince,
  strips,
  lowRows,
  frozenHigh,
  splitLabels,
  edgesOver,
  printed,
  smallHeads,
  unmarkedSheets,
  wordLooks,
  wrongDaysInBook,
  ({ was, now }) => labelGone("workbook", was?.doc ?? null, now.doc),
  lostInReading,
  typedTotals,
  longNumbers,
];

export const DECK_RULES: readonly Finder<DeckLook>[] = [
  insideWordsInDeck,
  stuttersInDeck,
  linksApartInDeck,
  narrowLayouts,
  scaledTwice,
  flatPlaces,
  twoMarks,
  letterHeads,
  deckCharts,
  chartFormats,
  chartColours,
  oneChart,
  chartMarks,
  chartAlts,
  drawnAlts,
  chartTold,
  chartNames,
  chartKeys,
  typedNumbers,
  tableCells,
  wordsLost,
  nextTold,
  slidesTwice,
  slidesLeft,
  deckMarkup,
  stretchedPictures,
  smallStartsInDeck,
  wrongDaysInDeck,
  offTotalsInDeck,
  newFoot,
  footsApart,
  footKeepsTitle,
  noTitles,
  offAnchor,
  apartInShow,
  ({ was, now }) => labelGone("pptx", was?.doc ?? null, now.doc),
  oldPreview,
];

export const PDF_RULES: readonly Finder<PdfLook>[] = [
  undrawnTicks,
  bareFonts,
  answeredBeside,
  pagesAskew,
  pageNumbers,
  setOverPage,
  tinyAnswers,
  numbersAsText,
  lostSigns,
  unprinted,
  inOneLayer,
  smallNotes,
  raggedAmounts,
  contentsApart,
  unlikeBeside,
  unshownParts,
  holesLeft,
  newFrames,
  insideWordsInPdf,
  stuttersInPdf,
  offTotalsInPdf,
  linksApartInPdf,
  notesMet,
  notesOnWords,
  notesTwice,
  notesOff,
  lostMinus,
  leftWords,
  dimWords,
  headless,
  linesCross,
  pagesSigned,
  wrongDaysInPdf,
  runningApart,
  joinedForms,
  oddAnswers,
];
