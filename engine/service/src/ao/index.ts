// @agentic-office/service/ao: the agentic office's files that use no Node. They sit in the service, not the runtime,
// because they read the core's subpaths, which the runtime does not import. This entry holds the receipt and its
// words, the save's progress, tracked changes, line merges and citation markers. Each format's own files are the
// ./ao/deck, ./ao/pdf and ./ao/xlsx subpaths.
export { and } from "./and.ts";
export { asideTyped } from "./aside-typed.ts";
export { bringReceipt, takeReceipt, type Brought } from "./bring.ts";
export { citedIn, withCites, type Cite, type CiteOutcome } from "./cited.ts";
export {
  contentsBefore,
  contentsNamed,
  contentsUnpaged,
  updateContents,
  type ContentsBefore,
  type ContentsNamed,
  type ContentsOutcome,
  type Unchecked,
} from "./contents.ts";
export { citesIn, type CiteMarker, type CitesRead, type KeptMarkers } from "./cites.ts";
export { LOOKS_SAID } from "./chart-looks-said.ts";
export { drawnLines } from "./drawn.ts";
export { emptyMarksOut, emptySaid } from "./empty-marks.ts";
export { wordGiven, wordSections, type WordSection } from "./given.ts";
export { contentsByHand } from "./contents-by-hand.ts";
export { handHeadings } from "./hand-heading.ts";
export { marksIn, signsRead, signsSaid, type SignForm, type SignRead } from "./html-signs.ts";
export { headerLinesPlaced } from "./header-lines.ts";
export { staleEquations } from "./stale-equations.ts";
export {
  bookPlaces,
  deckPlaces,
  decimalsOf,
  figuresIn,
  worthOf,
  isCleanCopy,
  shareAWord,
  telling,
  leftIn,
  toFillIn,
  MOST_LEFT,
  movedPlaces,
  pairedPlaces,
  pagePlaces,
  pdfPlaces,
  printedPlaces,
  type FileNames,
  type NewName,
  soughtUntrue,
  strayLine,
  unseenPlaces,
  untrueIn,
  untrueLines,
  wordPlaces,
  wrongSumsLine,
  wrongInNew,
  wrongWritten,
  type Book,
  type PdfWords,
  type Place,
  type SlideFile,
  type Untrue,
} from "./stale/index.ts";
export { DAY_NAMES } from "./stale/dates.ts";
export { staleBoxes } from "./stale-boxes.ts";
export { staleHeaders } from "./stale-headers.ts";
export { staleProperties } from "./stale-properties.ts";
export { lineNumbers, mergeFiles, mergeLines, type LostIn } from "./merge.ts";
export { trackedOutside, type Outside } from "./outside.ts";
export { linesNow } from "./lines-now.ts";
export { changedLines, doing, heard, LONG_SAVE_LINES, mostTaken, progress } from "./progress.ts";
export { leftOut, writtenSo } from "./held-lines.ts";
export { ownPending } from "./own-pending.ts";
export { leftPointingIn, pointless } from "./pointless.ts";
export { recounted } from "./count-lines.ts";
export { aoReceipt, NONE_NEEDED, problemText, provenBut, uncheckedLines } from "./receipt.ts";
export { signedSaid } from "./signed.ts";
export { fileTracks, holdsRevisions, insertionsOf, protectedSaid, reviewCount, trackingSaid, tracksChanges, type ReviewCount } from "./track.ts";
export { shownEditing } from "../folder/docx/render/protection.ts";
export { wordsOutside, wordsShown, type Held } from "./unseen.ts";
export { linesSaid, rowsSaid, rowsTyped, type Form, type TypedRows } from "./typed-rows.ts";
export { LEFT_OVER } from "./words.ts";
