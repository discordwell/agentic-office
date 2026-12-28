// The core, the ./core subpath: pure functions, bytes and values in, bytes and values out.
export * from "./opc/index.ts";
export * from "./xml/index.ts";
export * from "./wml/index.ts";
export * from "./styles/index.ts";
export * from "./revisions/read/index.ts";
export * from "./anchors/index.ts";
export * from "./projection/index.ts";
export * from "./revisions/write/index.ts";
export * from "./revisions/registry/index.ts";
export * from "./ops/index.ts";
export * from "./guard/index.ts";
export * from "./replay/index.ts";
export * from "./rebase/index.ts";
export * from "./compare/index.ts";
export * from "./onto/index.ts";
export { joinedText, stretchesOf, wordsOf, type Span, type Stretch, type TextClash, type Word } from "./threeway/index.ts";
export * from "./bring/index.ts";
export * from "./checks/index.ts";
export * from "./card/index.ts";
export { keptBy, keptByRun, keptWith, placesByRun, sameAsBefore } from "./kept.ts";
export { struckRanges, underComments } from "./comments/index.ts";
export { titleOfSlide, titleText } from "./deck-refs/app-props.ts";
export {
  contentsBehind,
  contentsMissed,
  contentsCollect,
  contentsRebuilt,
  contentsLists,
  contentsSettled,
  contentsShow,
  contentsShown,
  contentsUnlisted,
  entriesUnpaged,
  keptContents,
  type ContentsShown,
} from "./contents/entries.ts";
export { contentsHeld, heldSteps } from "./contents/held.ts";
export { inOrder } from "./contents/kept-pages.ts";
export { provenNumbers } from "./contents/pages.ts";
export { typedBeside } from "./ops/caption-typed.ts";
export { docxStarter } from "./starters/docx.ts";
export { dateNames, dateOf, type DateNames } from "./constructs/date.ts";
export { tieOf } from "./fields/data.ts";
export { fieldsOf, formFields, formSections, heldFor, nthOf, numberOf, numberShown, type FieldKind, type FormField, type FormSection, type SectionItem, type SectionShut, type Shut } from "./fields/index.ts";
export { LANGUAGES, languageOfProse, languageOfWords, leansTo, SMALL_WORDS, smallWordHits } from "./starters/language.ts";
export { otherScript, paperOfLanguage } from "./starters/paper.ts";
export { pptxStarter } from "./starters/pptx.ts";
export { deckInLanguage, inOwnLanguage, tellsLanguage, type SpokenDeck } from "./deck-ops/look/in-language.ts";
export { docxLike, type MadeLike } from "./starters/like.ts";
export { pptxLike, type MadeLikeDeck } from "./starters/deck-like.ts";
export { askedAt, type Asked, type AskedBy } from "./cut/asked.ts";
export { noteRound } from "./cut/units.ts";
export type { Along } from "./cut/reached.ts";
export { cutDocument, cutSteps, type CutOutcome, type CutPlace } from "./cut/cut.ts";
export { cutThin, thinSteps } from "./cut/thin.ts";
export { foundIn, type LineBeside } from "./cut/found.ts";
export type { Renamed } from "./cut/carry.ts";
export { blankOf, withLine, withoutLine, withoutLines } from "./cut/emptied.ts";
export { brokenMarks, onNothing, withoutLeftRanges, type Broken } from "./cut/comments.ts";
export { commentsIn } from "./cut/halves.ts";
export { withLists } from "./cut/known-lists.ts";
export { pasteCut, type PasteOutcome, type Standing } from "./cut/paste.ts";
export { joinDocuments, type Behind, type JoinFile, type JoinOutcome } from "./join/index.ts";
export { xlsxStarter } from "./starters/xlsx.ts";
export { picturesOf } from "./constructs/alt.ts";
export { chartPartOf } from "./constructs/chart.ts";
export { bookRecorded, recordedFile, wordRecorded } from "./own-record.ts";
export { allStay, besideOf, chartShown, figuresKept, figuresSource, formulasRead, hiddenNames, pointsByX, readChart, standsFor, type Beside, type ChartRead } from "./charts/index.ts";
export { pictureFile, type NoPicture } from "./pictures/file.ts";
export { increasing } from "./compare/align.ts";
export { sheetWithNew } from "./constructs/new-style.ts";
export { restyledSheet } from "./ops/format-paragraph.ts";
export { withStyle } from "./ops/first-use.ts";
export { lackedStyle } from "./ops/fresh-styles.ts";
export { builtinNamed } from "./styles/builtins.ts";
export * from "./places/index.ts";
export { authored } from "./opc/authored.ts";
export { BEHIND_SAID, plainPackage } from "./join/stays.ts";
export { PartPlan } from "./deck-write/parts.ts";
export { decideWhole, numbered } from "./revisions/write/whole.ts";
