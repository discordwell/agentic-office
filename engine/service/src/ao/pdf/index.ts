// @agentic-office/service/ao/pdf: a PDF's folder files read and compared, with no Node.
export { notesBrought } from "./bring.ts";
export { fieldsDiff, notesDiff, type Fill, type NoteChange, type Problem } from "./diff.ts";
export { fieldEntry, fieldsFile, lineOf, manyLines, wireValue, type FieldEntry } from "./fields.ts";
export { pdfGuide } from "./guide.ts";
export { newNote } from "./new-note.ts";
export { notesFile, noteWhere, printedMarkWhy, type MarkAdvice, type NoteEntry, type PrintedMark } from "./notes.ts";
export { LOOK_PX } from "./marks-look.ts";
export { pageList, stampEntries, type LaidStamps, type StampEntry } from "./stamps.ts";
export { lineNamed, reasonWords, type SentKey } from "./refusals.ts";
export {
  finding,
  inkIn,
  isFull,
  looksClose,
  pageFile,
  pageOrderFile,
  pageWords,
  type Brought,
  type Ink,
  type PageEntry,
  type PageInk,
} from "./pages.ts";
export {
  namedFiles,
  namedKey,
  pageOrderDiff,
  type ListedLine,
  type Named,
  type PageOrder,
  type PageProblem,
  type SourceRead,
} from "./page-lines.ts";
export { turnOf } from "./page-turns.ts";
export { runningSaid } from "./running.ts";
export { asItWas, newLineOf, newNow, newRuns, newWhy } from "./new-lines.ts";
export { missedSeen, unshownFix, unshownSeen } from "./unshown-words.ts";
export { pageWordsDiff, wordsEditable, wordsNow, wordsWhy, type FreshLine, type PageWordsDiff, type WordsLine, type WordsProblem } from "./words.ts";
