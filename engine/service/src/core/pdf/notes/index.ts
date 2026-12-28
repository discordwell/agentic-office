// core/pdf/notes: pdf.annotate's items as note ops, the sticky notes and popups the turn's one update writes beside
// its fills, and what a turn did to the notes as its base and its draft read.
export { inkSaid, noteChanges, type NoteChange } from "./changes.ts";
export { fitsKept, foldedOurs, reachable, wholeOf } from "./history.ts";
export { PLAIN_INK } from "./inks.ts";
export { isNoteOp } from "./marks.ts";
export { BESIDE } from "./place.ts";
export { unprintable } from "./printed.ts";
export { quoted, type Hit } from "./quotes.ts";
export { stampRefused } from "../stamp/resolve.ts";
export { resolveNotes, type NotesResolved } from "./resolve.ts";
export {
  buildNotes,
  pdfDate,
  type MarkSaid,
  type NoteOp,
  type NotesBuilt,
  type NoteStep,
} from "./write.ts";
