// What a program that calls ao gives and gets: a file's bytes, its lines and facts, edits, and what each edit changed,
// all plain data. First what every format has, then Word's own; the others' are in book, deck and pdf.

import type { RevisionKind } from "@agentic-office/contracts";
import type {
  BookChange,
  BookChanged,
  BookClash,
  BookCompared,
  BookEdit,
  BookFacts,
  BookJoined,
  BookLine,
  BookReading,
} from "./book/types.ts";
import type {
  DeckChange,
  DeckChanged,
  DeckClash,
  DeckCompared,
  DeckEdit,
  DeckFacts,
  DeckJoined,
  DeckLine,
  DeckReading,
} from "./deck/types.ts";
import type {
  PdfChange,
  PdfChanged,
  PdfClash,
  PdfCompared,
  PdfEdit,
  PdfFacts,
  PdfJoined,
  PdfLine,
  PdfReading,
} from "./pdf/types.ts";

/** Found from the bytes, whatever the file is called. It tells the answers of `read` and `change` apart. */
export type Format = "word" | "workbook" | "deck" | "pdf";

export type Line = WordLine | BookLine | DeckLine | PdfLine;
export type Facts = WordFacts | BookFacts | DeckFacts | PdfFacts;
export type Reading = WordReading | BookReading | DeckReading | PdfReading;
export type Edit = WordEdit | BookEdit | DeckEdit | PdfEdit;
export type Change = WordChange | BookChange | DeckChange | PdfChange;
export type Changed = WordChanged | BookChanged | DeckChanged | PdfChanged;
export type Compared = WordCompared | BookCompared | DeckCompared | PdfCompared;
export type Joined = WordJoined | BookJoined | DeckJoined | PdfJoined;
export type Clash = WordClash | BookClash | DeckClash | PdfClash;

/** What each line has, whatever the format. */
export interface LineBase {
  /** ao's name for it: the same at every read of the same file. */
  readonly line: string;
  readonly part: string;
  /** Its words as ao's folder writes them, which `change` takes back for the line and for a new one of its kind. */
  readonly text: string;
}

export interface ReadingBase {
  readonly ok: true;
  readonly format: Format;
  readonly lines: readonly LineBase[];
}

/** The edits by line, the same in a Word file and a workbook. */
export type LineEdit =
  /**
   * The line's new text, as a `Line` writes it; each further line of `text` is a new one after it. Words that a person
   * typed go through `plain`, or what they look like is read: "12. March" as an item, "5 * 3 * 2" as slanted.
   */
  | { readonly line: string; readonly text: string }
  /** New lines after a line of the file, one for each line of `text`. */
  | { readonly after: string; readonly text: string }
  /** The line goes; a table's own line takes its rows with it. */
  | { readonly remove: string };

/** What each change has, whatever the format. */
export interface ChangeBase {
  /**
   * What `join`'s `only` takes. It comes from what the change says and not from the call: `change`, and `compare` with
   * the two files in either order, give one change one id, days later too.
   */
  readonly id: string;
  readonly kind: string;
  /** Null for what is in none, as a style of a Word document. */
  readonly part: string | null;
  /** The line in the newer file; for a removed one, in the older. Null for what stands on none, as a style. */
  readonly line: string | null;
  /** The text in the older file; null for what was added. */
  readonly was: string | null;
  /** The text in the newer file; null for what was removed. */
  readonly now: string | null;
  /** The edit that asked for it, by its place in `edits`, from 0. Only `change` can say it. */
  readonly edit?: number;
  /**
   * No edit named it: it follows from another change, as the number in a reference or a formula's value does. Only
   * `change` can say it.
   */
  readonly followed?: true;
}
/** Left, top, width and height in points, from the top left corner of the slide or page. */
export type Box = readonly [x: number, y: number, width: number, height: number];

export interface ChangedBase {
  readonly ok: true;
  readonly format: Format;
  /** The file with the changes; the bytes given where nothing changed. */
  readonly file: Uint8Array;
  readonly changes: readonly ChangeBase[];
  readonly notes: readonly Note[];
  readonly refused: readonly Refusal[];
}

/** What two files differ in, whoever made one of the other: of a file `change` gave back, the changes it gave. */
export interface ComparedBase {
  readonly ok: true;
  readonly format: Format;
  readonly changes: readonly ChangeBase[];
  /** "written_anew": what the program that wrote the whole newer file did to nearly every line, which no person did. */
  readonly notes: readonly Note[];
}

/** Three versions of one document, all of one format. */
export interface Versions {
  /** The file that both others come from. */
  readonly base: Uint8Array;
  /** What somebody made of it, in any program: what they changed goes onto `now`. */
  readonly theirs: Uint8Array;
  /** The file it goes onto. All that `theirs` did not change stays in it as it is. */
  readonly now: Uint8Array;
}

export interface JoinOptions {
  /** Whose name the tracked changes carry. What `theirs` holds tracked comes over under its own authors. */
  readonly author: string;
  /**
   * Whether what `theirs` changed directly is tracked. Left out, it is where `now` tracks changes. What Word keeps no
   * tracked change of, as a style or a comment, comes over all the same, and a note, `not_tracked`, names it.
   */
  readonly tracked?: boolean;
  /**
   * Whose words stand where `theirs` and `now` both changed the same ones; `now`'s where it is left out. Words that one
   * side wrote in a line that the other took out stand in any case.
   */
  readonly prefer?: "now" | "theirs";
  /**
   * Only these changes, by the ids that `change` or `compare` gave them, whichever of the two was called the older. A
   * footnote comes or goes with its mark. One that cannot be alone, as a row of a table that came whole, does nothing,
   * and a note, `not_alone`, says which others to name with it.
   */
  readonly only?: readonly string[];
  /** The date the tracked changes carry; now where it is left out. */
  readonly date?: Date;
}

/** A place that `theirs` and `now` both changed, each its own way: what it says in each file, null where it is gone. */
export interface ClashBase {
  /** The change of `theirs`, as `compare(base, theirs)` names it. */
  readonly id: string;
  readonly part: string | null;
  /** The line in the file given back; null where it is on none. */
  readonly line: string | null;
  readonly base: string | null;
  readonly theirs: string | null;
  readonly now: string | null;
  readonly stands: "now" | "theirs";
}

export interface JoinedBase {
  readonly ok: true;
  readonly format: Format;
  /** `now` with what `theirs` changed; the bytes of `now` where nothing came over. */
  readonly file: Uint8Array;
  /** What came over: `compare(now, file)`. */
  readonly changes: readonly ChangeBase[];
  readonly clashes: readonly ClashBase[];
  /**
   * What a program that shows `theirs` has to change to show `file`: `compare(theirs, file)`, less what the program that
   * wrote `theirs` did all through it, which the note `written_anew` names. Empty: they read alike.
   */
  readonly differs: readonly ChangeBase[];
  readonly notes: readonly Note[];
}

/**
 * Which of some earlier versions a file was made from that came back from another program: `join`'s `base` for it. Told by
 * what stands in the files; for a PDF only where it still begins with that version's bytes.
 */
export interface Origin {
  readonly ok: true;
  readonly format: Format;
  /** Its place among them, from 0; null where it is none of theirs. */
  readonly index: number | null;
  /** No other of them would do as well. */
  readonly sure: boolean;
}

/** Why something is so: `code` for a program, `said` for a person or a model. */
export interface Reason {
  readonly code: string;
  readonly said: string;
}

/** Where a line stands in a Word document. */
export type Part = "body" | "header" | "footer" | "footnotes" | "endnotes";

/** A tracked change nobody has decided yet. */
export interface Pending {
  /** What an edit's `accept` or `reject` names. */
  readonly id: string;
  /** "insertion", "deletion", "para_mark_deletion", "row_insertion", "format" and so on. */
  readonly kind: RevisionKind;
  readonly author: string;
  /** As the file has it, "2026-05-04T09:00:00Z"; "" where it has none. */
  readonly date: string;
  /** The words it inserts or takes out; "" for one of no words. */
  readonly text: string;
  /** What a change of format changes, as "left → centered". */
  readonly what?: string;
}

/** A paragraph, a heading, a list item, a table's own line or one of its rows, or an object that stands alone. */
export interface WordLine extends LineBase {
  /**
   * The w14:paraId of its paragraph or row, as the file has it. Null where the file has none, counts them up from 1,
   * or gives one to two paragraphs.
   */
  readonly para: string | null;
  readonly part: Part;
  /** Its words as ao's folder writes them: "# " before a heading, "- " before an item, "| a | b |" for a row. */
  readonly text: string;
  readonly pending: readonly Pending[];
}

/** A section's pages, in points. */
export interface Section {
  /** The line that ends it; null for the last one, which ends with the document. */
  readonly line: string | null;
  readonly start: "nextPage" | "continuous" | "evenPage" | "oddPage" | "nextColumn";
  readonly width: number;
  readonly height: number;
  readonly margins: { readonly top: number; readonly right: number; readonly bottom: number; readonly left: number };
  readonly columns: number;
}

export interface WordFacts {
  /** Track Changes is on, or a lock has every edit tracked: `change` tracks its edits unless told not to. */
  readonly tracks: boolean;
  /** Word's Restrict Editing, where it is on: what it leaves a person to do. `change` writes all the same. */
  readonly locked: {
    readonly to: "readOnly" | "comments" | "forms" | "trackedChanges";
    /** Its owner left parts of the document open to everybody. */
    readonly open: boolean;
    readonly password: boolean;
  } | null;
  /** The file carries a digital signature, which any change breaks. */
  readonly signed: boolean;
  /** The language of its words, as "en-GB"; null where the file names none. */
  readonly language: string | null;
  readonly sections: readonly Section[];
}

export interface WordReading extends ReadingBase {
  readonly format: "word";
  readonly lines: readonly WordLine[];
  readonly facts: WordFacts;
}

/** `accept` and `reject` take the id of a pending change. */
export type WordEdit = LineEdit | { readonly accept: string } | { readonly reject: string };

export interface ReadOptions {
  /**
   * Only the lines of this part: of a Word file "body", "header" and so on, of a deck "notes", of a PDF "fields"; of a
   * workbook the lines about a sheet, "Hires", or about some of its cells, "Hires!A1:D20".
   */
  readonly part?: string;
  /** Of a deck: only the lines of this slide, by its number from 1. */
  readonly slide?: number;
  /** Of a PDF: only the lines of this page, by its number from 1. */
  readonly page?: number;
  /** Only the lines whose text holds these words, in small or capital letters. */
  readonly find?: string;
}

export interface ChangeOptions {
  /** Whose name the tracked changes, the comments and the marks on a PDF carry. */
  readonly author: string;
  /** Whether the edits are tracked. Left out, they are where the file tracks changes. */
  readonly tracked?: boolean;
  /** True: an edit that cannot be made refuses them all. False: the others are written, and it is in `refused`. */
  readonly allOrNothing?: boolean;
  /** Of a PDF: true lets an edit break the file's signatures. Left out, such an edit is refused. */
  readonly breakSignature?: boolean;
  /** False: what ao does for an agent beside its edits is done too, such as keeping a caption with its table. */
  readonly onlyAsked?: boolean;
  /** The date they carry; now where it is left out. */
  readonly now?: Date;
  /**
   * The country, as "DE", by whose habits a workbook reads words: "03.04.2027" and "1.234,50" in a line, and in what a
   * formula makes of them. Left out, they are read as in the United States.
   */
  readonly country?: string;
  /** The most milliseconds a workbook's formulas may take; those not reached by then are `empty`. */
  readonly limitMs?: number;
}

/**
 * One thing that is different between two files: of `change` between the file given and the one given back, of
 * `compare` between `old` and `now`.
 */
export interface WordChange extends ChangeBase {
  /**
   * What `accept` and `reject` take of a tracked change, in a later call on the file that holds it; of an accepted or a
   * rejected one, what they took. Null for a direct one.
   */
  readonly pending: string | null;
  /**
   * "format": the line shows the same words, and their look, a picture's size or where a link leads changed. "moved":
   * the line stands elsewhere, with the same words or others. "comment": a comment on the line; `was` and `now` are its
   * words. "pages": the paper, margins or columns of the section that the line ends. "style": a style's look.
   */
  readonly kind: "text" | "added" | "removed" | "moved" | "format" | "accepted" | "rejected" | "comment" | "pages" | "style";
  /** Null for a style. */
  readonly part: Part | null;
  readonly para: string | null;
  /** The line in the older file, and its paragraph there; null for an added one. */
  readonly oldLine: string | null;
  readonly oldPara: string | null;
  /** Of an added or a moved line, the line of the newer file that it stands after; null for the first of its part. */
  readonly after?: string | null;
  /** What changed where the two texts do not show it, as "12 pt before → 6 pt before". */
  readonly what?: string;
  /**
   * The w:id of each tracked change in the file that makes it; none for a direct one. A moved line's are those of both
   * places, and those of a whole table are on the table's own line as on its rows.
   */
  readonly revisions: readonly number[];
}

export interface Note extends Reason {
  /** "nothing_to_change": an edit that made no change. "not_tracked": a part of a tracked one that `reject` leaves. */
  readonly code: string;
  /** The line it is about, in the file given back, or null. */
  readonly line: string | null;
}

export interface Refusal extends Reason {
  /** The edit, by its place in `edits`, from 0; null where the file or the whole call is refused. */
  readonly edit: number | null;
}

export interface Refused {
  readonly ok: false;
  readonly refused: readonly Refusal[];
}

export interface WordChanged extends ChangedBase {
  readonly format: "word";
  readonly changes: readonly WordChange[];
}

export interface WordCompared extends ComparedBase {
  readonly format: "word";
  readonly changes: readonly WordChange[];
}

export interface WordClash extends ClashBase {
  readonly part: Part | null;
  readonly para: string | null;
}

export interface WordJoined extends JoinedBase {
  readonly format: "word";
  readonly changes: readonly WordChange[];
  readonly clashes: readonly WordClash[];
  readonly differs: readonly WordChange[];
}
