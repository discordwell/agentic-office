// What a program that calls ao gives and gets: a file's bytes, its lines and facts, edits by line, and what each edit
// changed, all plain data. What holds for every format and Word's own stand here, a deck's own in deck/types.ts,
// a PDF's in pdf/types.ts.

import type { RevisionKind } from "@agentic-office/contracts";
import type { DeckChange, DeckEdit, DeckFacts, DeckLine, DeckReading } from "./deck/types.ts";
import type { PdfChange, PdfChanged, PdfEdit, PdfFacts, PdfLine, PdfReading } from "./pdf/types.ts";

/** Found from the bytes, whatever the file is called. */
export type Format = "word" | "deck" | "pdf";

/** What each line has, whatever the format. */
export interface LineBase {
  /** ao's name for it: the same at every read of the same file. */
  readonly line: string;
  readonly part: string;
  /** Its words as ao's folder writes them, which `change` takes back for the line and for a new one of its kind. */
  readonly text: string;
}
/** What each change has, whatever the format. */
export interface ChangeBase {
  readonly id: string;
  readonly kind: string;
  readonly part: string;
  /** The line in the file given back; for a removed one, in the file given. */
  readonly line: string;
  /** The line's text in the file given; null for an added one. */
  readonly was: string | null;
  /** Its text in the file given back; null for a removed one. */
  readonly now: string | null;
  /** The edit that asked for it, by its place in `edits`, from 0. */
  readonly edit?: number;
  /** No edit named this line: the change follows from another one, as the number in a reference does. */
  readonly followed?: true;
}
/** Left, top, width and height in points, from the top left corner of the slide or page. */
export type Box = readonly [x: number, y: number, width: number, height: number];

export type Line = WordLine | DeckLine | PdfLine;
export type Facts = WordFacts | DeckFacts | PdfFacts;
export type Reading = WordReading | DeckReading | PdfReading;
export type Edit = WordEdit | DeckEdit | PdfEdit;
export type Change = WordChange | DeckChange | PdfChange;

/** Where a line stands in the document. */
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

export interface WordReading {
  readonly ok: true;
  readonly format: "word";
  readonly lines: readonly WordLine[];
  readonly facts: WordFacts;
}

export type WordEdit =
  /**
   * The line's new text, as a `Line` writes it; each further line of `text` is a new one after it. Plain words that
   * would read as notation take a backslash: `12\. March is a Friday.`, `\- 5 °C`, `\# 4`, `\*`.
   */
  | { readonly line: string; readonly text: string }
  /** New lines after a line of the file, one for each line of `text`. */
  | { readonly after: string; readonly text: string }
  /** The line goes; a table's own line takes its rows with it. */
  | { readonly remove: string }
  | { readonly accept: string }
  | { readonly reject: string };

export interface ReadOptions {
  /** Only the lines of this part. */
  readonly part?: Line["part"];
  /** Of a deck: only the lines of this slide, by its number from 1. */
  readonly slide?: number;
  /** Of a PDF: only the lines of this page, by its number from 1. */
  readonly page?: number;
  /** Only the lines whose text holds these words, in small or capital letters. */
  readonly find?: string;
}

export interface ChangeOptions {
  /** Whose name the tracked changes carry, and the marks put on a PDF. */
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
}

export interface WordChange extends ChangeBase {
  /** For a tracked change what `accept` and `reject` take, in a later call on the file given back. */
  readonly id: string;
  /** "format": the line shows the same words, and their look or where a link leads changed. */
  readonly kind: "text" | "added" | "removed" | "format" | "accepted" | "rejected";
  readonly part: Part;
  readonly para: string | null;
  /**
   * The w:id of each tracked change in the file that makes it; none for a direct one. A moved line's are on both its
   * lines, and those of a whole table on the table's own line as on its rows.
   */
  readonly revisions: readonly number[];
}

export interface Note {
  /** "nothing_to_change": an edit that made no change. "not_tracked": a part of a tracked one that `reject` leaves. */
  readonly code: string;
  /** The line it is about, in the file given back, or null. */
  readonly line: string | null;
  readonly said: string;
}

export interface Refusal {
  /** The edit, by its place in `edits`, from 0; null where the file or the whole call is refused. */
  readonly edit: number | null;
  readonly code: string;
  readonly said: string;
}

export interface Refused {
  readonly ok: false;
  readonly refused: readonly Refusal[];
}

/** `format`: found from the bytes given. */
export type Changed = ChangedAs<"word", WordChange> | ChangedAs<"deck", DeckChange> | PdfChanged;

export interface ChangedAs<F extends Format, C extends ChangeBase> {
  readonly ok: true;
  readonly format: F;
  /** The file with the changes; the bytes given where nothing changed. */
  readonly file: Uint8Array;
  readonly changes: readonly C[];
  readonly notes: readonly Note[];
  readonly refused: readonly Refusal[];
}
