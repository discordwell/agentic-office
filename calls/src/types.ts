// What a program that calls ao gives and gets: a Word file's bytes, its lines and facts, edits by line, and what each
// edit changed, all plain data.

import type { RevisionKind } from "@agentic-office/contracts";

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

/** What somebody answered to a comment. */
export interface Answer {
  /** What an edit's `reword` or `remove` names. */
  readonly id: string;
  readonly author: string;
  /** As the file has it, "2026-05-04T09:00:00Z"; "" where it has none. */
  readonly date: string;
  /** Its plain words, a paragraph or a line of it on each line. */
  readonly text: string;
}

/** A comment beside the text, on the line its words begin on. Word tracks no change of one. */
export interface Comment extends Answer {
  /** What an edit's `answer`, `settle`, `reopen`, `reword` or `remove` names: the same at every read of the same file. */
  readonly id: string;
  /** The words it stands on, "" where it stands on none; those of further lines each after a line's end. */
  readonly on: string;
  /** Word's "Resolve". Its answers are settled with it. */
  readonly settled: boolean;
  /** In the order they were given. */
  readonly answers: readonly Answer[];
}

/** A field of a form on a line: a content control, or an older form field. */
export interface Field {
  /** What an edit's `field` names: the same at every read of the same file, and in the file given back. */
  readonly id: string;
  /** What its maker called it: its title, else its tag or an older field's bookmark; "" for none. */
  readonly name: string;
  /** The tag a program finds it by, or an older field's bookmark; "" for none. */
  readonly tag: string;
  readonly kind: "words" | "choice" | "tick" | "date" | "number" | "picture";
  /**
   * What it holds, as the page shows it, a paragraph or a line of it on each line; whether a tick is set; null for a
   * picture. "" where it is empty or shows its hint.
   */
  readonly value: string | boolean | null;
  /** The words it shows because nobody has filled it in, as "Click here to enter text."; null where it shows none. */
  readonly hint: string | null;
  /** What a choice takes. With `other`, other words too. */
  readonly choices?: readonly string[];
  readonly other?: true;
  /** How it writes a date or a number: "d MMMM yyyy", "#.##0,00". */
  readonly pattern?: string;
  /** A date's day, "2027-03-02". */
  readonly day?: string;
  /** The most characters it takes. */
  readonly longest?: number;
  /** False: it takes no value here, as one its maker locked or one Word works out. */
  readonly open: boolean;
}

/** A paragraph, a heading, a list item, a table's own line or one of its rows, or an object that stands alone. */
export interface Line {
  /** ao's name for it: the same at every read of the same file. */
  readonly line: string;
  /**
   * The w14:paraId of its paragraph or row, as the file has it. Null where the file has none, counts them up from 1,
   * or gives one to two paragraphs.
   */
  readonly para: string | null;
  readonly part: Part;
  /** Its words as ao's folder writes them: "# " before a heading, "- " before an item, "| a | b |" for a row. */
  readonly text: string;
  readonly pending: readonly Pending[];
  readonly comments: readonly Comment[];
  /** The fields its text shows, in their order, also those in a text box or a control that is one line. */
  readonly fields: readonly Field[];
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

export interface Facts {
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

export interface Reading {
  readonly ok: true;
  readonly lines: readonly Line[];
  readonly facts: Facts;
}

export type Edit =
  /**
   * The line's new text, as a `Line` writes it; each further line of `text` is a new one after it. Plain words that
   * would read as notation take a backslash: `12\. March is a Friday.`, `\- 5 °C`, `\# 4`, `\*`.
   */
  | { readonly line: string; readonly text: string }
  /** New lines after a line of the file, one for each line of `text`. */
  | { readonly after: string; readonly text: string }
  /**
   * The line goes; a table's own line takes its rows with it. Or the comment of this id goes with its answers, or one
   * answer alone.
   */
  | { readonly remove: string }
  | { readonly accept: string }
  | { readonly reject: string }
  /**
   * A new comment on a line, of a table's row on its first cell with words, or on the words `on` of it as the call's
   * other edits leave it: the `nth` of them, from 1, where the line holds them more than once. A comment's text is plain words, no notation.
   */
  | { readonly comment: string; readonly text: string; readonly on?: string; readonly nth?: number }
  /** An answer to the comment of this id. */
  | { readonly answer: string; readonly text: string }
  | { readonly settle: string }
  /** A settled comment is open again. */
  | { readonly reopen: string }
  /** Other words for a comment or an answer of the call's own author. */
  | { readonly reword: string; readonly text: string }
  /**
   * The field of this id takes a value for its kind: words, one of its choices, true or false for a tick, a number, or
   * a date as "2027-03-02" or in words, which the field writes in its own pattern. "" empties it.
   */
  | { readonly field: string; readonly value: string | number | boolean };

export interface ReadOptions {
  /** Only the lines of this part. */
  readonly part?: Part;
  /** Only the lines whose text holds these words, in small or capital letters. */
  readonly find?: string;
}

export interface ChangeOptions {
  /** Whose name the tracked changes carry. */
  readonly author: string;
  /** Whether the edits are tracked. Left out, they are where the file tracks changes. */
  readonly tracked?: boolean;
  /** True: an edit that cannot be made refuses them all. False: the others are written, and it is in `refused`. */
  readonly allOrNothing?: boolean;
  /** False: what ao does for an agent beside its edits is done too, such as keeping a caption with its table. */
  readonly onlyAsked?: boolean;
  /** The date the tracked changes carry; now where it is left out. */
  readonly now?: Date;
}

export type Change = LineChange | CommentChange;

interface AnyChange {
  /** For a tracked change what `accept` and `reject` take, in a later call on the file given back. */
  readonly id: string;
  readonly part: Part;
  /** The line in the file given back; for a removed one, in the file given. */
  readonly line: string;
  readonly para: string | null;
  /** The text in the file given; null for what is new. */
  readonly was: string | null;
  /** The text in the file given back; null for what is gone. */
  readonly now: string | null;
  /**
   * The w:id of each tracked change in the file that makes it; none for a direct one and for a comment's. A moved
   * line's are on both its lines, and those of a whole table on the table's own line as on its rows.
   */
  readonly revisions: readonly number[];
  /** The edit that asked for it, by its place in `edits`, from 0. */
  readonly edit?: number;
  /** No edit named it: the change follows from another one, as the number in a reference does. */
  readonly followed?: true;
}

/** A line that reads or looks otherwise: `was` and `now` are its text. */
export interface LineChange extends AnyChange {
  /** "format": the line shows the same words, and their look or where a link leads changed. */
  readonly kind: "text" | "added" | "removed" | "format" | "accepted" | "rejected";
}

/** A comment or an answer on a line: `was` and `now` are its words. One that goes with its line has `followed`. */
export interface CommentChange extends AnyChange {
  readonly kind: "commented" | "answered" | "settled" | "reopened" | "reworded" | "uncommented";
  /** Its id in the file given back; for one that is gone, in the file given. */
  readonly comment: string;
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

export interface Changed {
  readonly ok: true;
  /** The file with the changes; the bytes given where nothing changed. */
  readonly file: Uint8Array;
  readonly changes: readonly Change[];
  readonly notes: readonly Note[];
  readonly refused: readonly Refusal[];
}
