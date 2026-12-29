// What a program that calls ao gives and gets: a file's bytes, its lines and facts, edits, and what each edit changed,
// all plain data. First what every format has, then Word's own; the others' are in book, deck and pdf.

import type { RevisionKind } from "@agentic-office/contracts";
import type { Chart, Head, ObjectEdit, Picture, Style } from "./objects/types.ts";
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

export type * from "./objects/types.ts";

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
  /** Left out where there is none, and in a PDF. */
  readonly hints?: readonly Hint[];
}

/**
 * What a reader comes to see of a line only by pointing at something, clicking it or having it read out: "link", what a link
 * says under the mouse; "alt", the alternative text of a table in a Word file or of a box in a workbook, and "alt_title",
 * the title beside any; "cell", what a cell asks for, or says to whoever types something else. `change` leaves them as
 * they are.
 */
export interface Hint {
  readonly what: "link" | "alt" | "alt_title" | "cell";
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

/** A line that both files have, and its names in the older and in the newer one. */
export interface Renamed {
  readonly from: string;
  readonly to: string;
}

export interface ChangedBase {
  readonly ok: true;
  readonly format: Format;
  /** The file with the changes; the bytes given where nothing changed. */
  readonly file: Uint8Array;
  readonly changes: readonly ChangeBase[];
  /**
   * The lines that `file` calls otherwise than the file given, changed or not: whoever has read a line goes on with it by
   * its name in `to`. All at once: a name can have gone from one line to another. A format whose lines have kept
   * their names can leave it out.
   */
  readonly renamed?: readonly Renamed[];
  readonly notes: readonly Note[];
  readonly refused: readonly Refusal[];
}

/** What two files differ in, whoever made one of the other: of a file `change` gave back, the changes it gave. */
export interface ComparedBase {
  readonly ok: true;
  readonly format: Format;
  readonly changes: readonly ChangeBase[];
  /** The lines that the newer file calls otherwise than the older one, as `change` tells them. */
  readonly renamed?: readonly Renamed[];
  /** "written_anew": what the program that wrote the whole newer file did to nearly every line, which no person did. */
  readonly notes: readonly Note[];
}

/** What every call takes beside its own. */
export interface CallOptions {
  /**
   * Stops the call: aborted before the answer is there, it is refused with the code "stopped", at once, and nothing of it
   * is kept. A call lets the program's event loop turn while it works, so that a signal can come.
   */
  readonly signal?: AbortSignal;
}

/** What `cut` takes beside the file and the lines. */
export interface CutOptions extends CallOptions {
  /**
   * Styles that the small file has though none of its lines does, by the names a person sees or by their ids, or all of the
   * long file: an editor can then give them to a line, and `join` leaves the line with the style.
   */
  readonly styles?: "all" | readonly string[];
  /**
   * The paragraph of the body before the first line, and the one after the last, are in the small file too, marked `shown` in
   * `places`. So an editor can take a line out of a cut of one, where a Word file without them would keep an empty one.
   */
  readonly beside?: boolean;
}

export interface CompareOptions extends CallOptions {
  /** The country, as "DE", as whose Excel shows a workbook's cells in `held` and `holds`. Left out, as in the United States. */
  readonly country?: string;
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

export interface JoinOptions extends CallOptions {
  /** Whose name the tracked changes carry. What `theirs` holds tracked comes over under its own authors. */
  readonly author: string;
  /**
   * Whether what `theirs` changed directly is tracked. Left out, it is where `now` tracks changes. What Word keeps no
   * tracked change of, as a style or a comment, comes over all the same, and a note, `not_tracked`, names it.
   */
  readonly tracked?: boolean;
  /**
   * Whose words stand where `theirs` and `now` both changed the same ones, or words near each other; `now`'s where it
   * is left out. Words that one side wrote in a line that the other took out stand in any case.
   */
  readonly prefer?: "now" | "theirs";
  /**
   * Only these changes, by the ids that `change` or `compare` gave them, whichever of the two was called the older. A
   * footnote comes or goes with its mark. One that cannot be alone, as a row of a table that came whole or one half of a
   * line parted with Enter, does nothing, and a note, `not_alone`, says which others to name with it.
   */
  readonly only?: readonly string[];
  /** The date the tracked changes carry, and the day by which a workbook's formulas count TODAY; now where it is left out. */
  readonly now?: Date;
  /** Whose Excel a workbook's formulas are worked out for, and whose shows its cells, as in `change`. */
  readonly country?: string;
  readonly timeZone?: string;
  /** The most a workbook's formulas may take that read changes of both sides, as in `change`: 20,000 where it is left out. */
  readonly limitMs?: number;
  /**
   * Of a PDF: words that nothing of `theirs` may bring over, as those that were blacked out of `now`. A note, `kept_out`,
   * tells of each change that did not come over for them, and the texts of the answer have "…" where they would stand.
   */
  readonly never?: { readonly words: readonly string[] };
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
  /** The lines that `file` calls otherwise than `now`, as `change` tells them. */
  readonly renamed?: readonly Renamed[];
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
 * what stands in the files.
 */
export interface Origin {
  readonly ok: true;
  readonly format: Format;
  /** Its place among them, from 0, and the last of `alike` where that names several; null where it is none of theirs. */
  readonly index: number | null;
  /** No other of them would do as well. */
  readonly sure: boolean;
  /**
   * The places of all that would do as well, `index` among them, from the first on. Where these are several, `compare` of
   * each with the file may show which it is: what stands in the files does not tell.
   */
  readonly alike: readonly number[];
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
  /** What an edit's `field` names: the same at every read of the same file. */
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
  /**
   * What the file keeps its value in beside the text, as "the file's title" or "<Tenant> in customXml/item1.xml". A new
   * value goes there, and into every field tied to the same.
   */
  readonly tied?: string;
  /** The words the text shows still where that holds another value, which Word puts in their place as it opens the file. */
  readonly shows?: string;
  /** False: it takes no value here, as one its maker locked or one Word works out. */
  readonly open: boolean;
}

/** A paragraph, a heading, a list item, a table's own line or one of its rows, or an object that stands alone. */
export interface WordLine extends LineBase {
  /**
   * The w14:paraId of its paragraph or row, as the file has it. Null where the file has none, counts them up from 1,
   * or gives one to two paragraphs.
   */
  readonly para: string | null;
  readonly part: Part;
  /** The XML part of the package it stands in, as "/word/document.xml": a file can have several headers. */
  readonly partName: string;
  /**
   * The number of its paragraph among the `w:p` elements of that part, from 0, in the order of the XML: those in cells,
   * controls and text boxes count, and those in a text box's `mc:Fallback`. Of a row, a table and a control, that of the
   * first paragraph in it. It names the place where `para` is null.
   */
  readonly at: number;
  /** Its words as ao's folder writes them: "# " before a heading, "- " before an item, "| a | b |" for a row. */
  readonly text: string;
  /**
   * The number that Word shows before it while the tracked changes are open, where that is another than the one in
   * `text`: Word counts a clause that is struck until its change is accepted. `text` has the number it will have then.
   */
  readonly numberNow?: string;
  /** The name of its paragraph's style, as Word shows it; null for a table, a row and an object. */
  readonly style: string | null;
  readonly pending: readonly Pending[];
  readonly comments: readonly Comment[];
  /** The fields its text shows, in their order, also those in a text box or a control that is one line. */
  readonly fields: readonly Field[];
  readonly pictures: readonly Picture[];
  readonly charts: readonly Chart[];
  /**
   * It waits to go: a tracked change strikes it to its end, takes it elsewhere, or strikes the sign of the note it is in, and
   * `pending` says whose. `text` and `line` are what they were before that. Only with `struck` in the options of `read`, and left out of every other line.
   */
  readonly struck?: true;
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
  /** The number its first page shows; null where its numbers go on from the section before's. */
  readonly numbersFrom: number | null;
  readonly heads: readonly Head[];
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
  /** It holds macros, which stay as they are. */
  readonly macros: boolean;
  /** The language of its words, as "en-GB"; null where the file names none. */
  readonly language: string | null;
  readonly sections: readonly Section[];
  /** The paragraph styles that the file's paragraphs have, the most used first. */
  readonly styles: readonly Style[];
  /** The parts of a form that stand once for each thing they list. */
  readonly repeats: readonly Repeat[];
  /** What is still to be filled in, by its name and its mark. */
  readonly places: readonly OpenPlace[];
}

/**
 * A place to fill in that nobody has filled: a field of a form that holds nothing, a merge field, or a mark that people
 * type, as "[Client]", "«Client»", "<<Client>>", "{{Client}}", "{Client}" or a row of dots.
 */
export interface OpenPlace {
  /** The words in its brackets, what its maker called a field, or the words before a row of dots; "" for none. */
  readonly name: string;
  readonly place: "field" | "merge" | "typed";
  /** It as it stands: "[Client]", a field's hint, "……". */
  readonly mark: string;
  /** False: words in brackets that read as an editor's, "[sic]", or as a clause that somebody may choose, and words between « and », which may be a quotation. */
  readonly sure: boolean;
  readonly count: number;
  /** The lines it stands on, as `read` names them. */
  readonly lines: readonly string[];
  /** False: no `{ place, value }` fills it, as in a field its maker locked, a control kept as it is or what a field shows. */
  readonly open: boolean;
  /** Of fields: their ids, which `{ field, value }` takes. */
  readonly fields?: readonly string[];
}

/** A part of a form that stands once for each thing it lists, as a table's row for each boat: Word's repeating section. */
export interface Repeat {
  readonly id: string;
  /** What its maker called it: its title, else its tag; "" for none. */
  readonly name: string;
  readonly tag: string;
  /** From the top: what `itemAfter` and `removeItem` name, the lines that show each, and the ids of its fields. */
  readonly items: readonly { readonly id: string; readonly lines: readonly string[]; readonly fields: readonly string[] }[];
  /** False: it takes no new item here and loses none, as one its maker locked or one whose items the file keeps elsewhere. */
  readonly open: boolean;
}

export interface WordReading extends ReadingBase {
  readonly format: "word";
  readonly lines: readonly WordLine[];
  readonly facts: WordFacts;
}

/**
 * Words that stand in one place of the file, or of its `part`, become others; the rest of their line stays, and the new
 * words look as those they replace. `find` is given as a reader sees the words, or as a line writes them. It is the words
 * whole: "rent" is not found in "current" where it also stands alone. `text` is in the notation of a line's text, and ""
 * takes the words out. Several such edits may be of one line.
 */
export interface FindEdit {
  readonly find: string;
  readonly text: string;
  readonly part?: Part;
}

/** `remove` takes the id of a comment too, which goes with its answers, or of one answer alone. */
export type WordEdit =
  | LineEdit
  | FindEdit
  /**
   * The line goes after another of its part of the document, or for null before all of them: a paragraph, an item, a row
   * after a row or, as the first, after the table's own line, and a table with its rows. Others may go after it in turn.
   */
  | { readonly move: string; readonly after: string | null }
  /** The id of a pending change. */
  | { readonly accept: string }
  | { readonly reject: string }
  /**
   * A new comment on a line, of a table's row on its first cell with words, or on the words `on` of it as the call's
   * other edits leave it: the `nth` of them, from 1, where the line holds them more than once. A comment's text is plain
   * words, no notation.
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
   * A new column of the table of this line, its own or one of its rows: right after the `column`th, from 0 for the first
   * place, as a row's line counts them, a ⟨merged⟩ cell among them. `values`: for each row from the top the plain words
   * of its cell; null for a row that takes none, as one whose joined cell reaches over that place and grows with it.
   * Both go by the table as the file given has it; a row that the same call puts in gets an empty cell.
   */
  | { readonly columnAfter: string; readonly column: number; readonly values: readonly (string | null)[] }
  /** The `column`th column goes, from 1; a joined cell that reaches over it gets narrower. */
  | { readonly removeColumn: string; readonly column: number }
  /**
   * Every open place of this name (`facts.places`), whatever its brackets, takes the value in the look of its mark; those
   * of one mark alone where `place` is that mark, "[Client]", and those of one line where `line` names it. `nth` picks
   * one of all these, from 1 in the order of the file, as the second of three "[●]". A row of dots without a name goes by
   * its mark, "____". A number and a day, `{ date: "2027-03-02" }`, are written as the document writes them, in a merge
   * field as its switches say, and in a field as `{ field, value }` has it.
   */
  | { readonly place: string; readonly value: string | number | boolean | { readonly date: string }; readonly line?: string; readonly nth?: number }
  /**
   * A new item of a repeating section right after the one of this id (`facts.repeats`), which it is like, its fields
   * empty but for `values`, by their names, each a value as `{ field, value }` takes it.
   */
  | { readonly itemAfter: string; readonly values?: Readonly<Record<string, string | number | boolean>> }
  /** The item of this id goes; a section keeps one at least. */
  | { readonly removeItem: string }
  /** The comment goes with its answers, or the answer alone. */
  | { readonly uncomment: string }
  /**
   * The field of this id takes a value for its kind: words, one of its choices, true or false for a tick, a number, or
   * a date as "2027-03-02" or in words, which the field writes in its own pattern. "" empties it.
   */
  | { readonly field: string; readonly value: string | number | boolean }
  | ObjectEdit;

export interface ReadOptions extends CallOptions {
  /**
   * The facts alone, `lines` empty: what a file allows, before it is shown. Of a PDF no page is read for them, so that
   * `links` and `unseen` are empty too; of a workbook its sheets are given, and no list or cell.
   */
  readonly only?: "facts";
  /**
   * Only the lines of this part: of a Word file "body", "header" and so on, of a deck "notes", of a PDF "fields"; of a
   * workbook the lines about a sheet, "Hires", or about some of its cells, "Hires!A1:D20".
   */
  readonly part?: string;
  /** Of a deck: only the lines of this slide, by its number from 1. */
  readonly slide?: number;
  /** Of a deck: the lines of its boxes say what is wrong with how these stand on their slides, in `fits`. It takes the time to measure the slides. */
  readonly fits?: boolean;
  /**
   * Of a PDF: the pages whose words are read, by their numbers from 1; none for an empty list. Fields, marks and pages are
   * given of the whole file all the same, a field without the `label` that stands beside it where its page is not read.
   */
  readonly pages?: readonly number[];
  /** Only the lines whose text holds these words, in small or capital letters. */
  readonly find?: string;
  /**
   * Of a Word file: also the lines that wait to go, each at its place with `struck: true`, for whoever shows the file with
   * its tracked changes. The other lines are as they are without this; a line struck in part is one of them.
   */
  readonly struck?: boolean;
  /**
   * Of a workbook: the rows of this list as data, in `rows`, and no line or cell of anything. A list is an Excel table's
   * name, a sheet that holds one, or an address in it.
   */
  readonly list?: string;
  /** With `list`: what a row holds under some headings, { Boat: "Gig 1" }, or one of several values, { Boat: ["Gig 1", "Punt"] }. */
  readonly where?: Readonly<Record<string, unknown>>;
  /** With `list`: of the rows found, from this one on, counted from 0, and so many. */
  readonly from?: number;
  readonly count?: number;
  /** The country, as "DE", as whose Excel shows a workbook's cells in `shown`. Left out, as in the United States. */
  readonly country?: string;
  /**
   * Of a workbook: the cells that count by TODAY and NOW, and what reads them, worked out for this moment. Left out,
   * each has the value the file stores for it.
   */
  readonly now?: Date;
  /** Where `now` is read off a clock, as "Europe/Berlin". Left out, where this program runs. */
  readonly timeZone?: string;
}

export interface ChangeOptions extends CallOptions {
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
  /** The date they carry, and the day by which a workbook's formulas count TODAY; now where it is left out. */
  readonly now?: Date;
  /** Where `now` is read off a clock, as "Europe/Berlin". Left out, where this program runs. */
  readonly timeZone?: string;
  /**
   * The country, as "DE", by whose habits a workbook reads words, "03.04.2027" and "1.234,50", in a line, in `typed`
   * and in what a formula makes of them, and shows its cells. Left out, as in the United States.
   */
  readonly country?: string;
  /** The most milliseconds a workbook's formulas may take; those not reached by then are `empty`. */
  readonly limitMs?: number;
  /**
   * Other workbooks that formulas of this one read, each by its file's name, as "Rates.xlsx": what the file remembers of
   * them is brought up to date, and the formulas with it. Left out, they are worked out from what it remembers.
   */
  readonly books?: Readonly<Record<string, Uint8Array>>;
}

/** What became of a comment: "uncommented" is one that is gone, an answer too. One that goes with its line has `followed`. */
export type CommentKind = "commented" | "answered" | "settled" | "reopened" | "reworded" | "uncommented";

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
   * "format": the line shows the same words, and their look, a picture, a chart or where a link leads changed. "moved":
   * the line stands elsewhere, with the same words or others. "commented", "answered" and so on: a comment or an answer on
   * the line, which `comment` names; `was` and `now` are its words. "pages": the paper, margins, columns or page numbers
   * of the section that the line ends. "style": a style's look, which `what` says, or a style new to the file or gone from
   * it; `was` and `now` are its name. "moved" with a `comment`: that stands on other words, which `what` says.
   */
  readonly kind: "text" | "added" | "removed" | "moved" | "format" | "accepted" | "rejected" | CommentKind | "pages" | "style";
  /** Of a change of a comment or an answer, its id in the newer file; for one that is gone, in the older. */
  readonly comment?: string;
  /** Null for a style. */
  readonly part: Part | null;
  readonly para: string | null;
  /** The line's place as a `WordLine` has it, in the file that `line` is of; null for a style. */
  readonly partName: string | null;
  readonly at: number | null;
  /** The line in the older file, its paragraph and its place there; null for an added one. */
  readonly oldLine: string | null;
  readonly oldPara: string | null;
  /** The part that `oldAt` counts in: a program that writes a file anew can give a header another name. */
  readonly oldPartName: string | null;
  readonly oldAt: number | null;
  /** Of an added or a moved line, the line of the newer file that it stands after; null for the first of its part. */
  readonly after?: string | null;
  /**
   * It is about a line that waits to go in one of the two files, which `read` gives there with `struck` alone. "removed": its
   * strike was accepted, and `oldLine` is its name in the older file. "added" with an `oldLine`: its strike was refused, and it
   * stands again. "added" without one: it is in the newer file, struck. Whoever shows no such lines passes over the first and
   * the last. One that is struck now is "removed" without this, as any line that goes.
   */
  readonly struck?: true;
  /** Where several edits changed the line, as two by words, or one of its text and one of its picture: all of them. */
  readonly edits?: readonly number[];
  /** What changed where the two texts do not show it, as "12 pt before → 6 pt before", "picture 200 × 100 pt → 300 × 150 pt", `chart "Boats": North Q1 120 → 135`, or of a list of contents `page of "Quays" 2 → 3`. */
  readonly what?: string;
  /**
   * The w:id of each tracked change in the file that makes it; none for a direct one and for a comment's. A moved line's
   * are those of both places, and those of a whole table are on the table's own line as on its rows.
   */
  readonly revisions: readonly number[];
}

export interface Note extends Reason {
  /** "nothing_to_change": an edit that made no change. "not_tracked": a part of a tracked one that `reject` leaves. */
  readonly code: string;
  /** The line it is about, in the file given back, or null. */
  readonly line: string | null;
  /**
   * The words that a chart says no more and that still stand beside it: with "words_left" on this line, with
   * "in_chart_book" in the workbook behind the chart of this line, in these `cells` of its sheets or where `said` tells.
   */
  readonly words?: readonly string[];
  readonly cells?: readonly { readonly sheet: string; readonly cells: readonly string[] }[];
  /** Of a deck, where it is about how a box stands on its slide: the slide's number, from 1. */
  readonly slide?: number;
}

export interface Refusal extends Reason {
  /** The edit, by its place in `edits`, or the line, by its place in `lines`, from 0; null where the file or the whole call is refused. */
  readonly edit: number | null;
  /**
   * Of an edit by words that do not stand in one place: with "words_in_places" the lines that hold them, with
   * "words_not_found" the nearest ones, the nearest first.
   */
  readonly lines?: readonly LineBase[];
  /** With "words_lost", and with "words_misplaced" of a join: the words, in their order. */
  readonly words?: readonly string[];
}

export interface Refused {
  readonly ok: false;
  readonly refused: readonly Refusal[];
}

export interface WordChanged extends ChangedBase {
  readonly format: "word";
  readonly changes: readonly WordChange[];
  readonly renamed: readonly Renamed[];
}

/** Where a stretch of paragraphs of a cut stands in the file it was cut from: those of one line, or of one table. */
export interface Place {
  /** The XML part, the same in both files. */
  readonly partName: string;
  /** The number of its first paragraph in the long file, as a `WordLine.at` counts. */
  readonly at: number;
  /** The number of its first paragraph in the cut. */
  readonly cutAt: number;
  /**
   * How many paragraphs it has, in both. 0 in the answer of a `join`: lines that were taken out stood there, and each goes
   * there when it comes back. What is typed beside a line of the cut stands beside it.
   */
  readonly count: number;
  /** Where `count` is 0, or the line was emptied: by which `join` knows the lines that stood there, in their order, should they come back. */
  readonly gone?: readonly string[];
  /** With `beside`: nobody asked for this line, it stands beside the first or the last. What is typed in it is typed in the file. */
  readonly shown?: true;
}

/**
 * A line of a Word file by where it stands, for a program that has not read the file: `partName` as "/word/header2.xml",
 * the body's where it is left out, and Word's id of the paragraph or row, w14:paraId, or the number of its paragraph
 * among all `w:p` elements of the part, from 0. A paragraph in a table stands for the table.
 */
export type LineAt = { readonly partName?: string } & ({ readonly para: string } | { readonly at: number });

/** Where the paragraphs of a cut stand in the file it was cut from: plain data, to be kept with the cut. */
export interface Places {
  /** The SHA-256 of the long file, in hex. */
  readonly of: string;
  /**
   * In the order of the cut. A paragraph of the cut that is in none of them is the cut's own: one that ends a section,
   * parts two tables, or holds the start or the end of a field.
   */
  readonly blocks: readonly Place[];
  /**
   * The lists that the cut has beside the file's: where it leaves items out between two it has, those after the gap are
   * in a list of their own, which goes on at their number. `list` is its w:numId, `of` that of the file's list.
   */
  readonly lists: readonly { readonly list: number; readonly of: number }[];
  /** The section of the long file, from 0, that each section of the cut is; null for one of the cut's own. */
  readonly sections: readonly (number | null)[];
  /**
   * What an earlier `join` brought into the long file under another name than it has in the small one, where the name was
   * taken: `what` is a kind of id, as "footnote" or "para", "part" for a part of the file, or the part of the small file
   * whose relationship it is. Left out where nothing is.
   */
  readonly renamed?: readonly { readonly what: string; readonly cut: string; readonly of: string }[];
  /**
   * Lines of the long file right before and after those of the cut, by which these are found again once the file has
   * moved on: the paragraph's number in its part, Word's id of it, and a sum of its words.
   */
  readonly beside?: readonly { readonly partName: string; readonly at: number; readonly para: string | null; readonly words: string }[];
  /**
   * The ends of sections that an earlier `join` took out of the long file, for when their lines come back: a sum of the
   * line's words, the section's properties in the file's markup, and the headers and footers that the next section names since;
   * `beside`: of a line that the cut has not, which stays.
   */
  readonly ends?: readonly { readonly line: string; readonly section: string; readonly on: readonly string[]; readonly beside?: true | undefined }[];
}

/** A small Word file of some lines of a long one, and where they stand there. */
export interface CutFile {
  readonly file: Uint8Array;
  readonly places: Places;
  /**
   * For `join`: the small file as the program that shows it writes it before anybody changed anything there. A program
   * that writes a file whole anew writes much of it its own way; against this one, only what somebody changed is left.
   */
  readonly shown?: Uint8Array;
}
/** A cut of a Word file, what somebody made of the small file, and the whole file as it is now, changed since or not. */
export interface CutVersions extends Omit<Versions, "base"> {
  /** As `cut` or an earlier `join` gave it. */
  readonly base: CutFile;
}
export interface Cut extends CutFile {
  readonly ok: true;
  readonly format: "word";
  /** "note_numbers": a footnote or an endnote has another number in the cut. "style_unknown": the file has no style of a name in `styles`. */
  readonly notes: readonly Note[];
}

export interface WordCompared extends ComparedBase {
  readonly format: "word";
  readonly changes: readonly WordChange[];
  /** The struck lines too that the newer file calls otherwise, by the names that `read` gives with `struck`. */
  readonly renamed: readonly Renamed[];
}

export interface WordClash extends ClashBase {
  readonly part: Part | null;
  readonly para: string | null;
  /** What somebody wrote in comments since, for which a line or a comment stands that the other side took out; left out where there is none. */
  readonly comments?: readonly string[];
  /**
   * The comment in the file given back that this is about, where one side took a comment off its line or both wrote it
   * anew: `base`, `theirs` and `now` are that with its answers, a line for each.
   */
  readonly comment?: string;
}

export interface WordJoined extends JoinedBase {
  readonly format: "word";
  readonly changes: readonly WordChange[];
  readonly renamed: readonly Renamed[];
  readonly clashes: readonly WordClash[];
  readonly differs: readonly WordChange[];
  /**
   * Where `base` was a cut: the same lines as they stand in `file`, a small file and its places, which is the `base` of
   * the next `join`. The answer then speaks of small files alone: the lines and places that `changes`, `clashes`,
   * `differs` and `notes` name are those of `cut.file`, `cut.places` says where these stand in `file`, and `differs` is
   * what a program that shows `theirs` has to change to show `cut.file`.
   */
  readonly cut?: CutFile;
}
