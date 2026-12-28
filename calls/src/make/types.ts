// What a program gives and gets of `make`: a new file from what others hold. `as` says what is made; each kind has a form
// of its own to ask for it and says of its own what became of what it was given.
import type { BookRow } from "../book/types.ts";
import type { Held, PlaceKind } from "../check/types.ts";
import type { PageEdge } from "../pdf/types.ts";
import type { Format, Note } from "../types.ts";

interface AskBase {
  /** Who the new file's properties say wrote it. Left out, they name nobody. */
  readonly author?: string;
  /** The date they carry; now where it is left out. */
  readonly now?: Date;
}

/**
 * What goes into a place. A day is shown as the place's own pattern has it, else as the document's language writes one;
 * a number likewise, with no mark between its thousands. `true` and `false` are for a tick. "" empties the place, and
 * null takes the line away too where nothing else stands on it: the paragraph, or its part between two line breaks. A
 * control round whole paragraphs, as a clause that may be left out, goes with all that is in it. A cell, a head or a
 * box keeps its last paragraph. A line break in words is one in the file.
 */
export type FillWords = string | number | boolean | null | { readonly date: string };
export type FillRow = Readonly<Record<string, FillWords>>;
/**
 * A list of rows repeats, once for each, the table row, the paragraph or the repeating section that holds places named
 * as its columns are, "Fee" or "Boats.Fee"; a column that a row lacks is empty there. With no rows, what would repeat
 * goes: `columns` says which it is where the template has no name of the list.
 * A list of words, `["3 March", "10 March"]`, is for the places of one name in the order in which they stand, those of
 * the text before those of heads, feet and notes: a place past its end stays open, and a value past the last place is
 * in `unused` as "Date.3".
 */
export type FillValue = FillWords | readonly FillRow[] | { readonly columns: readonly string[]; readonly rows: readonly FillRow[] } | readonly FillWords[];

/**
 * A Word file from a template and values by the names of its places: content controls and older form fields by title or
 * tag, merge fields, and marks typed as words, `[Client]`, `«Client»`, `<<Client>>`, `{{Client}}`, `{Client}`. Case,
 * spaces and `_` in a name do not matter. Every place of a name gets the value, in heads, notes and text boxes too.
 */
export interface WordFilled extends AskBase {
  readonly as: "word";
  readonly fill: Uint8Array;
  readonly values: Readonly<Record<string, FillValue>>;
}

/** One file among those joined. */
export interface WordPart {
  readonly file: Uint8Array;
  /** What the answer, and a style of its own that needs another name, call it. */
  readonly name: string;
  /** False: its title line stays behind. */
  readonly title?: boolean;
  /** False: it goes on where the part before it ends, on the same page, under that one's heads. */
  readonly newPage?: boolean;
}

/** A Word file of others, one after the other. */
export interface WordOfParts extends AskBase {
  readonly as: "word";
  readonly parts: readonly WordPart[];
  /** The Word file whose styles, fonts and colours all of them take. Left out, each looks as it did. */
  readonly like?: Uint8Array;
  /** Whose page heads and feet: each part's own, or those of `like` or else the first part all through. */
  readonly heads?: "own" | "one";
  /** The numbers of pages, and of captions that count themselves, begin again with each part, or go on through the file. A part that is not to have a new page runs on in the one before it. */
  readonly pageNumbers?: "own" | "through";
}

/** A new Word file: with the styles, paper and heads of another one and none of its words, or plain. */
export interface WordNew extends AskBase {
  readonly as: "word";
  readonly like?: Uint8Array;
  /**
   * What stands in it, in the notation of `read`'s lines, a line each: with notes, `[^1]` and a line `[^1]: …`, captions,
   * `Table ⟦field SEQ: "1"⟧: Fees`, references to them, `⟦field REF: "Table 1"⟧`, a list of contents, `⟦field TOC⟧`, and
   * places to fill in, `[Client]`.
   */
  readonly text?: string;
  /** The language of a plain one, "en-GB", which decides its paper too. Left out, the words of `text` tell both. */
  readonly language?: string;
}

/** A copy to send, without what a reader is not meant to get. */
export interface CleanCopy extends AskBase {
  readonly as: "copy";
  readonly of: Uint8Array;
  /** What becomes of the tracked changes nobody has decided. "keep" leaves them, under their authors' names. */
  readonly changes: "accept" | "reject" | "keep";
  /**
   * What stays all the same. Left out, all four go: the names of authors and earlier paths, what does not show, and
   * ("charts") what the workbooks behind charts hold beside the cells that these are drawn from.
   */
  readonly keep?: readonly ("comments" | "names" | "hidden" | "charts")[];
}

/** One paper of a bundle: a PDF. */
export interface PdfPaper {
  readonly file: Uint8Array;
  /** What the list in front and its bookmark call it, over the bookmarks of its own. */
  readonly name: string;
  /** Its pages in the order wanted, from 1; all where it is left out. */
  readonly pages?: readonly number[];
  readonly turn?: 90 | 180 | 270;
}

/** One PDF of others' pages, with a bookmark for each paper. */
export interface PdfBundle extends AskBase {
  readonly as: "pdf";
  readonly papers: readonly PdfPaper[];
  /** The new file's title in its properties; that of the list where it is left out. */
  readonly title?: string;
  /** A list of the papers in front, each linked to its first page, under this title. */
  readonly contents?: { readonly title: string };
  /**
   * The number on each page, the list's too, as the first page shows it: "1", "Page 1", "Page 1 of 9", where the count of
   * all pages is the file's own. At the foot in the middle where `at` is left out, a little higher or lower where the
   * page prints words there.
   */
  readonly numbers?: { readonly first: string; readonly at?: PageEdge };
}

export interface NewColumn {
  readonly heading: string;
  /** Excel's own notation: "#,##0.00", "d mmm yyyy". Left out, a day has the short form of its reader's country and a number shows as it is. */
  readonly format?: string;
  /** In characters, as Excel counts them. Left out, what stands in the column fits. */
  readonly width?: number;
}

export interface NewSheet {
  readonly name: string;
  /** Left out, rows given by their headings name them, in the order these come; other rows have none. */
  readonly columns?: readonly (string | NewColumn)[];
  readonly rows: readonly BookRow[];
}

/** A workbook of sheets with rows. */
export interface BookNew extends AskBase {
  readonly as: "workbook";
  readonly sheets: readonly NewSheet[];
}

/** A new deck: with the masters, layouts and size of another one and none of its slides, or plain, with one empty title slide. */
export interface DeckNew extends AskBase {
  readonly as: "deck";
  readonly like?: Uint8Array;
  /**
   * The language its words are marked in, "en-GB", so that PowerPoint spells and reads them in it. Left out, the first words
   * that `change` puts into the deck tell it.
   */
  readonly language?: string;
}

export type NewKind = "docx" | "xlsx" | "pptx";
/**
 * A program of the caller's that writes an older or a neighbouring kind of file as one of today's: it gets the file and
 * the kind wanted, and gives the new file's bytes. Where it throws, `make` refuses with its words.
 */
export type Converter = (file: Uint8Array, to: NewKind) => Promise<Uint8Array>;

/** A file of today's kind from a .doc, .rtf, .odt, .html, .xls, .ods, .ppt or .odp. */
export interface FromOld {
  readonly as: "word" | "workbook" | "deck";
  readonly from: Uint8Array;
  readonly convert: Converter;
}

export type MakeAsk = WordFilled | WordOfParts | WordNew | CleanCopy | PdfBundle | BookNew | DeckNew | FromOld;

export interface MadeBase {
  readonly ok: true;
  readonly format: Format;
  readonly file: Uint8Array;
  readonly notes: readonly Note[];
}

/** A place of the template, by its name there, once for all of that name. */
export interface FilledPlace {
  readonly name: string;
  readonly place: PlaceKind;
  /** As it stands in the template: "[Client]"; for a field, its hint. */
  readonly mark: string;
  /** How many of them. */
  readonly count: number;
}

export interface MadeFilled extends MadeBase {
  readonly format: "word";
  /** The places filled, each with what it shows now; for one in a row that repeats, the first row's. */
  readonly filled: readonly (FilledPlace & { readonly shows: string })[];
  /**
   * The places no value was given for, which stand as they were. `sure` is false for words between « and » that may as well
   * be a quotation, "«The sum»": a value for the name fills them.
   */
  readonly open: readonly (FilledPlace & { readonly sure: boolean })[];
  /** The names in `values` that no place has. */
  readonly unused: readonly string[];
}

export interface MadeJoined extends MadeBase {
  readonly format: "word";
  /** Where each part stands: its first and last line, null where nothing of it shows. */
  readonly parts: readonly {
    readonly name: string;
    readonly from: string | null;
    readonly to: string | null;
    /** The title line left out, where one was. */
    readonly title: string | null;
  }[];
}

export interface MadeCopy extends MadeBase {
  /** What went, and what a person would still find in the copy, which `check` gives of it. */
  readonly took: readonly Held[];
  readonly left: readonly Held[];
}

export interface MadePdf extends MadeBase {
  readonly format: "pdf";
  readonly pages: number;
  /** The first page of each paper in the new file, from 1, and how many it has there. */
  readonly papers: readonly { readonly name: string; readonly page: number; readonly pages: number }[];
}

export interface MadeFromOld extends MadeBase {
  /** What stands in both files, counted by ao in each: paragraphs, tables, sheets, cells. */
  readonly same: readonly string[];
  /** What the new file lacks or has otherwise, as a person would name it: "1 of its 2 pictures". */
  readonly apart: readonly string[];
  /** Why ao could not count what the old file holds; null where it did. */
  readonly uncounted: string | null;
}

export type Made = MadeFilled | MadeJoined | MadeCopy | MadePdf | MadeFromOld | MadeBase;
