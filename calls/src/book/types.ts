// What `read` and `change` give and take of a workbook: its lines, its cells as data, edits by line and by address, and
// what each edit changed.
//
// An address is Excel's own: "Hires!B7", "Hires!A2:D9", "Hires!5:5" for a row, "Hires!C:C" for a column, with the
// sheet's name in quotes or without, and with none at all where the workbook has one sheet.

import type { ChangeBase, ChangedBase, ClashBase, ComparedBase, JoinedBase, LineBase, LineEdit, ReadingBase, Reason } from "../types.ts";

/**
 * What a line is: a sheet's place in the book and how it prints, cells, their looks and widths, a rule of colours or
 * of what may be typed, a chart, or a defined name or a table. The names are read only.
 */
export type BookPart = "sheets" | "cells" | "looks" | "rules" | "charts" | "names";

/**
 * What a cell holds. A day is `{ date: "2027-04-03" }`, with its time `{ date: "2027-04-03T14:30:00" }`; an empty cell
 * is null. A string is words, whatever they look like: "0042", "3 April" and "=A1" stay as they are.
 */
export type CellValue = number | string | boolean | null | { readonly date: string } | { readonly error: string };

/** What one person wrote on a cell, the comment first and then the answers to it, in a thread or in a note. */
export interface BookComment {
  readonly author: string;
  /** "2027-04-03T09:00:00Z"; "" for a note, which has no date. */
  readonly date: string;
  readonly text: string;
}

export interface BookCell {
  readonly sheet: string;
  /** "B7". */
  readonly cell: string;
  /** For a formula, what it came to when the file was last worked out. */
  readonly value: CellValue;
  /** What a reader sees in it, in the `country` given: "27.50 €", "3 Apr 2027". */
  readonly shown: string;
  /** "=SUM(B2:B6)"; null for a cell with none. */
  readonly formula: string | null;
  readonly comments: readonly BookComment[];
  /** Where `read` was given a `now`: the value is of the day the file was worked out, as ao cannot work it out, and why. */
  readonly older?: Reason;
}

/**
 * A row of a list, a cell, a formula filled along cells, a comment or a link; and of the other parts a line each.
 * `line` is its address where it is of cells: "Hires!5:5", "Hires!B7", "Hires!E2:E5". Any other begins with what it is:
 * "note:Hires!A3", "looks:Hires!A1:E1", "charts:Hires!1", "names:Rate". A sheet's own line is its name, "Hires".
 */
export interface BookLine extends LineBase {
  readonly part: BookPart;
  /**
   * As ao's folder writes it: "3 | Gig 4 | 2027-04-04 | 3 | 27 | →" for a row, "E7: =SUM(E2:E5) → 205.5" for a cell,
   * "A1:E1: bold" for a look.
   */
  readonly text: string;
  readonly sheet: string | null;
  /** The cells it is about, "A3:E3" or "E7"; null for a sheet, a name or a sheet's widths and heights. */
  readonly cells: string | null;
}

export interface BookSheet {
  readonly name: string;
  readonly state: "shown" | "hidden" | "very hidden";
  /** From its first cell with something in it to its last, "A1:E7"; null for an empty one or a chart's own sheet. */
  readonly cells: string | null;
  /** The first cell that scrolls, "A2" where the first row stays in view. */
  readonly frozen: string | null;
  /** Protect Sheet is on. `free`: the cells its owner left open, which `change` writes; it refuses the others. */
  readonly protected: { readonly password: boolean; readonly free: readonly string[] } | null;
  /** What ao says of the sheet beside its cells: a column too narrow for its figures, a table, a filter. */
  readonly said: readonly string[];
}

/** Rows under headings, whether Excel holds them as a table or not. An empty column parts two, unless it stands between a table's own. */
export interface BookList {
  readonly sheet: string;
  /** Its heading row and its rows, without a total under them. */
  readonly cells: string;
  /** Its name, where it is an Excel table. */
  readonly table: string | null;
  /** `formula`: that of the column's first row, where the whole column has it: `change` fills it in new rows. */
  readonly headings: readonly { readonly column: string; readonly text: string; readonly formula: string | null }[];
  /** The row of its headings, and of its total, as they are numbered in the sheet; null for none. */
  readonly header: number | null;
  readonly total: number | null;
}

export interface BookFacts {
  /** It holds macros, which stay as they are: a note says of a change what they may name otherwise now. */
  readonly macros: boolean;
  /** The file carries a digital signature, which any change breaks. */
  readonly signed: boolean;
  /** Protect Workbook is on: no sheet can be added, renamed, moved or taken out. */
  readonly locked: boolean;
  /** The other workbooks its formulas read, as the file names them. */
  readonly links: readonly string[];
  /** Its pivot tables, each with the cells it counts, or null where they are not in this workbook. */
  readonly pivots: readonly {
    readonly name: string;
    readonly sheet: string;
    readonly cells: string;
    readonly counts: string | null;
    /** What it counts may have changed since it was drawn: Excel brings it up to date as it opens the file. */
    readonly older: boolean;
  }[];
  /** What `change` refuses in this workbook, with the reason; `cells` as an address, or null for all of it. */
  readonly refuses: readonly (Reason & { readonly cells: string | null })[];
}

export interface BookReading extends ReadingBase {
  readonly format: "workbook";
  readonly lines: readonly BookLine[];
  /** Every sheet and list, whatever part was asked for. */
  readonly sheets: readonly BookSheet[];
  readonly lists: readonly BookList[];
  /**
   * The cells of the lines given that hold something or have a comment, row by row; with a `part`, those of its rows, and
   * not the whole list whose heading line is among them.
   */
  readonly cells: readonly BookCell[];
  readonly facts: BookFacts;
  /** Where `list` was asked for: its rows that `where` finds, from `from` on, and how many it finds in all. */
  readonly rows?: readonly BookListRow[];
  readonly found?: number;
}

/** A row of a list as data. */
export interface BookListRow {
  /** "Hires!5:5", as `after` and `remove` take it. */
  readonly line: string;
  readonly row: number;
  /** By heading; by the column's letters where a heading is empty or stands twice. A cell that holds nothing is null. */
  readonly values: Readonly<Record<string, CellValue>>;
}

/** A row for a list: values by its headings, or in the order of its columns. A column with a formula fills itself. */
export type BookRow = Readonly<Record<string, CellValue>> | readonly CellValue[];

export type BookEdit =
  /**
   * `line` and `after` take a line's name, and `remove` that or an address: a cell or a range is emptied, whole rows,
   * "Hires!5:7", or columns, "Hires!C:C", are taken out, and "Hires" is the sheet.
   */
  | LineEdit
  /**
   * Lines of `text` put into a sheet, wherever their addresses say: "B9: 12", "+ | …", "insert 2 rows after 14",
   * "sort by Fee, largest first". With `part`, lines of its looks, rules or charts.
   */
  | { readonly into: string; readonly text: string; readonly part?: "cells" | "looks" | "rules" | "charts" }
  /**
   * Rows, columns or a sheet out though a formula reads them, which is refused without `breaks`: as Excel does it, the
   * formula has #REF! where it named what went, and the note `references_broken` says what it was. A range that keeps
   * some of its rows is only shorter then, with or without it.
   */
  | { readonly remove: string; readonly breaks: boolean }
  | { readonly cell: string; readonly value: CellValue }
  /** What a person typed, as the Excel of their `country` takes it: "03.04.2027", "1.234,50", "12,5 %", "WAHR". */
  | { readonly cell: string; readonly typed: string }
  | { readonly cell: string; readonly formula: string }
  /**
   * A comment on the cell by the call's author: other words for the one of theirs it has, whose answers stay, or in place
   * of another person's, of which the note `comment_replaced` tells; null takes out what the cell has, answers too.
   */
  | { readonly cell: string; readonly comment: string | null }
  /** An answer to the comment on a cell, "Hires!B7", which stays as it is. */
  | { readonly answer: string; readonly text: string }
  /** One array for each row of the range. */
  | { readonly cells: string; readonly values: readonly (readonly CellValue[])[] }
  /** The formula of the first cell, filled over the others as Excel fills it. */
  | { readonly cells: string; readonly formula: string }
  /**
   * Rows at the end of a list, above its total. `into`: an Excel table's name, a sheet that holds one list, or an
   * address in the list.
   */
  /**
   * `once`: headings whose values tell a row from the others, as ["Invoice no."]: a row that the list has already is not
   * added again, and the note `row_there` says where it is and in what the two differ.
   */
  | { readonly rows: readonly BookRow[]; readonly into: string; readonly once?: readonly string[] }
  /** New rows under one row of the sheet, "Hires!5:5". */
  | { readonly rows: readonly BookRow[]; readonly after: string; readonly once?: readonly string[] }
  /**
   * Rows of a list, named as in `into`, that are an earlier one again by the values under `by`, or under every heading
   * where it is left out: the first stays, and for each that goes the note `double_removed` names what only it held.
   */
  | { readonly removeDoubles: string; readonly by?: readonly string[]; readonly breaks?: boolean }
  /** A new sheet, last where `after` names none. `copyOf`: with all that sheet has; `empty`: without its typed figures. */
  | { readonly addSheet: string; readonly after?: string; readonly copyOf?: string; readonly empty?: boolean }
  | { readonly renameSheet: string; readonly to: string }
  /** A sheet behind another one, or first with null. */
  | { readonly moveSheet: string; readonly after: string | null }
  /** The rows of a list, named as in `into`, in the order of the values under its headings, one after the other. */
  | { readonly sort: string; readonly by: SortBy | readonly SortBy[] }
  /**
   * Cells copied with their looks to a place whose first cell is `to`, a formula by its distance, or moved: the formulas
   * that read them then read them there. What stood there goes.
   */
  | { readonly copy: string; readonly to: string }
  | { readonly move: string; readonly to: string }
  /** Whole rows, "Hires!5:7", columns, "Hires!C:D", or a sheet, "Hires". */
  | { readonly hide: string }
  | { readonly show: string }
  /** The rows over a cell and the columns before it stay in view, "Hires!B2"; a sheet's name alone lets them go. */
  | { readonly freeze: string }
  /** In characters, as Excel says it, of whole columns; "fit" as wide as what they hold. */
  | { readonly width: number | "fit"; readonly of: string }
  /** In points, of whole rows. */
  | { readonly height: number | "fit"; readonly of: string }
  /** Filter buttons on the headings of a list; `off`: none on the sheet. */
  | { readonly filter: string; readonly off?: boolean }
  /** The words that may be typed into cells, or the cells that hold those words, "Lists!A2:A9"; null for anything. */
  | ({ readonly choices: readonly string[] | string | null; readonly of: string } & CellMessages)
  /** What else may be typed into cells, or, as a text, the words of `read` for it; null for anything. */
  | ({ readonly takes: CellTakes | string | null; readonly of: string } & CellMessages)
  /** An Excel table over cells whose first row is its headings: a new one, or one of that name made longer or shorter. */
  | { readonly table: string; readonly over: string }
  /** A name for cells or a formula, "Hires!B2:B40" or "=0.19"; null takes the name out. */
  | { readonly name: string; readonly refers: string | null };

/** What Excel says beside cells with a rule: a hint as somebody picks one, and the error as it refuses an entry, 255 characters at most; null for none. One left out stays as it is. */
export interface CellMessages {
  readonly hint?: string | null;
  readonly error?: string | null;
}

/** From one bound to another, both among them, or on one side of one; `not`: any but those. A text with "=" is a formula, as "=D1" for what D1 holds. */
export interface Bounds<T> {
  readonly from?: T | string;
  readonly to?: T | string;
  readonly not?: boolean;
}
/**
 * What cells take: whole numbers, any numbers, days ("2027-04-03"), times ("08:30"), a text of so many characters, or
 * what a formula of one's own allows, written for the first of the cells: "=COUNTIF(B:B,B2)=1".
 */
export type CellTakes =
  | { readonly whole: Bounds<number> }
  | { readonly number: Bounds<number> }
  | { readonly date: Bounds<string> }
  | { readonly time: Bounds<string> }
  | { readonly length: Bounds<number> }
  | { readonly formula: string };

/** A heading of a list, whose values are put from the least to the most. */
export type SortBy = string | { readonly heading: string; readonly descending?: boolean };

/**
 * One cell with another value or formula, whole rows, columns or a sheet put in, taken out or moved, or one line of
 * another part. Cells that only stand elsewhere since rows were put in or taken out above them are no change.
 */
export interface BookChange extends ChangeBase {
  /**
   * "format": the same value, shown another way. "moved": rows or columns that stand elsewhere among the others, or a
   * list in another order, which is one change however many rows it has; `moved` beside the changes has each row.
   */
  readonly kind: "text" | "added" | "removed" | "moved" | "format";
  readonly part: BookPart;
  readonly line: string;
  /** The line in the older file: another one where rows went in above it. Null for what was added. */
  readonly oldLine: string | null;
  readonly sheet: string | null;
  /** "E7", "6:6", "C:C"; for what was taken out, as the file given has it. Null for a sheet or a name. */
  readonly cells: string | null;
  /** Those cells in the older file; null for what was added. */
  readonly oldCells: string | null;
  /** What those cells held in the file given, and what they hold in the file given back. */
  readonly held: readonly BookCell[];
  readonly holds: readonly BookCell[];
  /** The list that a new row or cell is in, by its cells in the newer file, "Hires!A1:E9", as `into` takes it; left out for one in none, or in several side by side. */
  readonly list?: string;
  /** The cell's formula has no value in the file given back, and why. Excel works it out as it opens the file. */
  readonly empty?: Reason;
}

/**
 * Where rows, columns and sheets went from the older file to the newer, for a program that keeps places in a workbook:
 * a place that none of these names stands where it stood. `sheet` and `from` are the older file's, `to` the newer one's,
 * null for what was taken out; all of them hold at once, none counts on another. The last run of a sheet goes to its end,
 * so that a place under the last row moves with it.
 */
export type BookMoved =
  | {
      readonly sheet: string;
      readonly axis: "rows" | "columns";
      /** The first of them, and the row or column it is now, from 1: column 3 is C. */
      readonly from: number;
      readonly count: number;
      readonly to: number | null;
    }
  /**
   * Rows of these columns alone, 1 being A, as those of one of two lists side by side that was sorted: its first and its
   * last column. What "rows" says of the sheet is of the other columns then.
   */
  | { readonly sheet: string; readonly axis: "cells"; readonly columns: readonly [first: number, last: number]; readonly from: number; readonly count: number; readonly to: number | null }
  /** A sheet that has another name now, or is gone. */
  | { readonly sheet: string; readonly axis: "sheet"; readonly to: string | null };

export interface BookChanged extends ChangedBase {
  readonly format: "workbook";
  readonly changes: readonly BookChange[];
  readonly moved: readonly BookMoved[];
}

/**
 * What two workbooks differ in. Rows are the same by what stands in them, wherever they stand. `followed` is on a cell
 * that has the formula it had and another value. What only a program that wrote the file anew spells its own way is no
 * change, and what such a program lost is in `notes`.
 */
export interface BookCompared extends ComparedBase {
  readonly format: "workbook";
  readonly changes: readonly BookChange[];
  /** From the older file to the newer one. */
  readonly moved: readonly BookMoved[];
}

/** A cell, or a line of another part, that `theirs` and `now` both changed, each its own way. */
export interface BookClash extends ClashBase {
  readonly part: BookPart;
  /** In the file given back; where it is gone there, in `theirs`. */
  readonly line: string;
  readonly sheet: string | null;
  readonly cells: string | null;
}

export interface BookJoined extends JoinedBase {
  readonly format: "workbook";
  readonly changes: readonly BookChange[];
  /** From `now` to the file given back, as in `change`. */
  readonly moved: readonly BookMoved[];
  /** From `theirs` to the file given back, for a program that has `theirs` open. */
  readonly movedFromTheirs: readonly BookMoved[];
  readonly clashes: readonly BookClash[];
  readonly differs: readonly BookChange[];
}
