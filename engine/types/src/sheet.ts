// Workbook coordinates and operations, beside DocOp in ops.ts so a caller in another feature reaches them without
// a ring. The schemas are in contracts/src/sheet/ops.ts.
import type { Brand } from "@agentic-office/ids";
import type { ChartDress } from "./chart-dress.ts";
import type { NewRule } from "./colour-rule.ts";
import type { PageSettings } from "./page-settings.ts";

/** <sheet sheetId> in xl/workbook.xml: unique, and kept by Excel across renames and moves. */
export type SheetKey = Brand<number, "SheetKey">;
/** The cellXfs index a cell's s attribute names, 0 when absent. Declared here only. */
export type XfIndex = Brand<number, "XfIndex">;
/** "S3": stable for a draft's lifetime, numbered by first use in tab order. Here, not in contracts, so FormatCells names it. */
export type StyleClassId = Brand<string, "StyleClassId">;
/** What a workbook result names where an anchor names a block: "Lines!D7", "Lines!A6:F6", "Lines!5:6", or a sheet. */
export type SheetTarget = Brand<string, "SheetTarget">;

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

/** 1-based. */
export interface CellAt {
  readonly sheet: SheetKey;
  readonly row: number;
  readonly col: number;
}
export interface RangeAt {
  readonly sheet: SheetKey;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}
export type Area = Omit<RangeAt, "sheet">;
export type A1Parse =
  | {
      readonly ok: true;
      readonly sheet: string | null;
      readonly range: Area;
      readonly whole: "rows" | "cols" | null;
    }
  | {
      readonly ok: false;
      readonly given: string;
      readonly why: "syntax" | "beyond_sheet";
      readonly didYouMean: string | null;
    };

export function columnLetters(col: number): string {
  let out = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26))
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  return out;
}

export function columnNumber(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

const CELL = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/u;
const COL = /^\$?([A-Za-z]{1,3})$/u;
const ROW = /^\$?(\d{1,7})$/u;
const SWAPPED = /^\$?(\d{1,7})\$?([A-Za-z]{1,3})$/u;

type Corner =
  | { readonly kind: "cell"; readonly row: number; readonly col: number }
  | { readonly kind: "col"; readonly col: number }
  | { readonly kind: "row"; readonly row: number };

function corner(part: string): Corner | null {
  const cell = CELL.exec(part);
  if (cell !== null)
    return { kind: "cell", row: Number(cell[2]), col: columnNumber(cell[1] ?? "") };
  const col = COL.exec(part);
  if (col !== null) return { kind: "col", col: columnNumber(col[1] ?? "") };
  const row = ROW.exec(part);
  return row === null ? null : { kind: "row", row: Number(row[1]) };
}

const span = (x: number, y: number): readonly [number, number] => [Math.min(x, y), Math.max(x, y)];

/** One cell, or two corners of one kind. A lone column or row, or a cell paired with a line, is not an address. */
function areaOf(
  a: Corner,
  z: Corner | undefined,
): Omit<Extract<A1Parse, { ok: true }>, "ok" | "sheet"> | null {
  if (z === undefined)
    return a.kind === "cell"
      ? { range: { top: a.row, left: a.col, bottom: a.row, right: a.col }, whole: null }
      : null;
  if (a.kind === "cell" && z.kind === "cell") {
    const [top, bottom] = span(a.row, z.row);
    const [left, right] = span(a.col, z.col);
    return { range: { top, left, bottom, right }, whole: null };
  }
  if (a.kind === "col" && z.kind === "col") {
    const [left, right] = span(a.col, z.col);
    return { range: { top: 1, left, bottom: MAX_ROWS, right }, whole: "cols" };
  }
  if (a.kind === "row" && z.kind === "row") {
    const [top, bottom] = span(a.row, z.row);
    return { range: { top, left: 1, bottom, right: MAX_COLS }, whole: "rows" };
  }
  return null;
}

/** The sheet prefix and the address after it. A quoted name doubles each apostrophe inside it. */
function splitSheet(text: string): { readonly sheet: string | null; readonly rest: string } | null {
  if (text.startsWith("'")) {
    const m = /^'((?:[^']|'')+)'!(.+)$/u.exec(text);
    return m === null ? null : { sheet: (m[1] ?? "").replaceAll("''", "'"), rest: m[2] ?? "" };
  }
  const bang = text.lastIndexOf("!");
  if (bang < 0) return { sheet: null, rest: text };
  const sheet = text.slice(0, bang);
  return sheet === "" ? null : { sheet, rest: text.slice(bang + 1) };
}

/** "6D" is D6 with its parts swapped. */
function guess(sheet: string | null, rest: string): string | null {
  const swapped = SWAPPED.exec(rest);
  if (swapped === null) return null;
  const prefix = sheet === null ? "" : `${quoteSheet(sheet)}!`;
  return `${prefix}${(swapped[2] ?? "").toUpperCase()}${swapped[1] ?? ""}`;
}

const fail = (
  given: string,
  why: "syntax" | "beyond_sheet",
  didYouMean: string | null,
): A1Parse => ({
  ok: false,
  given,
  why,
  didYouMean,
});

/** "D6", "Lines!D6", "'FY 27 Lines'!D6:F9", "D:D", "5:7", "$D$6". "$" is accepted and dropped: an address is not a formula. */
export function parseA1(text: string): A1Parse {
  const split = splitSheet(text.trim());
  if (split === null) return fail(text, "syntax", null);
  const parts = split.rest.split(":");
  const [a, z] = parts.map(corner);
  const area =
    parts.length > 2 || a === undefined || a === null || z === null ? null : areaOf(a, z);
  if (area === null) return fail(text, "syntax", guess(split.sheet, split.rest));
  const r = area.range;
  if (r.top < 1 || r.left < 1 || r.bottom > MAX_ROWS || r.right > MAX_COLS)
    return fail(text, "beyond_sheet", null);
  return { ok: true, sheet: split.sheet, ...area };
}

/** A name that starts as a cell does in Excel's row and column numbers, R1C1, or is a whole row or column of them. */
const ROW_COLUMN = /^(?:R|C|RC|R\d.*|R?C\d.*)$/iu;

/** A name needs quotes unless it is letters, digits and underscores, starts with a letter or "_", and reads as no cell. */
export function quoteSheet(name: string): string {
  const plain = /^[A-Za-z_][A-Za-z0-9_.]*$/u.test(name) && !CELL.test(name) && !ROW_COLUMN.test(name);
  return plain ? name : `'${name.replaceAll("'", "''")}'`;
}

export function formatA1(r: Area, sheetName: string | null): string {
  const prefix = sheetName === null ? "" : `${quoteSheet(sheetName)}!`;
  if (r.top === 1 && r.bottom === MAX_ROWS)
    return `${prefix}${columnLetters(r.left)}:${columnLetters(r.right)}`;
  if (r.left === 1 && r.right === MAX_COLS) return `${prefix}${r.top}:${r.bottom}`;
  const first = `${columnLetters(r.left)}${r.top}`;
  return r.top === r.bottom && r.left === r.right
    ? `${prefix}${first}`
    : `${prefix}${first}:${columnLetters(r.right)}${r.bottom}`;
}

/**
 * A string that starts with "=" is a formula. {text}: text, even with a leading "=" or zeros. {date}: "2027-04-01" or
 * "2027-04-01T09:30". null clears the value and keeps the class. {date} becomes a serial in the workbook's own system:
 * in 1904, days since 1904-01-01, which is 0; in 1900, serial 60 is Excel's 29 February 1900, so a date on or after
 * 1900-03-01 is its count of days since 1899-12-30. {number, format}: a number typed in a form, as 12.5% is 0.125 shown
 * with 0.0%: a cell whose format is General takes that format, as Excel gives a typed percentage.
 */
export type ValueInput =
  | number
  | string
  | boolean
  | null
  | { readonly text: string }
  | { readonly date: string }
  | { readonly number: number; readonly format: string };
export type Expect =
  | number
  | string
  | boolean
  | null
  | readonly (readonly (number | string | boolean | null)[])[];

export type SheetOp =
  | SetCells
  | FillFormula
  | InsertLines
  | DeleteLines
  | JoinRows
  | FormatCells
  | TabOp
  | ChartOp
  | SetNotes
  | SortRows;

/** A block's rows put in the order its columns `by` say, the cells of `cols` going whole with their row. */
export interface SortRows {
  readonly op: "sort_rows";
  readonly sheet: SheetKey;
  /** The first and the last of the rows: no heading and no total. */
  readonly rows: readonly [number, number];
  readonly cols: readonly [number, number];
  /** The columns in turn: the next one orders the rows the ones before leave equal. */
  readonly by: readonly { readonly col: number; readonly descending: boolean }[];
}

/**
 * Cell notes set: each item's text becomes its cell's note, null deletes it. expect: the note's text now, which a
 * cell that holds a note needs, so a note no read showed is not overwritten.
 */
export interface SetNotes {
  readonly op: "set_notes";
  /** The call's sheet, which every note is on. */
  readonly sheet: SheetKey;
  readonly items: readonly {
    readonly at: CellAt;
    readonly text: string | null;
    readonly expect?: string;
    /** Who a new note is by; else the actor signs it. A note that stands keeps its author. */
    readonly author?: string;
    /** The item is the cell's link, and `text` the address or place of the workbook it goes to. */
    readonly link?: true;
    /**
     * Who writes the words, and when, "2027-04-03T09:00:00.00", and nobody else's stand under that name: a comment that
     * is theirs gets the new ones and keeps its answers, and another person's goes for it, a thread too. Without `by` a
     * note that stands keeps its author whoever writes, and a thread stays as it is.
     */
    readonly by?: { readonly author: string; readonly date: string };
    /** With `by`: the words answer the comment that the cell has, which stays as it is. */
    readonly answer?: true;
  }[];
}

export interface SetCells {
  readonly op: "set_cells";
  readonly items: readonly {
    readonly at: RangeAt;
    readonly expect?: Expect;
    readonly value?: ValueInput;
    /** One array per row of the range. */
    readonly values?: readonly (readonly ValueInput[])[];
    readonly departure?: boolean;
    /** Each merge that holds the cell anywhere but first is undone, and the cell takes the value itself. */
    readonly split?: true;
  }[];
}
export interface FillFormula {
  readonly op: "fill";
  /** Exactly one of formula and like. */
  readonly fills: readonly {
    readonly range: RangeAt;
    readonly formula?: string;
    readonly like?: CellAt;
    readonly expect?: Expect;
    readonly overwrites?: readonly CellAt[];
    /** As a set item's: the merges over the filled cells are undone. */
    readonly split?: true;
  }[];
}
export interface InsertLines {
  readonly op: "insert";
  readonly sheet: SheetKey;
  readonly axis: "rows" | "cols";
  /** "after n" on the wire is before n + 1. */
  readonly before: number;
  /** 1 to 1,000. */
  readonly count: number;
  /** Rows: one record per new row, by column number. */
  readonly values?: readonly Readonly<Record<number, ValueInput>>[];
  readonly header?: string;
  readonly formula?: string;
  readonly numberFormat?: string;
  /** Rows its sender puts into the list they land in: what spans the list grows, however few rows it has. */
  readonly ofList?: true;
  /** The columns the batch writes in the new rows beside `values`, which say too which list they go into. */
  readonly writes?: readonly number[];
}
/**
 * Rows that stand right under a list's last row made rows of it, as an insert there makes its new ones: each table,
 * name, formula, rule and chart that spans exactly the list's rows takes them too. No line moves.
 */
export interface JoinRows {
  readonly op: "join_rows";
  readonly sheet: SheetKey;
  /** The list's data rows over the columns the new rows are written in. */
  readonly list: RangeAt;
  /** The row right above them is its header: a span from it to the last of them takes the rows too. */
  readonly headed: boolean;
  readonly count: number;
  /** Formula cells that stay as they read. */
  readonly keep?: readonly CellAt[];
}
export interface DeleteLines {
  readonly op: "delete";
  readonly sheet: SheetKey;
  readonly axis: "rows" | "cols";
  /** expect: one label per row, one header per column. */
  readonly spans: readonly {
    readonly first: number;
    readonly last: number;
    readonly expect: readonly string[];
  }[];
  /** What read the lines is left with #REF!, as Excel leaves it; without it such a delete is refused. */
  readonly breaks?: true;
}
/** The weights of a cell's border line that a format draws (ECMA-376 Part 1, 18.18.3 ST_BorderStyle). */
export const BORDER_WEIGHTS = ["thin", "medium", "thick", "double"] as const;
export type BorderWeight = (typeof BORDER_WEIGHTS)[number];
export const BORDER_SIDES = ["left", "right", "top", "bottom"] as const;
export type BorderSide = (typeof BORDER_SIDES)[number];
/** The lines of a cell's border by its sides, each with its colour, null for the automatic one; null: no line there. */
export type BorderLines = {
  readonly [S in BorderSide]?: { readonly weight: BorderWeight; readonly color: string | null } | null;
};
export interface FormatProps {
  readonly numberFormat?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly fill?: string | null;
  readonly color?: string | null;
  readonly align?: "left" | "center" | "right";
  readonly wrap?: boolean;
  /** The font's size in points. */
  readonly size?: number;
  /** The indent from the side the text is aligned to, 3 spaces a step; 0 takes it off. */
  readonly indent?: number;
  /**
   * A thin line in the automatic colour on each edge of each cell; false takes every edge's line off; lines set or
   * take off those of the sides they name, and leave the other sides'.
   */
  readonly border?: boolean | BorderLines;
  readonly underline?: boolean;
  readonly strike?: boolean;
  /** The font's name. */
  readonly font?: string;
  /** Where the text stands in a row taller than it; "bottom" is Excel's own. */
  readonly vertical?: "top" | "center" | "bottom";
  /** The degrees the text is turned up from level, down below 0; 0 is level. */
  readonly rotate?: number;
}
/** A column width in Excel's unit, characters of the default font's digit; "fit": as wide as the range's cells show. */
export type ColumnWidth = number | "fit";
/** A part of a cell's look that a format sets only from another cell that has it. */
export const LOOK_PARTS = ["border", "underline", "strike", "size", "font", "indent", "align"] as const;
export type LookPart = (typeof LOOK_PARTS)[number];
/**
 * style: resolved per cell when the op applies, to the class's xf whose protection equals the cell's. width sets the
 * width of the range's columns, beside a cell format or alone. like with keepNumber: each cell takes the named
 * cell's look and keeps the number format it has, as a typed date or percentage keeps its own. like with only: each
 * cell keeps its own look and takes those parts of the named cell's.
 */
export type FormatTarget = {
  readonly range: RangeAt;
  readonly width?: ColumnWidth;
  readonly table?: TableIn;
} & (
  | { readonly like: CellAt; readonly keepNumber?: true; readonly only?: readonly LookPart[] }
  | { readonly style: StyleClassId }
  | { readonly props: FormatProps }
  | { readonly width: ColumnWidth }
  | { readonly table: TableIn }
);
/** The range made an Excel table: its first row the header, filter buttons on it. */
export interface TableIn {
  /** null: "Table1", the first free. */
  readonly name: string | null;
  /** null: "TableStyleMedium2", Excel's default. */
  readonly style: string | null;
}
/** Rows at the top and columns at the left kept in view; 0 and 0 unfreezes. */
export interface FreezePanes {
  readonly sheet: SheetKey;
  readonly rows: number;
  readonly cols: number;
}
/**
 * A sheet's print set-up: titleRows, the rows printed again atop every page (null: none); titleCols, the columns
 * printed again at the left of every page across (null: none); fitWidth, one page wide; landscape; page, its other
 * settings. Each undefined keeps what the sheet has.
 */
export interface PrintSetup {
  readonly sheet: SheetKey;
  readonly titleRows?: { readonly first: number; readonly last: number } | null;
  readonly titleCols?: { readonly first: number; readonly last: number } | null;
  readonly fitWidth?: boolean;
  readonly landscape?: boolean;
  readonly page?: Partial<PageSettings>;
}
/**
 * Whole rows given a height in points, kept as one set by hand, or "fit": as tall as their text, for Excel to fit again;
 * or whole rows or columns hidden, or shown again.
 */
export type LinesSet = { readonly range: RangeAt } & (
  | { readonly height: number | "fit" }
  | { readonly hidden: boolean }
);
export interface FormatCells {
  readonly op: "format";
  readonly targets: readonly FormatTarget[];
  readonly lines?: readonly LinesSet[];
  readonly freeze?: FreezePanes;
  readonly print?: PrintSetup;
  readonly rules?: readonly RuleMove[];
}
/**
 * What a validation lets its cells take, as the file holds it: between two bounds or on one side of one, by a formula of
 * one's own, or a list's choices. A number stands as it is, a day and a time as Excel counts them, a formula with its =.
 */
export interface CellsTake {
  readonly type: "whole" | "decimal" | "date" | "time" | "textLength" | "custom" | "list";
  /** Of the attribute's words, "greaterThan"; null for a formula of one's own and for a list. */
  readonly operator: string | null;
  readonly formula1: string;
  readonly formula2: string | null;
}
/** What Excel shows beside a cell with a validation: a hint as somebody picks it, and the error as an entry is refused; null for none, and what is left out stays. */
export interface TakesSaid {
  readonly hint?: string | null;
  readonly error?: string | null;
}
/**
 * A conditional format or a drop-down list moved to other cells: `from` its areas as the file holds them, `to`
 * the areas it covers after; no area removes it. No `from` area: a new drop-down list on `to`, offering `list`, or a
 * new conditional format of `make`. "filter": the sheet's filter buttons, one area each side. "merge":
 * the cells of `to` merged into one, or, with none, those of `from` parted.
 */
export interface RuleMove {
  readonly kind: "conditional" | "validation" | "filter" | "merge";
  readonly sheet: SheetKey;
  readonly from: readonly RangeAt[];
  /** Which of several rules on the cells `from` it is, from 0 in the file's order; none: the first. */
  readonly nth?: number;
  readonly to: readonly RangeAt[];
  /** A drop-down list's new choices as Excel writes its formula1: `"Yes,No"` typed in, or a range or a name. */
  readonly list?: string;
  /** What the cells of a new validation take, or of one that stands from now on, and what it says beside them. */
  readonly takes?: CellsTake;
  readonly says?: TakesSaid;
  /** A new conditional format's rules; with `from`, each of its rules in order, null for one that stays as it is. */
  readonly make?: readonly (NewRule | null)[];
  /** The priority a new conditional format takes, the rules from it on going after it; none: after every rule. */
  readonly first?: number;
}
export type TabOp =
  | {
      readonly op: "add_sheet";
      readonly name: string;
      readonly after: SheetKey | null;
      /** The sheet it is a copy of; `empty`: with that sheet's typed numbers emptied. */
      readonly like?: { readonly sheet: SheetKey; readonly empty: boolean };
    }
  | { readonly op: "rename_sheet"; readonly sheet: SheetKey; readonly to: string }
  /** after null: first. */
  | { readonly op: "move_sheet"; readonly sheet: SheetKey; readonly after: SheetKey | null }
  /** `breaks`: as a delete of lines. */
  | { readonly op: "delete_sheet"; readonly sheet: SheetKey; readonly expectUsed: string; readonly breaks?: true }
  | { readonly op: "hide_sheet" | "unhide_sheet"; readonly sheet: SheetKey }
  /** The sheet the workbook opens on. */
  | { readonly op: "open_sheet"; readonly sheet: SheetKey };

/** A scatter's categories are its x values, numbers, and each series' values its y values. */
export type ChartKind = "column" | "bar" | "line" | "pie" | "area" | "scatter";
/**
 * Series drawn one on another, so a category's bar or area is their total; percent: each category's stack fills the
 * axis, its series as shares. c:grouping stacked and percentStacked (ECMA-376 21.2.2.76).
 */
export type ChartStack = "stacked" | "percent";
/** values: one row or one column of cells. name: the cell that names the series, or its text. */
export interface ChartSeriesIn {
  readonly values: RangeAt;
  readonly name?: CellAt | { readonly text: string };
}
/** A chart's axis titles: each a text, null for none; undefined keeps an edited chart's. */
export interface ChartAxesIn {
  readonly categories?: string | null;
  readonly values?: string | null;
}
/** What a chart of columns, lines or areas draws a series as. */
export type ChartSeriesKind = "column" | "line" | "area";
/** What one series of such a chart is drawn as, and whether on a second value axis, at the right. */
export interface ChartSeriesPlace {
  readonly as: ChartSeriesKind;
  readonly second: boolean;
}
/** Where a chart's legend sits, as c:legendPos holds it: right, top, left, bottom, top right (ECMA-376 21.2.2.95). */
export type ChartLegendAt = "r" | "t" | "l" | "b" | "tr";
/**
 * The end a bar chart draws its first category at: top, its category axis's c:orientation maxMin, the value axis
 * crossing it at its maximum so the values stay at the bottom; bottom, minMax, Excel's own (ECMA-376 21.2.2.130).
 */
export type ChartFirstAt = "top" | "bottom";
/** Where the category axis's labels sit, as c:tickLblPos holds it (ECMA-376 21.2.2.207). */
export type ChartTickLabels = "nextTo" | "low" | "high" | "none";
/**
 * A chart's legend and its category labels' place, set by a folder's save, not by sheet.chart's wire: legend
 * null takes the legend off; each undefined keeps an edited chart's, and gives a new chart the default.
 */
export interface ChartLookIn {
  readonly legend?: ChartLegendAt | null;
  readonly tickLabels?: ChartTickLabels;
  /** The end a bar chart draws its first category at; undefined keeps an edited chart's, top for a new one. */
  readonly firstAt?: ChartFirstAt;
  /** The way an edited bar or column chart's bars run from now on: lying, a bar chart, or standing, a column chart. */
  readonly turn?: "bar" | "column";
  /** A bar, column or area chart's series stacked; null draws them side by side. */
  readonly stack?: ChartStack | null;
  /** Each series' place, in the order of the op's series, or of the chart's where the op has none. */
  readonly places?: readonly ChartSeriesPlace[];
  /** Each point's value written at it; undefined keeps an edited chart's, and gives a new one its neighbour's. */
  readonly labels?: boolean;
  /** Whether each series' points are labelled, in their order, where some are and some are not. */
  readonly seriesLabels?: readonly boolean[];
  /** Each series' colour, a theme colour's name or six hex digits, in their order; null keeps it. */
  readonly seriesColours?: readonly (string | null)[];
  readonly dress?: ChartDress;
  /** What the chart says, for a reader who cannot see it; null for none. */
  readonly alt?: string | null;
}
/**
 * A chart on a sheet. chart: its number on the sheet, from 1, as a read lists it; expect: its title now, or
 * "untitled", so a wrong number is refused. at: the cells it covers; null places it beside the sheet's content.
 * numberFormat: the value axis's format code; null shows the values' own format.
 */
export type ChartOp =
  | (ChartLookIn & {
      readonly op: "add_chart";
      readonly sheet: SheetKey;
      readonly kind: ChartKind;
      readonly title: string | null;
      readonly categories: RangeAt | null;
      readonly series: readonly ChartSeriesIn[];
      readonly at: RangeAt | null;
      readonly axes?: ChartAxesIn;
      readonly numberFormat?: string | null;
      /** The categories the chart answers with, drawn in the accent colour and the rest grey; a bar or column chart. */
      readonly mark?: readonly string[];
    })
  | (ChartLookIn & {
      readonly op: "edit_chart";
      readonly sheet: SheetKey;
      readonly chart: number;
      readonly expect: string;
      /** The cells it moves to, or its new top-left cell. */
      readonly at?: RangeAt;
      readonly title?: string | null;
      readonly categories?: RangeAt | null;
      readonly series?: readonly ChartSeriesIn[];
      readonly axes?: ChartAxesIn;
      readonly numberFormat?: string | null;
    })
  | {
      readonly op: "delete_chart";
      readonly sheet: SheetKey;
      readonly chart: number;
      readonly expect: string;
    };
