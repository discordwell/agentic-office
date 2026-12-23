// The workbook generator's own model: what a family builds and the writer writes. It never imports the core or
// the bench's reader, so neither is tested on its own output.
import { cellName, columnName } from "./a1.ts";
import type { StyleName } from "./styles.ts";

export type Scalar = number | string | boolean;
export interface ErrorValue {
  readonly error: string;
}
export interface Run {
  readonly text: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
}

/** A formula's storage beyond its text: a shared group, a legacy or dynamic array, or a data table. */
export type FormulaStore =
  | { readonly kind: "shared"; readonly si: number; readonly ref: string | null }
  | { readonly kind: "array"; readonly ref: string; readonly dynamic: boolean }
  | {
      readonly kind: "dataTable";
      readonly ref: string;
      readonly r1: string;
      readonly r2: string | null;
      readonly dt2D: boolean;
      readonly dtr: boolean;
    };

/**
 * A cell's own look, for a book the fixed style table cannot dress: a font, a fill, a number format, a border, an
 * alignment. Each distinct look is one cellXfs entry after the table's, so a book with none writes the same bytes.
 */
export interface XStyle {
  readonly font?: {
    readonly name?: string;
    readonly size?: number;
    readonly bold?: boolean;
    readonly italic?: boolean;
    /** RGB hex. */
    readonly color?: string;
  };
  /** A solid fill, RGB hex. */
  readonly fill?: string;
  readonly numFmt?: string;
  readonly border?: "thin" | "top" | "bottom";
  readonly align?: "left" | "center" | "right";
  readonly wrap?: boolean;
  /** Where the text stands in a row higher than it; the foot where nothing is said. */
  readonly vertical?: "top" | "center";
}
/** A conditional format's look beyond alert, good and bold: a fill and a font colour, RGB hex. */
export interface XDxf {
  readonly fill?: string;
  readonly color?: string;
  readonly bold?: boolean;
}

export interface XCell {
  /** A constant, or a formula's cached value; undefined writes no `<v>`. */
  readonly v?: Scalar | ErrorValue;
  /** A formula's text without "=". A shared follower and a data table hold "". */
  readonly f?: string;
  readonly store?: FormulaStore;
  readonly s?: StyleName | XStyle;
  readonly inline?: boolean;
  readonly runs?: readonly Run[];
  /** A member of an array or data table range: only its value is stored. */
  readonly member?: boolean;
}

export interface XRule {
  readonly sqref: string;
  /** An expression rule's formula, written for the top-left cell of the first range. */
  readonly formula: string;
  readonly dxf: "alert" | "good" | "bold" | XDxf;
}
export interface XValidation {
  readonly sqref: string;
  readonly type: "list" | "whole" | "decimal";
  readonly formula1: string;
  readonly formula2?: string;
}
export interface XHyperlink {
  readonly ref: string;
  readonly display: string;
  readonly location?: string;
  readonly target?: string;
}
export interface XTableColumn {
  readonly name: string;
  readonly calculated?: string;
  readonly totalsFunction?: "sum" | "count";
  readonly totalsLabel?: string;
}
export interface XTable {
  readonly name: string;
  readonly ref: string;
  readonly totals: boolean;
  readonly columns: readonly XTableColumn[];
}
export interface XNote {
  readonly ref: string;
  readonly author: string;
  readonly text: string;
}
export interface XChart {
  readonly title: string;
  /** Columns and rows from 0, as xdr:from and xdr:to store them. */
  readonly from: readonly [number, number];
  readonly to: readonly [number, number];
  readonly series: readonly { readonly name: string; readonly cat: string; readonly val: string }[];
  /** The cached points of each series' categories and values, in order. */
  readonly cache: readonly { readonly cat: readonly string[]; readonly val: readonly number[] }[];
  /** Each series' fill as RGB hex. Absent, the series name none, and LibreOffice 26.8 draws them with no bars: the
   * generator writes no theme part to take a colour from. */
  readonly fill?: string;
  /** Each series' own fill, by series; a series past the list takes `fill`. */
  readonly fills?: readonly string[];
}
/** A picture anchored over cells, such as a logo: PNG bytes, columns and rows from 0. */
export interface XPicture {
  readonly name: string;
  readonly descr: string;
  readonly png: Uint8Array;
  readonly from: readonly [number, number];
  readonly to: readonly [number, number];
}
/** Excel 2010's line sparklines: each draws the range `data` in the cell `ref`. */
export interface XSparklines {
  /** RGB hex of the line. */
  readonly color: string;
  readonly lines: readonly { readonly ref: string; readonly data: string }[];
}

export class XSheet {
  readonly cells: Map<number, Map<number, XCell>> = new Map();
  readonly cols: { min: number; max: number; width: number; hidden?: boolean }[] = [];
  readonly hiddenRows: Set<number> = new Set();
  state: "visible" | "hidden" | "veryHidden" = "visible";
  freeze: { readonly rows: number; readonly cols: number } | null = null;
  readonly merges: string[] = [];
  readonly conditional: XRule[] = [];
  readonly x14Conditional: XRule[] = [];
  readonly validations: XValidation[] = [];
  readonly x14Validations: XValidation[] = [];
  readonly hyperlinks: XHyperlink[] = [];
  autoFilter: string | null = null;
  readonly tables: XTable[] = [];
  readonly notes: XNote[] = [];
  chart: XChart | null = null;
  readonly pictures: XPicture[] = [];
  readonly sparklines: XSparklines[] = [];
  readonly name: string;

  constructor(name: string) {
    this.name = name;
  }

  put(row: number, col: number, cell: XCell): void {
    let line = this.cells.get(row);
    if (line === undefined) {
      line = new Map();
      this.cells.set(row, line);
    }
    line.set(col, cell);
  }

  get(row: number, col: number): XCell | undefined {
    return this.cells.get(row)?.get(col);
  }

  /** Values from column `col` on, left to right; null leaves a cell out. */
  line(row: number, col: number, cells: readonly (XCell | null)[]): void {
    cells.forEach((c, i) => {
      if (c !== null) this.put(row, col + i, c);
    });
  }

  /** Rows in order, each with its cells in column order. */
  rows(): [number, [number, XCell][]][] {
    return [...this.cells.entries()]
      .sort(([a], [b]) => a - b)
      .map(([r, line]) => [r, [...line.entries()].sort(([a], [b]) => a - b)]);
  }

  /** The used range as "A1:F9", or null for an empty sheet. */
  dimension(): string | null {
    const rows = [...this.cells.keys()];
    const cols = [...this.cells.values()].flatMap((l) => [...l.keys()]);
    if (rows.length === 0) return null;
    const tl = cellName(Math.min(...rows), Math.min(...cols));
    const br = cellName(Math.max(...rows), Math.max(...cols));
    return tl === br ? tl : `${tl}:${br}`;
  }
}

export interface XName {
  readonly name: string;
  readonly formula: string;
  /** The index of the sheet a local name belongs to. */
  readonly local?: number;
  readonly hidden?: boolean;
}

export interface XBook {
  readonly title: string;
  readonly sheets: readonly XSheet[];
  readonly names: readonly XName[];
  readonly date1904: boolean;
}

/** A sheet-qualified reference, quoted when the name needs it. */
export function qualified(sheet: string, ref: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet)
    ? `${sheet}!${ref}`
    : `'${sheet.replaceAll("'", "''")}'!${ref}`;
}

/** An absolute range "$A$5:$A$9". */
export function absolute(top: number, left: number, bottom: number, right: number): string {
  const one = (r: number, c: number): string => `$${columnName(c)}$${r}`;
  return top === bottom && left === right
    ? one(top, left)
    : `${one(top, left)}:${one(bottom, right)}`;
}
