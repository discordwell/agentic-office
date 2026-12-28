// A sheet's filled cells by row, as detection scans them.
import { once, type CellModel, type SheetModel, type StyleTable } from "../sml/index.ts";
import type { XfIndex } from "@agentic-office/types";
import { isFilled, isHeading, textOf } from "./grid.ts";
import { isSeen, seenIn, type Seen } from "./seen.ts";

/** The filled cells of a row between two columns, from the left: good until the next line is asked for. */
export interface Line {
  count: number;
  readonly cols: number[];
  /** What seen.ts tells of each. */
  readonly codes: number[];
  readonly xfs: number[];
}

export interface Grid {
  readonly sheet: SheetModel;
  readonly styles: StyleTable;
  /** Rows that hold a filled cell, ascending. */
  readonly rows: readonly number[];
  /** The row's filled cells in column order. */
  filled(row: number): readonly CellModel[];
  line(row: number, left: number, right: number): Line;
  isBold(xf: number): boolean;
  /** The rows whose numbers were found to count up as they were looked at for a heading (numbered.ts). */
  readonly counting: Set<number>;
  /** Whether a cell lies under a merge whose top-left cell is filled. */
  merged(row: number, col: number): boolean;
}

/** The place of the first of some rows, ascending, that is `row` or under it. */
export function placeFrom(rows: ArrayLike<number>, row: number): number {
  let [low, high] = [0, rows.length];
  while (low < high) {
    const mid = (low + high) >> 1;
    if ((rows[mid] ?? 0) < row) low = mid + 1;
    else high = mid;
  }
  return low;
}

class SheetGrid implements Grid {
  readonly sheet: SheetModel;
  readonly styles: StyleTable;
  readonly rows: readonly number[];
  readonly counting: Set<number> = new Set();
  readonly #parts: readonly Seen[];
  /** The last row of each part. */
  readonly #ends: readonly number[];
  readonly #bold = new Map<number, boolean>();
  readonly #line: Line = { count: 0, cols: [], codes: [], xfs: [] };
  // Where the row asked for last stands: the next one is most often the next asked for.
  #part = 0;
  #at = 0;

  constructor(sheet: SheetModel, styles: StyleTable) {
    this.sheet = sheet;
    this.styles = styles;
    this.#parts = sheet.cells.parts.map((p) => seenIn(p, styles)).filter((s) => s.rows.length > 0);
    this.#ends = this.#parts.map((s) => s.rows[s.rows.length - 1] ?? 0);
    this.rows = this.#parts.length === 1 ? (this.#parts[0]?.filled ?? []) : this.#parts.flatMap((s) => s.filled);
  }

  filled(row: number): readonly CellModel[] {
    return this.sheet.cells.row(row).filter(isFilled);
  }

  line(row: number, left: number, right: number): Line {
    const line = this.#line;
    line.count = 0;
    const seen = this.#seek(row);
    if (seen === undefined) return line;
    for (let n = seen.first[this.#at] ?? 0; n < (seen.first[this.#at + 1] ?? 0); n++) {
      const [code, col] = [seen.codes[n] ?? 0, seen.cols[n] ?? 0];
      if (!isSeen(code) || col < left || col > right) continue;
      const k = line.count++;
      line.cols[k] = col;
      line.codes[k] = code;
      line.xfs[k] = seen.xfs[n] ?? 0;
    }
    return line;
  }

  /** The part that holds the row, whose place in it `#at` is then. */
  #seek(row: number): Seen | undefined {
    let seen = this.#parts[this.#part];
    if (seen === undefined || row > (this.#ends[this.#part] ?? 0) || row < (seen.rows[0] ?? 0)) {
      this.#part = placeFrom(this.#ends, row);
      this.#at = 0;
      seen = this.#parts[this.#part];
    }
    if (seen === undefined || seen.rows[this.#at] === row) return seen;
    this.#at = seen.rows[this.#at + 1] === row ? this.#at + 1 : placeFrom(seen.rows, row);
    return seen.rows[this.#at] === row ? seen : undefined;
  }

  isBold(xf: number): boolean {
    const known = this.#bold.get(xf);
    if (known !== undefined) return known;
    const is = this.styles.classOf(xf as XfIndex)?.font.bold === true;
    this.#bold.set(xf, is);
    return is;
  }

  merged(row: number, col: number): boolean {
    return this.sheet.merges.some(
      (m) =>
        row >= m.top &&
        row <= m.bottom &&
        col >= m.left &&
        col <= m.right &&
        isFilled(this.sheet.cells.get(m.top, m.left)),
    );
  }
}

export const gridOf = (sheet: SheetModel, styles: StyleTable): Grid => once(sheet, "grid", [styles], () => new SheetGrid(sheet, styles));

/** Every filled cell can head a column, and there are at least `min` of them. */
export function allHeadings(g: Grid, cells: readonly CellModel[], min: number): boolean {
  return cells.length >= min && cells.every((c) => isHeading(c, g.styles));
}

/** A row whose one filled cell is text: a section heading, a title or a note. */
export function labelOnly(cells: readonly CellModel[]): boolean {
  return cells.length === 1 && textOf(cells[0]) !== null;
}

/** What sets a cell apart: bold, and its fill. */
export function apart(styles: StyleTable, c: CellModel): string {
  const style = styles.classOf(c.xf);
  return `${style?.font.bold === true ? "bold" : ""} ${style?.fill ?? ""}`.trim();
}
