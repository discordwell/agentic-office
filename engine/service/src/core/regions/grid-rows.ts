// A sheet's filled cells by row, as detection scans them, with the kind each cell has for typing a column.
// Statistical tables mark a suppressed or missing value with a symbol, and often store numbers as text, so for
// typing a mark counts as no value and a number's text as a number (inferred from published government tables).
import type { CellModel, SheetModel, StyleTable } from "../sml/model.ts";
import { isFilled, isHeading, kindOf, numericText, textOf, type CellKind } from "./grid.ts";

export type TypingKind = CellKind | "missing";

// Marks published government tables use, among them x and – (Canada), - and NIL (Queensland), n/a (CRTC).
const MISSING = /^(?:x|X|–|—|-|\.\.|\.\.\.|…|n\/a|N\/A|n\.a\.|NA|na|NIL|nil|np|nd|\*)$/u;
export function typingKind(c: CellModel, styles: StyleTable): TypingKind {
  const text = textOf(c);
  if (text === null) return kindOf(c, styles);
  const had = OF_TEXTS.get(text);
  if (had !== undefined) return had;
  const kind = MISSING.test(text) ? "missing" : numericText(text) ? "number" : "text";
  if (OF_TEXTS.size >= MOST_TEXTS) OF_TEXTS.clear();
  OF_TEXTS.set(text, kind);
  return kind;
}
/** The kinds of the texts asked for last: a column says a few over and over, and is asked for them several times. */
const OF_TEXTS = new Map<string, TypingKind>();
const MOST_TEXTS = 10_000;

export interface Grid {
  readonly sheet: SheetModel;
  readonly styles: StyleTable;
  /** Rows that hold a filled cell, ascending. */
  readonly rows: readonly number[];
  /** The row's filled cells in column order. */
  filled(row: number): readonly CellModel[];
  /** The rows whose numbers were found to count up as they were looked at for a heading (numbered.ts). */
  readonly counting: Set<number>;
  /** Whether a cell lies under a merge whose top-left cell is filled. */
  merged(row: number, col: number): boolean;
}

class SheetGrid implements Grid {
  readonly sheet: SheetModel;
  readonly styles: StyleTable;
  readonly rows: readonly number[];
  readonly counting: Set<number> = new Set();
  readonly #filled = new Map<number, readonly CellModel[]>();

  constructor(sheet: SheetModel, styles: StyleTable) {
    this.sheet = sheet;
    this.styles = styles;
    const rows: number[] = [];
    for (const r of sheet.cells.rowNumbers()) {
      const cells = sheet.cells.row(r).filter(isFilled);
      if (cells.length === 0) continue;
      rows.push(r);
      this.#filled.set(r, cells);
    }
    this.rows = rows;
  }

  filled(row: number): readonly CellModel[] {
    return this.#filled.get(row) ?? [];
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

/** The grids made last, held no longer than somebody uses one: each has all cells of its sheet. */
const grids = new WeakMap<SheetModel, WeakRef<Grid>>();
export function gridOf(sheet: SheetModel, styles: StyleTable): Grid {
  const had = grids.get(sheet)?.deref();
  if (had !== undefined && had.styles === styles) return had;
  const g = new SheetGrid(sheet, styles);
  grids.set(sheet, new WeakRef(g));
  return g;
}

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
