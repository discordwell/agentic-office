// Where a sheet's folder file reads a row a line: the rows of each data region the workbook engine finds
// (core/regions), a table or a header over typed columns, joined where they share rows and widened to every column
// those rows fill, so a row line holds its whole row, and carried on past the empty rows that end a region where the
// list goes on under them (carried-on.ts). Each formula that two or more data rows in a row share down a
// column is written once for each such run of rows, as a range line, and its cells read `→ value`, whichever of the
// column's formulas it is; a range line never covers a cell that does not hold its formula. Everything else is a cell
// a line.
import { regionsOf, rowsBetween } from "../../core/regions/index.ts";
import { startXf } from "../../core/sheet-ops/index.ts";
import type { CellModel, SheetModel, StyleTable, WorkbookModel } from "../../core/sml/index.ts";
import { endOf } from "./carried-on.ts";
import { sideLists, type SideList } from "./side-lists.ts";

/** Two or more data rows in a row of a block whose cells in one column hold one formula: a range line's area. */
export interface ColumnRun {
  readonly col: number;
  readonly first: number;
  readonly last: number;
}

/** The runs of consecutive rows among `rows`, which are in order. */
export function runsIn(rows: readonly number[]): [number, number][] {
  const out: [number, number][] = [];
  for (const row of rows) {
    const last = out.at(-1);
    if (last !== undefined && last[1] + 1 === row) last[1] = row;
    else out.push([row, row]);
  }
  return out;
}

export interface Block {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
  /** The header row, when a region names one; its line is a row line too. */
  readonly header: number | null;
  /** Its data rows, first and last: neither its header nor its total rows. */
  readonly data: { readonly first: number; readonly last: number };
  /** The table that covers the block, by name. */
  readonly table: string | null;
  /** The runs its range lines cover, by column, then top to bottom. */
  readonly formulas: readonly ColumnRun[];
  /**
   * The columns whose cell right under the block has no look of its own while the block's last row's has one, which a
   * row line written there takes (row-below.ts); none under a total row.
   */
  readonly below: readonly number[];
  /**
   * The number format of each column whose last two rows show numbers in it, other than General, while the cell right
   * under the block has no look of its own: a number or formula written there takes it (row-below.ts), under a total
   * row too, whose number format is its column's.
   */
  readonly numbers: ReadonlyMap<number, string>;
  /** The lists that share its rows side by side, from the left; none where it is one list (side-lists.ts). */
  readonly lists: readonly SideList[];
}

/** At least this many data rows make a region a block: fewer read as well a cell a line. */
const ROWS = 2;

/** A cell that holds an input or a cached value. */
export const filled = (c: CellModel): boolean => c.input.kind !== "empty" || c.cached !== null;

interface Span {
  top: number;
  bottom: number;
  header: number | null;
  data: { first: number; last: number };
  table: string | null;
}

function spansOf(sheet: SheetModel, model: WorkbookModel): Span[] {
  const spans: Span[] = [];
  const regions = regionsOf(sheet, model)
    .filter((r) => r.source !== "form" && r.confidence === "high")
    .filter((r) => r.data.last - r.data.first + 1 >= ROWS && r.range.right > r.range.left)
    .toSorted((a, b) => a.range.top - b.range.top);
  for (const r of regions) {
    const top = r.headerRow ?? r.data.first;
    const bottom = r.totalRow ?? r.data.last;
    const table = r.source === "excel_table" ? String(r.id) : null;
    const last = spans.at(-1);
    if (last !== undefined && top <= last.bottom) {
      last.bottom = Math.max(last.bottom, bottom);
      last.data.last = Math.max(last.data.last, r.data.last);
      last.table ??= table;
    } else spans.push({ top, bottom, header: r.headerRow, data: { ...r.data }, table });
  }
  for (const [k, s] of spans.entries()) {
    if (s.table !== null) continue;
    const to = endOf(sheet, model, s.data.first, { bottom: s.bottom, data: s.data.last }, spans[k + 1]?.top ?? Infinity);
    s.bottom = to.bottom;
    s.data.last = to.data;
  }
  return spans;
}

/** The runs of two or more data rows in a row whose cells in the column hold one formula, each formula of the column. */
function columnRuns(sheet: SheetModel, col: number, span: Span): ColumnRun[] {
  const out: ColumnRun[] = [];
  let run: { first: number; last: number; relative: string } | null = null;
  const close = (): void => {
    if (run !== null && run.last > run.first) out.push({ col, first: run.first, last: run.last });
    run = null;
  };
  for (let row = span.data.first; row <= span.data.last; row++) {
    const relative = ownForm(sheet.cells.get(row, col));
    if (run !== null && run.relative === relative) run.last = row;
    else {
      close();
      if (relative !== null) run = { first: row, last: row, relative };
    }
  }
  close();
  return out;
}

/** The relative form of a cell's own formula, one a fill writes; null for none, and for an array's or a data table's. */
function ownForm(c: CellModel | undefined): string | null {
  const f = c?.formula;
  if (c === undefined || f == null || c.role !== "own") return null;
  return f.storage === "array" || f.storage === "dynamic_array" || f.storage === "data_table" ? null : f.relative;
}

/** The block's columns that a row right under it takes the look of the row above in. */
function belowOf(sheet: SheetModel, span: Pick<Span, "bottom" | "data">, left: number, right: number): number[] {
  if (span.bottom > span.data.last) return [];
  const look = (row: number, col: number): number => startXf(sheet, { sheet: sheet.key, row, col });
  const out: number[] = [];
  for (let col = left; col <= right; col++)
    if (look(span.bottom, col) !== 0 && look(span.bottom + 1, col) === 0) out.push(col);
  return out;
}

/** The block's columns whose last two rows show numbers in one number format, other than General, by that format. */
function numbersOf(sheet: SheetModel, model: WorkbookModel, span: Pick<Span, "bottom">, cols: readonly [number, number]): Map<number, string> {
  const at = (row: number, col: number): { readonly xf: ReturnType<typeof startXf>; readonly n: boolean } => ({
    xf: startXf(sheet, { sheet: sheet.key, row, col }),
    n: sheet.cells.get(row, col)?.cached?.kind === "number",
  });
  const out = new Map<number, string>();
  for (let col = cols[0]; col <= cols[1]; col++) {
    const [last, above, under] = [at(span.bottom, col), at(span.bottom - 1, col), at(span.bottom + 1, col)];
    const code = model.styles.xf(last.xf)?.code ?? "General";
    const same = code === (model.styles.xf(above.xf)?.code ?? "General");
    if (last.n && above.n && same && code !== "General" && Number(under.xf) === 0) out.set(col, code);
  }
  return out;
}

/**
 * Each row outside blocks that holds a cell, by row: where it ends a run of two rows or more and the row under it holds
 * none, the columns whose cell in it has a look of its own that the cell above shares while the cell right under it
 * has none, which a row line written there takes (row-below.ts); else none. A last row whose look is its own, as a
 * total's, gives none in those columns.
 */
export function looseLooks(sheet: SheetModel, rows: readonly number[]): Map<number, number[]> {
  const held = new Set(rows);
  const look = (row: number, col: number): number => startXf(sheet, { sheet: sheet.key, row, col });
  const out = new Map<number, number[]>();
  const kept = (row: number, col: number): boolean =>
    look(row, col) !== 0 && look(row, col) === look(row - 1, col) && look(row + 1, col) === 0;
  for (const row of rows) {
    const last = held.has(row - 1) && !held.has(row + 1);
    const cols = last ? sheet.cells.row(row).filter(filled).map((c) => c.at.col) : [];
    out.set(row, cols.filter((col) => kept(row, col)));
  }
  return out;
}

export const blockOf = (blocks: readonly Block[], row: number): Block | undefined =>
  blocks.find((b) => row >= b.top && row <= b.bottom);

/** The blocks told last of a sheet's drafts, by the cells of its first row, which a draft shares with the one before. */
const LAST = new WeakMap<readonly CellModel[], { readonly sheet: SheetModel; readonly styles: StyleTable; readonly blocks: readonly Block[] }>();

/** The sheet's blocks, top to bottom; their rows hold no line of another form. */
export function blocksOf(sheet: SheetModel, model: WorkbookModel): readonly Block[] {
  if (sheet.kind !== "worksheet") return [];
  const { styles } = model;
  const first = sheet.cells.row(sheet.cells.rowNumbers()[0] ?? 0);
  const last = LAST.get(first);
  // Where its regions lie as they lay, so do its blocks; lists side by side are told by their words too.
  const same = last !== undefined && last.blocks.every((b) => b.lists.length === 0) && rowsBetween(last, { sheet, styles }) !== null;
  const blocks = same
    ? last.blocks.map((b): Block => ({ ...b, below: belowOf(sheet, b, b.left, b.right), numbers: numbersOf(sheet, model, b, [b.left, b.right]) }))
    : blocksAnew(sheet, model);
  LAST.set(first, { sheet, styles, blocks });
  return blocks;
}

function blocksAnew(sheet: SheetModel, model: WorkbookModel): Block[] {
  return spansOf(sheet, model).flatMap((span) => {
    let [left, right] = [Number.MAX_SAFE_INTEGER, 0];
    for (let row = span.top; row <= span.bottom; row++)
      for (const c of sheet.cells.row(row))
        if (filled(c)) [left, right] = [Math.min(left, c.at.col), Math.max(right, c.at.col)];
    if (right === 0) return [];
    const formulas: ColumnRun[] = [];
    for (let col = left; col <= right; col++) formulas.push(...columnRuns(sheet, col, span));
    return [
      {
        top: span.top,
        bottom: span.bottom,
        left,
        right,
        header: span.header,
        data: span.data,
        table: span.table,
        formulas,
        below: belowOf(sheet, span, left, right),
        numbers: numbersOf(sheet, model, span, [left, right]),
        lists: sideLists(sheet, model, { top: span.top, bottom: span.bottom, left, right, data: span.data }),
      },
    ];
  });
}
