// A row line written right under a block's last row, where the folder showed no row, is a row of that block, and so is
// each row line written right under such a one: its cells are read from the block's left column, and the row takes the
// looks of the block's last row, as a `+ |` line's row takes the looks of the row above it, in each column of the block
// whose cell right under it has no look of its own. A block that ends in a total row takes none: a row under its total
// is no row of its data, and the receipt's `like` advice stands. Rows the folder showed a cell a line are as one block
// once the file writes them as row lines: a row line written under their last row, which the file writes as a row
// line too, takes the looks that row and the row above share.
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { blockOf, type Block } from "./blocks.ts";
import type { Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, rowKey } from "./sheet.ts";

/** What tells the column a row line starts at: the layout, the file's row lines and the headings over them. */
export type RowsRead = Pick<Ctx, "base" | "rows" | "aboveRun" | "under">;

/**
 * The block whose last row is right above `row`, or above the run of row lines the file writes where the folder showed
 * none that ends right above it, when the folder showed no row line at `row`.
 */
export function blockAbove(c: RowsRead, row: number): Block | undefined {
  const shown = (n: number): boolean => c.base.entries.has(rowKey(n));
  if (shown(row)) return undefined;
  let last = row - 1;
  // A row above in the same run has found the run's end before: a sheet of new rows is read from its top down.
  while (c.rows.has(last) && !shown(last)) last = c.aboveRun.get(last) ?? last - 1;
  c.aboveRun.set(row, last);
  return c.base.blocks.find((b) => b.bottom === last);
}

/**
 * The column a row line of the file at `row` starts at: its row's line's in the layout, else its block's left one, else
 * the one the heading over its line names, else that of the block right above it.
 */
export function lineLeft(c: RowsRead, row: number): number {
  const e = c.base.entries.get(rowKey(row));
  if (e?.kind === "row") return e.left;
  return blockOf(c.base.blocks, row)?.left ?? c.under.get(row)?.left ?? blockAbove(c, row)?.left ?? 1;
}

/** Whether a row line of the file reaches the cell: a cell line of it the file no longer holds is that line's now. */
export function inRowLine(c: Ctx, row: number, col: number): boolean {
  const cells = c.rows.get(row);
  const left = lineLeft(c, row);
  return cells !== undefined && col >= left && col < left + cells.length;
}

/** The looks of the block's last row for a row line written under block `b`: one `like` for each column that takes one. */
export function looksFromAbove(c: Ctx, p: Extract<Parsed, { kind: "row" }>, b: Block): void {
  if (p.cells.every((t) => t === "")) return;
  for (const col of b.below)
    c.edits.push({
      kind: "look",
      sheet: c.sheet,
      target: { range: cellKey(p.row, col), like: cellKey(b.bottom, col) },
      from: { file: c.path, lines: [p.line], before: "", after: `looks from row ${b.bottom}` },
    });
}

/**
 * The looks a row line written where the folder showed no cell takes from rows the folder showed a cell a line, the
 * file writing them as row lines down to it: the looks their last row and the row above share (blocks.ts looseLooks).
 */
export function looksFromCells(c: Ctx, p: Extract<Parsed, { kind: "row" }>): void {
  if (p.cells.every((t) => t === "") || c.base.loose.has(p.row)) return;
  const row = looseAbove(c).get(p.row - 1);
  if (row === undefined) return;
  const left = lineLeft(c, p.row);
  for (const col of (c.base.loose.get(row) ?? []).filter((k) => k >= left && k < left + p.cells.length))
    c.edits.push({
      kind: "look",
      sheet: c.sheet,
      target: { range: cellKey(p.row, col), like: cellKey(row, col) },
      from: { file: c.path, lines: [p.line], before: "", after: `looks from row ${row}` },
    });
}

/** The nearest row the folder showed a cell a line, at or above each row of a run of the file's row lines: found once a file. */
const looseRows = new WeakMap<Ctx["rows"], ReadonlyMap<number, number>>();
function looseAbove({ rows, base }: Ctx): ReadonlyMap<number, number> {
  const known = looseRows.get(rows);
  if (known !== undefined) return known;
  const found = new Map<number, number>();
  if (base.loose.size > 0)
    for (const row of [...rows.keys()].sort((a, b) => a - b)) {
      const at = base.loose.has(row) ? row : found.get(row - 1);
      if (at !== undefined) found.set(row, at);
    }
  looseRows.set(rows, found);
  return found;
}

/**
 * The number format a number or formula written in a new cell at `row`, `col` takes from the block right above, where
 * its column shows numbers in one (blocks.ts numbers): `D8: =C8/B8-1 → 5.9%` under a column shown 0.0% reads 5.9%, as a
 * `+ |` row's cell would. A row line's cell that takes the whole look of the row above (looksFromAbove) is left to it.
 */
export function numberFromAbove(c: Ctx, p: Parsed, at: string): void {
  const a = parseA1(at);
  const [row, col] = a.ok ? [a.range.top, a.range.left] : [0, 0];
  const b = a.ok ? blockAbove(c, row) : undefined;
  const code = b?.numbers.get(col);
  if (b === undefined || code === undefined || (p.kind === "row" && b.below.includes(col))) return;
  const above = cellKey(b.bottom, col);
  c.edits.push({
    kind: "look",
    sheet: c.sheet,
    target: { range: at, numberFormat: code },
    from: { file: c.path, lines: [p.line], before: "", after: `number ${code} from ${above}` },
  });
}

/** A new range line's columns right under a block, each of whose cells was `empty`: each takes the number format too. */
export function rangeFromAbove(c: Ctx, p: Parsed, area: Area, empty: (row: number, col: number) => boolean): void {
  if (blockAbove(c, area.top) === undefined) return;
  for (let col = area.left; col <= area.right; col++) {
    let fresh = true;
    for (let row = area.top; row <= area.bottom && fresh; row++) fresh = empty(row, col);
    if (fresh) numberFromAbove(c, p, formatA1({ ...area, left: col, right: col }, null));
  }
}

/** A look's area on its sheet, where it names one. */
function lookArea(e: SheetEdit): { readonly sheet: string; readonly area: Area } | null {
  if (e.kind !== "look") return null;
  const a = parseA1(e.target.range);
  return a.ok ? { sheet: e.sheet, area: a.range } : null;
}

/** Whether a format.md line of the save gives the cells of an area a number format, a `like` or a style. */
export function namesNumber(edits: readonly SheetEdit[]): (sheet: string, range: string) => boolean {
  const numbered = (e: SheetEdit): boolean =>
    e.kind === "look" &&
    e.from.file === "format.md" &&
    (e.target.numberFormat !== undefined || e.target.like !== undefined || e.target.style !== undefined);
  const given = edits.filter(numbered).flatMap((e) => lookArea(e) ?? []);
  return (sheet, range) => {
    const a = parseA1(range);
    if (!a.ok) return false;
    const { top, left, bottom, right } = a.range;
    return given.some(
      ({ sheet: on, area: b }) =>
        on === sheet && top <= b.bottom && b.top <= bottom && left <= b.right && b.left <= right,
    );
  };
}

/**
 * The edits without each number format a new cell takes from above (numberFromAbove) over cells a format.md line of the
 * same save names one for: the line the writer wrote names the look.
 */
export function aboveYields(edits: readonly SheetEdit[]): SheetEdit[] {
  const named = namesNumber(edits);
  return edits.filter((e) => {
    const mine = e.kind === "look" && e.from.file !== "format.md" && e.target.numberFormat !== undefined;
    return !mine || !named(e.sheet, e.target.range);
  });
}
