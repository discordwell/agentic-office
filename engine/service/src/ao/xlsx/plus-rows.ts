// The `+ |` lines of a sheet's file: a run of them inserts its rows together below the row line above it, each cell with
// what its line types. One line on its own is written whole or waits whole; of a run, a cell no save writes waits alone
// and its row goes in without it, as the run's formulas count the run's rows.
import { columnLetters, type ValueInput } from "@agentic-office/types";
import { blockOf, type Block } from "./blocks.ts";
import { problem, type Ctx } from "./diff-ctx.ts";
import type { PlusRun, SheetEdit, TypedCell } from "./edits.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, rowKey, type SheetLayout } from "./sheet.ts";
import { besideIt, gapIn } from "./side-lists.ts";
import { typed } from "./text.ts";

export type NewRow = Extract<Parsed, { kind: "new_row" }>;
type NewCell = Extract<SheetEdit, { kind: "set" }>;

/**
 * Whether a note line under `count` `+ |` lines below row `after` is a new row's. One that names the row above is that
 * row's, whose notes the lines may have pushed down, and one that names any other row the folder shows is that row's,
 * as at the end of a file that ends in new rows; but a number the new rows take is the new row's.
 */
export function newRowsNote(row: number, after: number | null, count: number, base: SheetLayout): boolean {
  if (row === after) return false;
  const own = after !== null && row > after && row <= after + count;
  return own || (blockOf(base.blocks, row) === undefined && !base.loose.has(row));
}

/** The rows of `run`, the lines of a run of `+ |` lines, `all`, that fit their block, below row `after`; false when it inserts none. */
export function onNewRows(c: Ctx, run: readonly NewRow[], after: number | null, all: readonly NewRow[]): boolean {
  const first = run[0];
  if (first === undefined) return false;
  if (after === null) {
    const why = "a `+ |` line inserts a row below the row line above it, and this one has none above it";
    const also = run.slice(1).map((p) => p.line);
    c.problems.push({ file: c.path, line: first.line, text: "+ |", why, ...(also.length === 0 ? {} : { also }) });
    return false;
  }
  const block = blockOf(c.base.blocks, after);
  const left = block?.left ?? 1;
  if (block !== undefined && leavesGap(c, run, after, block)) return false;
  const lines = run.map((p) => `+ | ${p.cells.join(" | ")}`).join("\n");
  const plus: PlusRun = {
    count: all.length,
    text: lines,
    ...(all.length === run.length ? {} : { rows: run.map((p) => all.indexOf(p)) }),
  };
  const rows: Record<string, TypedCell>[] = [];
  const over: NewCell[] = [];
  for (const [n, p] of run.entries()) {
    const row: Record<string, TypedCell> = {};
    for (const [k, text] of p.cells.entries()) {
      if (text === "" || text.startsWith("→")) continue;
      const [at, t] = [cellKey(after + n + 1, left + k), typed(text)];
      if (t.kind === "problem") {
        // A line on its own waits whole; of a run, the cell alone does, as the run's formulas count its rows.
        if (run.length === 1) {
          problem(c, p, text, t.why);
          return false;
        }
        c.problems.push({ file: c.path, line: p.line, text: `${at}: ${text}`, why: t.why, cell: { at, after } });
        continue;
      }
      // A cell in a column whose formula the new row takes is written over it once the row is in, as a cell line
      // under an insert line is: the insert itself takes no value there.
      if (!filledColumn(c, left + k, after)) row[columnLetters(left + k)] = { value: t.value, text };
      else over.push(overFill(c, p, { at, after, value: t.value, text }, plus));
    }
    rows.push(row);
  }
  c.edits.push({
    kind: "insert",
    sheet: c.sheet,
    axis: "rows",
    after,
    count: run.length,
    values: rows.map((row) => Object.fromEntries(Object.entries(row).map(([col, x]) => [col, x.value]))),
    header: null,
    formula: null,
    numberFormat: null,
    typed: rows,
    plus,
    from: { file: c.path, lines: run.map((p) => p.line), before: "", after: lines },
  });
  for (const x of over) c.edits.push(x);
  return true;
}

/**
 * Whether the run's rows would stand under rows that hold only the list beside their own, a gap in theirs: each is
 * refused with the row's line that takes its cells, or, past those rows, to go in once they are filled.
 */
function leavesGap(c: Ctx, run: readonly NewRow[], after: number, b: Block): boolean {
  const cols = run.flatMap((p) => p.cells.flatMap((t, k) => (t === "" ? [] : [b.left + k])));
  const own = cols.length === 0 ? undefined : gapIn(b.lists, after, cols);
  if (own === undefined) return false;
  const [from, to] = [columnLetters(own.left), columnLetters(own.right)];
  const rows = own.last + 1 === after ? `row ${after} holds` : `rows ${own.last + 1} to ${after} hold`;
  const why = `${rows} only the list in ${besideIt(b.lists, own)}, and the table in ${from} to ${to} ends on row ${own.last}, so the new row would leave a gap in it`;
  for (const [n, p] of run.entries()) {
    const row = own.last + 1 + n;
    const held = c.base.entries.get(rowKey(row));
    const cells = held?.kind === "row" ? held.cells : [];
    const line = Array.from({ length: Math.max(cells.length, p.cells.length) }, (_, k) => p.cells[k] || cells[k] || "");
    const how =
      row <= after
        ? `write its cells on row ${row}'s line, \`${row} | ${line.join(" | ")}\``
        : `fill row ${after}'s line first, and put this row under it by the next save`;
    problem(c, p, `+ | ${p.cells.join(" | ")}`, `${why}: ${how}`);
  }
  return true;
}

/** Whether a column formula of the block runs over the rows around line `after`, so a row inserted there takes it. */
const filledColumn = (c: Ctx, col: number, after: number): boolean =>
  [...c.base.entries.values()].some(
    (e) =>
      e.kind === "range" &&
      e.column &&
      e.area.left <= col &&
      col <= e.area.right &&
      e.area.top <= after + 1 &&
      after <= e.area.bottom,
  );

/** A new row's cell set to what its `+ |` line types, once the insert after `after` is in; `plus`: the line's run. */
const overFill = (
  c: Ctx,
  p: Parsed,
  { at, after, value, text }: TypedCell & { readonly at: string; readonly after: number },
  plus: NewCell["plus"],
): NewCell => ({
  kind: "set",
  sheet: c.sheet,
  at,
  value,
  expect: null,
  departure: !(typeof value === "string" && value.startsWith("=")),
  from: { file: c.path, lines: [p.line], before: "", after: text },
  under: { axis: "rows", after },
  ...(plus === undefined ? {} : { plus }),
});
