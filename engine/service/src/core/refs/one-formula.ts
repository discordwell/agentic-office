// A column whose formula reads the row above, as a running total =E3+C4 does, an opening balance =D3 beside the closing
// one or the growth since the day before =B4-B3, takes rows put into its block as Excel does: each reference moves with the cell it names, and a row that
// nobody edited keeps its formula. So the row under the new ones reads past them, =E4+C6 in E6, and what they hold is
// in no balance below; the receipt names it, with the formula that goes on from the row above it. A new row's cell in
// such a column takes that formula, as it stands beside it.
import type { CellAt, OpId } from "@agentic-office/types";
import { printWith, refText, shownFormula, tokenizeFormula, translateFormula } from "../formula/index.ts";
import { regionsOf } from "../regions/index.ts";
import { formsDown, holdsFormula, type CellModel, type Region, type SheetModel } from "../sml/index.ts";
import { newAt } from "./between.ts";
import type { NewCell } from "./fill.ts";
import type { Done } from "./phases.ts";
import { cellThrough, lineThrough } from "./plan.ts";
import type { HolderBook } from "./types.ts";

/** The formula that goes on from the row above: a new row's cell, or one the file had, which keeps its own and reads past them. */
export interface Again {
  readonly op: OpId;
  readonly at: CellAt;
  readonly stored: string;
  /** Whether it is entered as an array formula in its cell. */
  readonly array: boolean;
  readonly fresh: boolean;
}

/** The columns a formula reads `up` rows above its own, of its own sheet, by a row that moves with it. */
const readsAt = (c: CellModel, up: 1): number[] =>
  (c.formula?.refs ?? []).flatMap((r) =>
    (r.kind === "cell" || r.kind === "range") &&
    (r.sheet === null || r.sheet === c.at.sheet) &&
    !r.absolute[0] && !r.absolute[2] &&
    r.range.top === c.at.row - up && r.range.bottom === c.at.row - up
      ? Array.from({ length: r.range.right - r.range.left + 1 }, (_, k) => r.range.left + k)
      : [],
  );

/** A column of one formula down the rows, by a cell that holds it. */
type Column = ReadonlyMap<number, CellModel>;

/** The columns that the formula down column `col` reads the row above in. */
function readsAbove(col: number, columns: Column): ReadonlySet<number> {
  const own = columns.get(col);
  return new Set(own === undefined ? [] : readsAt(own, 1));
}

/**
 * The formula `now` holds, which the batch moved from the one in `was`, with each reference to the row above `was` in
 * a column of `from` at the row above `now`; null where that is the formula it holds.
 */
function goingOn(was: CellModel, now: CellModel, from: ReadonlySet<number>, column: (col: number) => number | null): string | null {
  const [before, after] = [was.formula, now.formula].map((f) => (f == null ? null : tokenizeFormula(f.stored)));
  if (before?.ok !== true || after?.ok !== true) return null;
  const here = new Set((was.formula?.refs ?? []).flatMap((r) => (r.kind === "cell" && (r.sheet === null || r.sheet === was.at.sheet) ? [r.span[0]] : [])));
  const text = printWith(after.tokens, (t, at) => {
    const held = before.tokens.list[at];
    if (held?.kind !== "ref" || held.target.kind !== "cell" || !here.has(held.start)) return null;
    const { col, row } = held.target.a;
    const to = column(col.n);
    if (row.abs || row.n !== was.at.row - 1 || !from.has(col.n) || to === null) return null;
    return refText(t.prefix, { kind: "cell", a: { col: { ...col, n: to }, row: { ...row, n: now.at.row - 1 } } });
  });
  return text === now.formula?.stored ? null : text;
}

type Insert = Done & { readonly insert: NonNullable<Done["insert"]> };

/** The new rows of insert `d`, as the batch leaves them. */
function newRows(d: Insert, done: readonly Done[]): number[] {
  const later = done.slice(done.indexOf(d) + 1).map((x) => x.change);
  return Array.from({ length: d.change.delta }, (_, k) => d.change.at + k).flatMap(
    (n) => lineThrough(n, d.change.sheet, "row", later) ?? [],
  );
}

/**
 * The first row of a list whose column goes on from the row above holds another formula, its opening one, =B2 over
 * =C2+B3. Under rows put in before it, it opens the list no more, and is named as one that reads past them.
 */
function opened(r: Region, was: SheetModel, now: SheetModel, col: number, next: { readonly at: CellAt; readonly stored: string } | undefined, rows: readonly { readonly op: OpId; readonly rows: readonly number[] }[], changes: readonly Done["change"][]): Again[] {
  const first = was.cells.get(r.data.first, col);
  const at = first?.formula == null || first.role !== "own" ? null : cellThrough(first.at, changes);
  const over = at === null ? undefined : rows.find((x) => x.rows.at(-1) === at.row - 1);
  const held = at === null ? null : (now.cells.get(at.row, at.col)?.formula ?? null);
  if (at === null || over === undefined || held === null || next === undefined || next.at.row <= at.row) return [];
  const stored = translateFormula(next.stored, next.at, at);
  return stored === null || stored.offGrid > 0 || stored.text === held.stored ? [] : [{ op: over.op, at, stored: stored.text, array: false, fresh: false }];
}

const isOwn = (c: CellModel, relative: string | undefined): boolean => c.role === "own" && c.formula?.relative === relative;

/** One region's columns: the new rows' cells that go on from the row above, and those that read past them. */
function ofRegion(
  r: Region,
  was: SheetModel,
  now: SheetModel,
  inserts: readonly Insert[],
  done: readonly Done[],
): Again[] {
  const changes = done.map((d) => d.change);
  const column = (col: number): number | null => lineThrough(col, was.key, "col", changes);
  const held = r.columns.flatMap((p): (readonly [number, readonly number[]])[] => {
    if (!holdsFormula(was.cells, p.col, r.data.first, r.data.last) || p.role !== "formula" || p.group === null || p.group.axis !== "down") return [];
    const rows: number[] = [];
    formsDown(was.cells, p.col, r.data.first, r.data.last, (f) => {
      if (f.form === null ? isOwn(f.cell(), p.group?.relative) : f.relative === p.group?.relative) rows.push(f.row);
    });
    return rows.length === 0 ? [] : [[p.col, rows]];
  });
  const heldAt = (row: number, col: number): CellModel => was.cells.get(row, col) as CellModel;
  const columns: Column = new Map(held.flatMap(([col, [first]]) => (first === undefined ? [] : [[col, heldAt(first, col)]])));
  const rows = inserts.map((d) => ({ op: d.change.op, rows: newRows(d, done) }));
  return held.flatMap(([col, own]): Again[] => {
    const from = readsAbove(col, columns);
    const to = column(col);
    if (from.size === 0 || to === null) return [];
    // Each cell as the batch leaves it, with the formula it then has.
    const left = own.flatMap((row) => {
      const c = heldAt(row, col);
      const at = cellThrough(c.at, changes);
      const moved = at === null ? undefined : now.cells.get(at.row, at.col);
      if (moved?.formula == null) return [];
      const on = goingOn(c, moved, from, column);
      return [{ at: moved.at, stored: on ?? moved.formula.stored, array: moved.formula.spill !== null, on: on !== null }];
    });
    return [
      ...opened(r, was, now, col, left[0], rows, changes),
      ...rows.flatMap((x) =>
        x.rows.flatMap((row): Again[] => {
          // A row before the first that holds it has none to go on from (fill.ts).
          const beside = left.findLast((c) => c.at.row < row);
          const at = { sheet: was.key, row, col: to };
          const stored = beside === undefined ? undefined : translateFormula(beside.stored, beside.at, at)?.text;
          return stored === undefined ? [] : [{ op: x.op, at, stored, array: beside?.array === true, fresh: true }];
        }),
      ),
      ...left.flatMap(({ at, stored, array, on }): Again[] => {
        // The insert right above it, else the first: the one whose line of the receipt names it.
        const near = rows.filter((x) => (x.rows.at(-1) ?? Infinity) < at.row).toSorted((a, b) => (b.rows.at(-1) ?? 0) - (a.rows.at(-1) ?? 0))[0];
        const op = (near ?? rows[0])?.op;
        return !on || op === undefined ? [] : [{ op, at, stored, array, fresh: false }];
      }),
    ];
  });
}

/** The new cells that go on from the row above in the blocks a batch puts rows in, and those that read past them. */
export function oneFormula(base: HolderBook, book: HolderBook, done: readonly Done[]): Again[] {
  const inserts = done.filter(
    (d): d is Insert => d.insert !== null && d.change.axis === "row" && d.landing !== null,
  );
  return [...new Set(inserts.map((d) => d.change.sheet))].flatMap((key) => {
    const [was, now] = [base, book].map((b) => b.model.sheets.find((s) => s.key === key));
    if (was === undefined || now === undefined) return [];
    return regionsOf(was, base.model).flatMap((r) => {
      const into = inserts.filter((d) => d.change.sheet === key && d.change.at >= r.data.first && d.change.at <= r.data.last);
      return into.length === 0 ? [] : ofRegion(r, was, now, into, done);
    });
  });
}

/** The new rows' cells of them that were filled, with the formula that goes on. */
export function giveAgain(again: readonly Again[], out: Map<string, NewCell>): void {
  for (const a of again) {
    const held = out.get(newAt(a.at));
    if (!a.fresh || held?.how !== "filled") continue;
    const change = { at: a.at, xf: held.xf, content: { kind: "formula", stored: a.stored, array: a.array } as const };
    const input = { kind: "formula", text: `=${shownFormula(a.stored)}` } as const;
    out.set(newAt(a.at), { op: a.op, at: a.at, xf: held.xf, input, change, how: "filled" });
  }
}
