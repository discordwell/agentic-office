// A block's column whose one formula reads another row than its own, a running total =E3+C4 or a change on the month
// before, keeps that formula down its rows when rows go in. The shift alone bends it: each reference moves with the
// cell it names, so the row under the new ones reads past them, =E4+C6 in E6, and a new row takes a bent one where it
// is copied from there. So each cell that held the column's formula before the batch and holds another form after it,
// and each new row's cell in that column, is given the formula again, as the rows the batch left whole hold it.
import type { CellAt, OpId, XfIndex } from "@agentic-office/types";
import { shownFormula, translateFormula } from "../formula/index.ts";
import { regionsOf } from "../regions/index.ts";
import type { CellModel, Region, SheetModel } from "../sml/index.ts";
import { newAt } from "./between.ts";
import type { NewCell } from "./fill.ts";
import type { Done } from "./phases.ts";
import { cellThrough, lineThrough } from "./plan.ts";
import type { HolderBook, HolderChange } from "./types.ts";

/** A cell that gets its column's formula: a new row's, or one of a row the file had, which read past the new rows. */
export interface Again {
  readonly op: OpId;
  readonly at: CellAt;
  readonly stored: string;
  /** Whether it is entered as an array formula in its cell. */
  readonly array: boolean;
  readonly fresh: boolean;
}

/**
 * Whether the changes leave a formula cell's references where they were as seen from it: false where the row of one
 * without a $ is nearer or further than it was, or is deleted.
 */
function whole(c: CellModel, to: CellAt, changes: readonly HolderChange[]): boolean {
  return (c.formula?.refs ?? []).every((r) => {
    if ((r.kind !== "cell" && r.kind !== "range") || (r.sheet !== null && r.sheet !== c.at.sheet)) return true;
    const ends = [
      ...(r.absolute[0] ? [] : [r.range.top]),
      ...(r.absolute[2] ? [] : [r.range.bottom]),
    ];
    return ends.every((n) => {
      const now = lineThrough(n, c.at.sheet, "row", changes);
      return now !== null && now - to.row === n - c.at.row;
    });
  });
}

type Insert = Done & { readonly insert: NonNullable<Done["insert"]> };

/** The new rows of insert `d`, as the batch leaves them. */
function newRows(d: Insert, done: readonly Done[]): number[] {
  const later = done.slice(done.indexOf(d) + 1).map((x) => x.change);
  return Array.from({ length: d.change.delta }, (_, k) => d.change.at + k).flatMap(
    (n) => lineThrough(n, d.change.sheet, "row", later) ?? [],
  );
}

/** One region's columns: the cells to give their column's formula again. */
function ofRegion(
  r: Region,
  was: SheetModel,
  now: SheetModel,
  inserts: readonly Insert[],
  done: readonly Done[],
): Again[] {
  const changes = done.map((d) => d.change);
  return r.columns.flatMap((p): Again[] => {
    if (p.role !== "formula" || p.group === null || p.group.axis !== "down") return [];
    const form = p.group.relative;
    let source: CellModel | undefined;
    const bent: CellAt[] = [];
    for (let row = r.data.first; row <= r.data.last; row++) {
      const c = was.cells.get(row, p.col);
      const at = c?.role === "own" && c.formula?.relative === form ? cellThrough(c.at, changes) : null;
      if (c === undefined || at === null) continue;
      if (!whole(c, at, changes)) bent.push(at);
      else source ??= now.cells.get(at.row, at.col);
    }
    const col = lineThrough(p.col, was.key, "col", changes);
    const from = source?.formula?.stored;
    if (bent.length === 0 || source === undefined || from === undefined || col === null) return [];
    const { row, col: left } = source.at;
    const again = (op: OpId, at: CellAt, fresh: boolean): Again[] => {
      const stored = translateFormula(from, { row, col: left }, at)?.text;
      return stored === undefined ? [] : [{ op, at, stored, array: source?.formula?.spill != null, fresh }];
    };
    const rows = inserts.map((d) => ({ op: d.change.op, rows: newRows(d, done) }));
    return [
      ...rows.flatMap((x) => x.rows.flatMap((n) => again(x.op, { sheet: was.key, row: n, col }, true))),
      ...bent.flatMap((at) => {
        // The insert right above it, else the first: the one whose line of the receipt names it.
        const near = rows.filter((x) => (x.rows.at(-1) ?? Infinity) < at.row).toSorted((a, b) => (b.rows.at(-1) ?? 0) - (a.rows.at(-1) ?? 0))[0];
        const op = (near ?? rows[0])?.op;
        return op === undefined ? [] : again(op, at, false);
      }),
    ];
  });
}

/** The cells of blocks a batch puts rows in that get their column's formula again. */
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

/** Those cells among the batch's new ones: a new row's where it was filled, and a row's under it in the look it has. */
export function giveAgain(book: HolderBook, again: readonly Again[], out: Map<string, NewCell>): void {
  for (const a of again) {
    const held = out.get(newAt(a.at));
    if (a.fresh && held?.how !== "filled") continue;
    const sheet = book.model.sheets.find((s) => s.key === a.at.sheet);
    const xf = held?.xf ?? sheet?.cells.get(a.at.row, a.at.col)?.xf ?? (0 as XfIndex);
    const change = { at: a.at, xf, content: { kind: "formula", stored: a.stored, array: a.array } as const };
    const input = { kind: "formula", text: `=${shownFormula(a.stored)}` } as const;
    out.set(newAt(a.at), { op: a.op, at: a.at, xf, input, change, how: "filled" });
  }
}
