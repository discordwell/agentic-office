// The formula cells a save did not write whose value it changed, each once, from its value before the save to its
// value after it. Each call of a save works its formulas out again, so a cell a later call changes again would read
// as two steps, "41,250 → 0" and then "0 → 2,556,172". A cell whose stored result is the same is none of them: a new
// number format shows one value another way.
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { labelSaid, lookedAtFirst, type Moved } from "./looked-at.ts";
import { ARROW, cellText } from "./text.ts";

/** Cells named with their values; past this many the rest are counted. */
const TOP = 4;

type Ins = Extract<SheetEdit, { kind: "insert" }>;
type Del = Extract<SheetEdit, { kind: "delete" }>;
/** An edit as `mapped` reads it: an insert's or a delete's lines, or another kind, which moves none. */
export type Moving =
  | Pick<Ins, "kind" | "axis" | "after" | "count">
  | Pick<Del, "kind" | "axis" | "first" | "last">
  | { readonly kind: Exclude<SheetEdit["kind"], "insert" | "delete"> };

/**
 * Where a row or column of the save's base is after its inserts and deletes, all planned at that base; null: gone.
 * `edits` are one sheet's.
 */
export function mapped(n: number, axis: "rows" | "cols", edits: readonly Moving[]): number | null {
  let to = n;
  for (const e of edits) {
    if ((e.kind !== "insert" && e.kind !== "delete") || e.axis !== axis) continue;
    if (e.kind === "insert" && e.after < n) to += e.count;
    if (e.kind === "delete" && n >= e.first && n <= e.last) return null;
    if (e.kind === "delete" && e.last < n) to -= e.last - e.first + 1;
  }
  return to;
}

/** The line of the save's base that is line `now` after its inserts and deletes; null for a new one. */
export function origin(now: number, axis: "rows" | "cols", moves: readonly Moving[]): number | null {
  let [added, taken] = [0, 0];
  for (const m of moves) {
    if (m.kind === "insert") added += m.count;
    if (m.kind === "delete") taken += m.last - m.first + 1;
  }
  for (let n = Math.max(1, now - added); n <= now + taken; n++)
    if (mapped(n, axis, moves) === now) return n;
  return null;
}

/**
 * Where the save leaves line `after` of an insert, which its new lines go under: a line the save deletes is where the
 * last line it keeps above it is, so the new lines take the deleted line's place.
 */
export function anchored(after: number, axis: "rows" | "cols", edits: readonly Moving[]): number {
  let to = after;
  for (const e of edits) {
    if ((e.kind !== "insert" && e.kind !== "delete") || e.axis !== axis) continue;
    if (e.kind === "insert" && e.after < after) to += e.count;
    if (e.kind === "delete" && e.first <= after) to -= Math.min(e.last, after) - e.first + 1;
  }
  return to;
}

/**
 * The line of the save's base an insert goes before. Under a line the save deletes that is not the last of its
 * delete, the insert goes past the rest of that delete: its new lines land where they would, in the deleted lines'
 * place, and no line both deletes and moves.
 */
export function insertBefore(
  e: Pick<Ins, "axis" | "after">,
  edits: readonly Moving[],
): number {
  for (const d of edits)
    if (d.kind === "delete" && d.axis === e.axis && d.first <= e.after && e.after < d.last)
      return d.last + 1;
  return e.after + 1;
}

/** Where the save leaves a row or column an edit names: a new line's by its place among the lines its insert adds. */
export function placed(
  n: number,
  axis: "rows" | "cols",
  e: SheetEdit,
  edits: readonly Moving[],
): number | null {
  const u = e.kind === "set" || e.kind === "note" ? e.under : undefined;
  const after = u?.axis === axis ? u.after : axis === "rows" ? u?.row : undefined;
  return after === undefined ? mapped(n, axis, edits) : anchored(after, axis, edits) + n - after;
}

/** The cells of one sheet the save wrote, as base addresses "row:col"; a new line's cell is none of them. */
function written(edits: readonly SheetEdit[]): Set<string> {
  const out = new Set<string>();
  for (const e of edits) {
    const at = e.kind === "set" && e.under === undefined ? e.at : e.kind === "fill" ? e.range : null;
    const p = at === null ? null : parseA1(at);
    if (p?.ok !== true) continue;
    for (let row = p.range.top; row <= p.range.bottom; row++)
      for (let col = p.range.left; col <= p.range.right; col++) out.add(`${row}:${col}`);
  }
  return out;
}

const shown = (c: CellModel, model: WorkbookModel): string =>
  cellText(c, model).split(ARROW).slice(1).join(ARROW);

/** Whether a formula cell's stored result is the one it had: what a new number format alone leaves as it was. */
const sameResult = (a: CellModel, b: CellModel): boolean =>
  a.cached !== null && JSON.stringify(a.cached) === JSON.stringify(b.cached);

/** How far a value moved, for naming the largest changes first. */
function rank(a: CellModel, b: CellModel): number {
  const [x, y] = [a.cached, b.cached];
  if (x?.kind !== "number" || y?.kind !== "number") return 1;
  return Math.abs(y.n - x.n) / Math.max(Math.abs(x.n), 1e-9);
}

/** A figure the save moved, as the saved file holds it, with its value before and after. */
interface Change extends Moved {
  readonly was: string;
  readonly is: string;
  /** Whether the cell held a value before: a file that a script wrote holds none of its formulas'. */
  readonly held: boolean;
}

function sheetChanges(
  before: WorkbookModel,
  after: WorkbookModel,
  s: SheetModel,
  edits: readonly SheetEdit[],
): Change[] {
  const now = after.sheets.find((x) => x.key === s.key);
  if (now === undefined || s.kind !== "worksheet") return [];
  const mine = edits.filter((e) => "sheet" in e && e.sheet === s.name);
  const own = written(mine);
  const lines = mine.filter((e) => e.kind === "insert" || e.kind === "delete");
  const out: Change[] = [];
  for (const row of s.cells.rowNumbers())
    for (const c of s.cells.row(row)) {
      if (c.formula === null || own.has(`${row}:${c.at.col}`)) continue;
      const [r, k] = [mapped(row, "rows", lines), mapped(c.at.col, "cols", lines)];
      const d = r === null || k === null ? undefined : now.cells.get(r, k);
      if (d === undefined || d.formula === null || d.cached === null || sameResult(c, d)) continue;
      const [was, is] = [shown(c, before), shown(d, after)];
      if (was !== is) out.push({ sheet: now, cell: d, own: own.size > 0, by: rank(c, d), was, is, held: c.cached !== null });
    }
  return out;
}

/**
 * "754 changed value: Owed!B7 910 → 710 ("Total"), …, and 750 more": the save's changes to formula values, those a reader
 * looks at first (looked-at.ts), each before and after, and "3 had none: …" of those that held no value; null for none.
 */
export function valuesChanged(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
): string | null {
  const all = before.sheets.flatMap((s) => sheetChanges(before, after, s, edits));
  const saidOf = (which: readonly Change[], what: string): string[] => {
    if (which.length === 0) return [];
    const said = lookedAtFirst(after, which, TOP).map((m) => {
      const { row, col } = m.cell.at;
      const at = formatA1({ top: row, left: col, bottom: row, right: col }, m.sheet.name);
      return `${at} ${m.was || '""'} → ${m.is || '""'}${labelSaid(after, m)}`;
    });
    return [`${which.length} ${what}: ${said.join(", ")}${which.length > TOP ? `, and ${which.length - TOP} more` : ""}`];
  };
  const lines = [...saidOf(all.filter((c) => c.held), "changed value"), ...saidOf(all.filter((c) => !c.held), "had none")];
  return lines.length === 0 ? null : lines.join("; ");
}
