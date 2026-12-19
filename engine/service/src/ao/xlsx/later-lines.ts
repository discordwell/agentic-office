// Two lines of a sheet file that write one cell: the later line's value is the cell's, as `B4:B5: 2` and then `B5: 1`
// leave B5 1, and the receipt says which line's value it took. A new line's cell is told apart from the cell laid out
// at its address. Two lines of one key are read before this (diff.ts: only the first is read). A range line's formula
// and a cell line's value for one cell go the same way: `C2:C6: =B2*3` and then `C4: =B4*5` fill C2:C3 and C5:C6.
import { parseA1, type Area, type ValueInput } from "@agentic-office/types";
import { movedTo, type Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import { newKey } from "./new-lines.ts";
import { cellKey } from "./sheet.ts";

type Write = Extract<SheetEdit, { kind: "set" }>;
type Fill = Extract<SheetEdit, { kind: "fill" }>;

const keyOf = (e: Write): string => (e.under === undefined ? e.at : newKey(e.under, e.at));

/** A cell as the receipt names it: a new line's with its line's kind. */
const nameOf = (e: Write): string =>
  e.under === undefined ? e.at : `${e.at} (new ${e.under.axis === "cols" ? "column" : "row"})`;

/** A value as a line gives it. */
function shown(v: ValueInput): string {
  if (v === null) return "empty";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "object") return "text" in v ? v.text : v.date;
  return String(v);
}

/** Cells named one by one in a note; past this many the rest are counted. */
const NAMED = 8;

/** The cells of a one-row or one-column area, in order; none for a block, which a fill edit never is. */
function cellsOf(a: Area): string[] {
  if (a.top !== a.bottom && a.left !== a.right) return [];
  const out: string[] = [];
  for (let row = a.top; row <= a.bottom; row++)
    for (let col = a.left; col <= a.right; col++) out.push(cellKey(row, col));
  return out;
}

/** A fill's cells but `taken`, in runs, each with the formula moved to its first cell. */
function around(f: Fill, area: Area, taken: ReadonlySet<string>): Fill[] {
  const runs: string[][] = [];
  let open = false;
  for (const at of cellsOf(area)) {
    if (taken.has(at)) open = false;
    else if (open) runs.at(-1)?.push(at);
    else {
      runs.push([at]);
      open = true;
    }
  }
  return runs.map((run) => {
    const range = run.length === 1 ? (run[0] ?? "") : `${run[0] ?? ""}:${run.at(-1) ?? ""}`;
    return { ...f, range, formula: movedTo(f.formula, area, run[0] ?? "") };
  });
}

/**
 * A fill over cells a later line's set writes leaves them to it, its other cells in runs; a set of an earlier line on
 * a cell a fill covers is dropped. The receipt says which line each cell took.
 */
function fillsAround(c: Ctx): void {
  const lineOf = (e: SheetEdit): number => e.from.lines[0] ?? 0;
  const sets = c.edits.filter((e): e is Write => e.kind === "set" && e.under === undefined);
  const gone = new Set<SheetEdit>();
  const parts = new Map<SheetEdit, Fill[]>();
  for (const f of c.edits) {
    const p = f.kind === "fill" ? parseA1(f.range) : null;
    if (f.kind !== "fill" || p?.ok !== true) continue;
    const cells = new Set(cellsOf(p.range));
    const met = sets.filter((e) => cells.has(e.at));
    const later = met.filter((e) => lineOf(e) > lineOf(f));
    for (const e of met.filter((x) => lineOf(x) < lineOf(f))) {
      gone.add(e);
      const was = `written over line ${lineOf(e)}'s ${shown(e.value)}`;
      c.notes.push(`${c.path}: ${e.at} takes line ${lineOf(f)}'s ${movedTo(f.formula, p.range, e.at)}, ${was}`);
    }
    if (later.length === 0) continue;
    parts.set(f, around(f, p.range, new Set(later.map((e) => e.at))));
    for (const e of later) {
      const was = `written over line ${lineOf(f)}'s ${movedTo(f.formula, p.range, e.at)}`;
      c.notes.push(`${c.path}: ${e.at} takes line ${lineOf(e)}'s ${shown(e.value)}, ${was}`);
    }
  }
  const kept = c.edits.flatMap((e) => (gone.has(e) ? [] : (parts.get(e) ?? [e])));
  c.edits.splice(0, c.edits.length, ...kept);
}

/**
 * Each cell's set edits but the last line's, dropped, with a note for each two lines of the cells the later takes:
 * the values of one cell, or the cells of many. Then fills and sets of one cell, the later line's taken.
 */
export function laterLines(c: Ctx): void {
  const sets = c.edits.flatMap((e, k) => (e.kind === "set" ? [[k, e] as const] : []));
  const last = new Map(sets.map(([k, e]) => [keyOf(e), e] as const));
  const gone = new Set<number>();
  const pairs = new Map<string, [Write, Write][]>();
  for (const [k, e] of sets) {
    const later = last.get(keyOf(e));
    if (later === undefined || later === e) continue;
    gone.add(k);
    const pair = `${e.from.lines[0] ?? 0} ${later.from.lines[0] ?? 0}`;
    pairs.set(pair, [...(pairs.get(pair) ?? []), [e, later]]);
  }
  for (const [pair, cells] of pairs) {
    const [mine, theirs] = pair.split(" ");
    const [one] = cells;
    if (cells.length === 1 && one !== undefined) {
      const [now, was] = [shown(one[1].value), shown(one[0].value)];
      const over = `written over line ${mine}'s ${was}`;
      c.notes.push(`${c.path}: ${nameOf(one[0])} takes line ${theirs}'s ${now}, ${over}`);
      continue;
    }
    const named = cells.slice(0, NAMED).map(([e]) => nameOf(e));
    const more = cells.length > NAMED ? ` and ${cells.length - NAMED} more` : "";
    const over = `written over line ${mine}'s`;
    c.notes.push(`${c.path}: ${named.join(", ")}${more} take line ${theirs}'s values, ${over}`);
  }
  const kept = c.edits.filter((_, k) => !gone.has(k));
  c.edits.splice(0, c.edits.length, ...kept);
  fillsAround(c);
}
