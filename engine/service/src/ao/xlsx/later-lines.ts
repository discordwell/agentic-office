// Two lines of a sheet file that write one cell: the later line's value is the cell's, as `B4:B5: 2` and then `B5: 1`
// leave B5 1, and the receipt says which line's value it took. A new line's cell is told apart from the cell laid out
// at its address. Two lines of one key are read before this (diff.ts: only the first is read).
import type { ValueInput } from "@agentic-office/types";
import type { Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import { newKey } from "./new-lines.ts";

type Write = Extract<SheetEdit, { kind: "set" }>;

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

/**
 * Each cell's set edits but the last line's, dropped, with a note for each two lines of the cells the later takes:
 * the values of one cell, or the cells of many.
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
}
