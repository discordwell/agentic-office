// A look line new in format.md, in a save whose sheet file inserts rows or columns, that names a line the inserts add
// by its new number or letter, as the guide says to write an inserted line: its range is read as the save leaves the
// sheet, and it goes once the inserts are made, so the look lands on the new lines and not on the lines they move.
import { parseA1 } from "@agentic-office/types";
import { mapped } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;

/** The numbers, first and last, of the lines each insert of `axis` adds, as the save's moves leave the sheet. */
function added(moves: readonly SheetEdit[], axis: "rows" | "cols"): [number, number][] {
  return moves.flatMap((m): [number, number][] => {
    if (m.kind !== "insert" || m.axis !== axis) return [];
    const at = mapped(m.after, axis, moves);
    return at === null ? [] : [[at + 1, at + m.count]];
  });
}

/** Whether a new look line's range takes in a line the save's inserts on its sheet add. */
function namesAdded(e: Look, edits: readonly SheetEdit[]): boolean {
  const p = parseA1(e.target.range);
  const line = e.from.file === "format.md" && e.from.before === "" && e.from.after !== "";
  if (!p.ok || !line || e.target.width !== undefined) return false;
  const moves = edits.filter(
    (m) => (m.kind === "insert" || m.kind === "delete") && m.sheet === e.sheet,
  );
  const r = p.range;
  const meets = (spans: [number, number][], a: number, z: number): boolean =>
    spans.some(([first, last]) => a <= last && z >= first);
  return (
    meets(added(moves, "rows"), r.top, r.bottom) || meets(added(moves, "cols"), r.left, r.right)
  );
}

/** The save's edits, each new look line that names an inserted line marked to go after the inserts. */
export const lateLooks = (edits: readonly SheetEdit[]): SheetEdit[] =>
  edits.map((e) => (e.kind === "look" && namesAdded(e, edits) ? { ...e, late: true } : e));
