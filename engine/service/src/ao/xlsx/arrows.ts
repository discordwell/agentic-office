// The folder's `→` on a cell's line: at its start, a cell a range line's formula fills; after a formula, the value it
// shows. Words a line ends with ` →` and nothing after it are a formula's line whose formula was replaced by them: the
// mark is the folder's, not the cell's.
import { parseA1 } from "@agentic-office/types";
import { coverOf, movedTo, problem, type Ctx } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";

/** The range line whose column an empty cell right under its last row goes on with, or one under such rows, each with its `→`. */
function endedAbove(c: Ctx, at: string): Ctx["ranges"][number] | undefined {
  const p = parseA1(at);
  if (!p.ok) return undefined;
  const { top, left } = p.range;
  const last = c.ranges
    .filter((r) => r.area.bottom < top && left >= r.area.left && left <= r.area.right)
    .toSorted((a, b) => b.area.bottom - a.area.bottom)[0];
  if (last === undefined || last.area.bottom === top - 1) return last;
  const above = c.rows.get(top - 1)?.[left - (c.under.get(top - 1)?.left ?? left)];
  return above?.trimStart().startsWith("→") === true ? last : undefined;
}

/**
 * `→` marks a cell a range line fills, and a row typed under the line's last row takes its formula. A changed or new
 * range line writes it; under an unchanged one, the cell takes that line's formula alone.
 */
export function arrowed(c: Ctx, p: Parsed, at: string, before: string, after: string): void {
  const within = coverOf(c, at);
  const cover = within ?? (before.trim() === "" ? endedAbove(c, at) : undefined);
  if (cover === undefined) {
    problem(
      c,
      p,
      `${at}: ${after}`,
      `→ marks a cell that a range line's formula fills, and no range line covers ${at}: write a value or a formula there, or a range line over it`,
    );
    return;
  }
  if (within?.changed === true) return;
  c.edits.push({
    kind: "fill",
    sheet: c.sheet,
    range: at,
    formula: movedTo(cover.formula, cover.area, at),
    expect: null,
    from: { file: c.path, lines: [p.line], before, after },
  });
}

/**
 * The words a line gives a cell, without a ` →` they end with and nothing after it, the receipt saying so, and a formula
 * without a `→ ` before it; any other text as it is. Text kept as text with ' keeps its arrow.
 */
export function markLeftOff(c: Ctx, p: Parsed, at: string, given: string): string {
  const t = given.trim();
  // A formula after the mark, where no range line's formula stands, is the cell's own.
  const own = /^→\s*(=[^]*)$/u.exec(t)?.[1];
  if (own !== undefined && coverOf(c, at) === undefined && endedAbove(c, at) === undefined) return own;
  const words = /^(.*\S)\s+→$/u.exec(t)?.[1];
  if (words === undefined || t.startsWith("=") || t.startsWith("'") || t.startsWith("→")) return given;
  c.notes.push(
    `${c.path} line ${p.line}: ${at} is written as "${words}", without the " →" at the line's end, the folder's mark before a formula's value: to keep the mark as text, write the text with a leading '`,
  );
  return words;
}
