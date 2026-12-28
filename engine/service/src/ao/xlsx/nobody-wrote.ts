// Formulas written by a line that nobody wrote again. The rows and columns a save puts in or takes out move every formula
// that stands, and the check of the file made holds each to that (core/sheet-write/verify.ts) but those the save's edits
// write, which it takes as asked for. So no edit of a formula may come from a line that says what the layout says: such a
// formula would name other cells than before, and nobody would be told. It is not written, and the save says so.
import { keepEdits, type Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import { keyed, laidOut, lineKey } from "./new-lines.ts";
import type { Parsed } from "./parse.ts";

const writesFormula = (e: SheetEdit): boolean =>
  e.kind === "fill" || (e.kind === "set" && typeof e.value === "string" && e.value.startsWith("="));

/**
 * Takes out the edits of formulas that only lines nobody wrote ask for, each line a problem: `parsed` names the same line
 * of the layout as the file does, `read`, and both say what it says there. A line in the numbers that the save's own
 * inserts give its rows is one somebody wrote.
 */
export function nobodyWrote(c: Pick<Ctx, "path" | "base" | "edits" | "problems">, read: readonly Parsed[], parsed: readonly Parsed[]): void {
  const keysOf = (ps: readonly Parsed[]): Map<number, string> =>
    new Map(ps.flatMap((p) => (keyed(p) && laidOut(p, c.base) ? [[p.line, lineKey(p)] as const] : [])));
  const written = keysOf(read);
  const own = new Map([...keysOf(parsed)].filter(([line, key]) => written.get(line) === key));
  const isAnew = (e: SheetEdit): boolean =>
    writesFormula(e) && e.from.gone !== true && e.from.lines.length > 0 && e.from.lines.every((l) => own.has(l));
  const anew = c.edits.filter(isAnew);
  if (anew.length === 0) return;
  keepEdits(c, c.edits.filter((e) => !isAnew(e)));
  for (const key of new Set(anew.flatMap((e) => e.from.lines.flatMap((l) => own.get(l) ?? [])))) {
    const line = c.base.entries.get(key)?.line ?? null;
    const text = line === null ? key : (c.base.text.split("\n")[line - 1] ?? key).trim();
    c.problems.push({
      file: c.path,
      line,
      text,
      why: "nobody wrote this line again, and ao was about to write its formula anew, naming other cells: that is a fault of ao's, and its cells keep the formulas they have",
      anew: true,
      fault: true,
    });
  }
}
