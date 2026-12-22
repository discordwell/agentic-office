// The lines a save did not write for one reason: past the first two, a sheet's lines refused in the same words but for
// the cells they name are one line of the receipt, which counts them and names their cells, as the sheet's file keeps
// each as it was typed.
import type { RefusalReason } from "@agentic-office/contracts";
import { rangesOf } from "@agentic-office/service/core/sheet-ops";
import { parseA1, type CellAt, type SheetKey } from "@agentic-office/types";

/** A line the save did not write, and the receipt's words of it. */
export interface NotWritten {
  readonly text: string;
  readonly file: string;
  readonly line: number | null;
  /** Why, in words that lines of one reason share. */
  readonly why: string;
  /** The cell it would have written; null where it is no line of one cell. */
  readonly cells: string | null;
}

/** Lines of one reason named each; where there are more, the first stands for all. */
const EACH = 2;

/** A refusal's words, `why`, without the formula they are about, which is each line's own. */
export const likeWhy = (r: RefusalReason, why: string): string =>
  r.code !== "formula_invalid"
    ? why
    : r.argument === undefined
      ? why.replaceAll(r.formula, "…")
      : `${r.problem} ${r.argument.number} ${r.argument.of}`;

/** Why, without the cells and the forms to write, which are each line's own. */
const reasonOf = (why: string): string =>
  why.replace(/`[^`]*`/gu, "`…`").replace(/(?<![A-Za-z])\$?[A-Z]{1,3}\$?\d+/gu, "#");

/** "7 to 24, 34 to 40": the lines' numbers, those in a row as one span. */
export function spans(lines: readonly number[]): string {
  const out: [number, number][] = [];
  for (const n of lines.toSorted((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && n <= last[1] + 1) last[1] = n;
    else out.push([n, n]);
  }
  return out.map(([a, z]) => (a === z ? String(a) : `${a} to ${z}`)).join(", ");
}

const RANGES = 6;

/** Cells as their ranges, "C2:G2 and B3:G13", those past the sixth counted. */
export function rangesSaid(cells: readonly CellAt[]): string {
  const all = rangesOf(cells);
  return all.length > RANGES
    ? `${all.slice(0, RANGES).join(", ")} and ${all.length - RANGES} more`
    : all.join(", ").replace(/, ([^,]*)$/u, " and $1");
}

/** ", cells C2:G2 and B3:G13,": where each of the lines writes one cell, those. */
function cellsSaid(all: readonly NotWritten[]): string {
  const at = all.flatMap((r) => {
    const p = r.cells === null ? null : parseA1(r.cells);
    return p?.ok === true ? [{ sheet: 0 as SheetKey, row: p.range.top, col: p.range.left }] : [];
  });
  return at.length < all.length ? "" : `, cells ${rangesSaid(at)},`;
}

/** The receipt's lines of `refused`, in their order, each reason's further lines counted after its first. */
export function refusedOnce(refused: readonly NotWritten[]): string[] {
  const alike = Map.groupBy(refused, (r) =>
    r.line === null || !r.file.startsWith("sheets/") ? r : `${r.file}\n${reasonOf(r.why)}`,
  );
  return [...alike.values()].flatMap((all) => {
    const [first, ...more] = all;
    if (first === undefined || all.length <= EACH) return all.map((r) => r.text);
    const lines = more.flatMap((r) => r.line ?? []);
    return [first.text, `- ${first.file}${cellsSaid(more)} lines ${spans(lines)} (${lines.length}): not written for the same reason, each in its own cells.`];
  });
}
