// A sheet file written back whole: every block the folder laid out a row a line is now cell lines (no `##` heading
// and no row line left), so the file is the sheet. A cell no line names is emptied, and a word a line gives goes in
// where a number was, one receipt line saying so.
import { parseA1 } from "@agentic-office/types";
import type { Ctx } from "./diff-ctx.ts";

/** The rows the file's cell lines name a cell of. */
export const namedRows = (c: Ctx): Set<number> =>
  new Set(
    [...c.named.keys()].flatMap((k) => {
      const p = parseA1(k);
      return p.ok ? [p.range.top] : [];
    }),
  );

/**
 * The file holds none of the folder's `## … a row a line` headings, row lines or `+ |` lines, and its cell lines name
 * a row of each block: each block was written back as cell lines, none removed whole.
 */
export function writtenWhole(c: Ctx): boolean {
  if (c.base.blocks.length === 0 || c.headed.length > 0 || c.rows.size > 0 || c.inserts.length > 0)
    return false;
  const rows = [...namedRows(c)];
  return c.base.blocks.every((b) => rows.some((r) => b.top <= r && r <= b.bottom));
}

const word = (v: unknown): v is string => typeof v === "string" && !v.startsWith("=");

/**
 * The words the save's lines give, as text that no column's type refuses, where the sheet is written back whole; a
 * note says so.
 */
export function wordsTaken(c: Ctx, whole: boolean): void {
  if (!whole) return;
  for (const [k, e] of c.edits.entries())
    if (e.kind === "set" && e.sheet === c.sheet && word(e.value))
      c.edits[k] = { ...e, value: { text: e.value } };
  c.notes.push(
    `${c.path}: written back whole as cell lines, so the sheet is as they give it: each cell at the address its line names, a cell no line names emptied, and no row moved`,
  );
}
