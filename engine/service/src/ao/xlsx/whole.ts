// A sheet file written back whole: every block the folder laid out a row a line is now cell lines (no `##` heading
// and no row line left), so the file is the sheet. A cell no line names is emptied, and a word a line gives goes in
// where a number was, one receipt line saying so. A column whose header the save gives a new word is judged by that
// word, not by the numbers under the header it replaces, so the words its lines give under it are written too.
import { parseA1 } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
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

/** A column's rows under a header the save replaces: from the row under it to the row above the next block. */
interface Under {
  readonly col: number;
  readonly first: number;
  readonly last: number;
}

/** The columns whose header cell the save sets to another word, each with the rows under that header. */
function reheaded(c: Ctx): Under[] {
  const out: Under[] = [];
  for (const e of c.edits) {
    if (e.kind !== "set" || e.sheet !== c.sheet || !word(e.value)) continue;
    const p = parseA1(e.at);
    if (!p.ok) continue;
    const { top: row, left: col } = p.range;
    if (blockOf(c.base.blocks, row)?.header !== row || e.from.before.trim() === e.value) continue;
    const next = Math.min(...c.base.blocks.flatMap((b) => (b.top > row ? [b.top] : [])));
    out.push({ col, first: row + 1, last: next - 1 });
  }
  return out;
}

/**
 * The words the save's lines give, as text that no column's type refuses: each of a sheet written back whole, and each
 * under a header the save replaces. A note says the sheet was written back whole.
 */
export function wordsTaken(c: Ctx, whole: boolean): void {
  const heads = reheaded(c);
  if (!whole && heads.length === 0) return;
  const under = (at: string): boolean => {
    const p = parseA1(at);
    if (!p.ok) return false;
    const { top: row, left: col } = p.range;
    return heads.some((h) => h.col === col && h.first <= row && row <= h.last);
  };
  for (const [k, e] of c.edits.entries())
    if (e.kind === "set" && e.sheet === c.sheet && word(e.value) && (whole || under(e.at)))
      c.edits[k] = { ...e, value: { text: e.value } };
  if (whole)
    c.notes.push(
      `${c.path}: written back whole as cell lines, so the sheet is as they give it: each cell at the address its line names, a cell no line names emptied, and no row moved`,
    );
}
