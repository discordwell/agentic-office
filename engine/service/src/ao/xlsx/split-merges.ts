// A value a line gives a cell of a merged block past its first, which no merge has a place for. Where the line of the
// block's first row gives it, or the save gives two such cells values of their own, the save undoes the merge and each
// cell holds what its line says. One such cell typed alone, or a range line that runs across the block, is more likely
// a wrong address in a title or a band: the merge stays and the line is refused with its name and both ways to go on. A
// cell of a lower row that read as the first one does is written there, and a range line over the whole block writes
// its first cell, as a write that meets a merge does (core/sheet-ops guards.ts). With a sort line on the sheet, a row
// that says the first cell's value under a merge that runs down the rows undoes it, as each row then goes by itself.
import type { SheetApplied } from "@agentic-office/contracts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { keepEdits, rowCellText, within, type Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import { underMerge } from "./refusals.ts";
import { inRowLine, lineLeft } from "./row-below.ts";
import { cellKey } from "./sheet.ts";

type Write = Extract<SheetEdit, { kind: "set" | "fill" }>;

const isWrite = (e: SheetEdit): e is Write => e.kind === "fill" || (e.kind === "set" && e.under === undefined);
const empties = (e: Write): boolean => e.kind === "set" && (e.value === null || e.value === "");

const areaOf = (e: Write): Area | null => {
  const p = parseA1(e.kind === "set" ? e.at : e.range);
  return p.ok ? p.range : null;
};

/** The cells of the merge an edit writes. */
function cellsIn(m: Area, e: Write): string[] {
  const a = areaOf(e);
  if (a === null) return [];
  const out: string[] = [];
  for (let row = Math.max(m.top, a.top); row <= Math.min(m.bottom, a.bottom); row++)
    for (let col = Math.max(m.left, a.left); col <= Math.min(m.right, a.right); col++) out.push(cellKey(row, col));
  return out;
}

/** Whether the edit is a cell of a row's line, not one a cell line or a range line names. */
function onRowLine(c: Ctx, e: Write): boolean {
  const a = e.kind === "set" ? areaOf(e) : null;
  return a !== null && e.kind === "set" && !c.named.has(e.at) && inRowLine(c, a.top, a.left);
}

/** Whether the edit comes from a range line that covers the merge whole, which stands for its first cell. */
const overWhole = (c: Ctx, m: Area, e: Write): boolean =>
  (e.kind === "fill" || (!c.named.has(e.at) && !onRowLine(c, e))) && c.ranges.some((r) => within(m, r.area));

const textAt = (c: Ctx, row: number, col: number): string => {
  const e = c.base.entries.get(cellKey(row, col));
  return e?.kind === "cell" ? e.text : (rowCellText(c.base, row, col) ?? "");
};

/** The row's line as the folder would write it, with the edit's text in its cell; null where the line starts past it. */
function rowWith(c: Ctx, e: Extract<Write, { kind: "set" }>, a: Area): string | null {
  const left = lineLeft(c, a.top);
  if (a.left < left) return null;
  let right = a.left;
  for (const x of c.base.entries.values()) {
    if (x.kind === "row" && x.row === a.top) right = Math.max(right, x.left + x.cells.length - 1);
    if (x.kind === "cell" && x.row === a.top) right = Math.max(right, x.col);
  }
  const cells = Array.from({ length: right - left + 1 }, (_, k) =>
    left + k === a.left ? e.from.after : textAt(c, a.top, left + k),
  );
  return `${a.top} | ${cells.join(" | ")}`;
}

/** Why a lone cell, or a range line that runs on past the merge, is not written, and what to write; null for the core's words. */
function stays(c: Ctx, m: Area, e: Write): string | null {
  const [a, block, first] = [areaOf(e), formatA1(m, c.sheet), cellKey(m.top, m.left)];
  if (a === null) return null;
  const why = underMerge(formatA1(a, c.sheet), block, first);
  if (e.kind === "fill") {
    if (a.top >= m.top && a.bottom <= m.bottom) return null;
    const rows = m.top === m.bottom ? `row ${m.top}` : `rows ${m.top} to ${m.bottom}`;
    return `${why}: write the line in parts that leave out ${rows}`;
  }
  const lone = c.named.has(e.at) && a.top === m.top && textAt(c, m.top, m.left) !== "";
  const line = lone ? rowWith(c, e, a) : null;
  return line === null
    ? null
    : `${underMerge(formatA1(a, c.sheet), formatA1(m, null), first)}: write it in ${first}, or in a cell outside them; or, to undo the merge and give each cell its own value, write the row on one line, \`${line}\``;
}

/**
 * Whether the writes past the merge's first cell undo it: its first row's line gives one, or two cells or more are
 * given, but where each says what the first cell then holds, as the rows of a cell merged down a column do, and no
 * line sorts them.
 */
function undoes(c: Ctx, m: Area, past: readonly Write[], firsts: readonly Write[]): boolean {
  if (past.some((e) => onRowLine(c, e) && areaOf(e)?.top === m.top)) return true;
  const sets = past.filter((e) => e.kind === "set");
  if (c.sorts.length > 0 && m.bottom > m.top && sets.length > 0) return true;
  const held = firsts.at(-1)?.from.after ?? textAt(c, m.top, m.left);
  return sets.length > 1 && sets.some((e) => e.from.after !== held);
}

/** Marks each write that undoes the merge it is in, and takes out those the merge stands against, each named. */
export function splitMerges(c: Ctx): void {
  const writes = c.edits.filter(isWrite);
  const split = new Set<SheetEdit>();
  const out = new Set<SheetEdit>();
  const parted = c.edits.flatMap((e) => (e.kind === "rule" && e.rule.kind === "merge" ? e.rule.from : []));
  for (const m of c.base.merges) {
    const first = cellKey(m.top, m.left);
    const met = writes.flatMap((e) => {
      const cells = cellsIn(m, e);
      return cells.length === 0 ? [] : [{ e, cells }];
    });
    const inner = met.filter(({ e, cells }) => !empties(e) && cells.some((at) => at !== first)).map(({ e }) => e);
    const past = inner.filter((e) => !overWhole(c, m, e));
    for (const e of inner) if (e.kind === "set" && overWhole(c, m, e)) out.add(e);
    const firsts = met.filter(({ cells }) => cells.includes(first)).map(({ e }) => e);
    if (parted.some((a) => formatA1(a, null) === formatA1(m, null)) || undoes(c, m, past, firsts)) {
      for (const e of past) split.add(e);
      continue;
    }
    const now = firsts.at(-1)?.from.after;
    const same = past.flatMap((e) => (e.kind === "set" && e.from.after === now ? [e] : []));
    for (const e of same) out.add(e);
    if (same.length > 0)
      c.notes.push(`${underMerge(same.map((e) => e.at).join(", "), formatA1(m, c.sheet), first)}: written there once`);
    for (const e of past) {
      const why = out.has(e) ? null : stays(c, m, e);
      if (why === null) continue;
      out.add(e);
      const text = `${e.kind === "set" ? e.at : e.range}: ${e.from.after}`;
      c.problems.push({ file: c.path, line: e.from.lines[0] ?? null, text, why });
    }
  }
  if (split.size + out.size === 0) return;
  keepEdits(
    c,
    c.edits.filter((e) => !out.has(e)).map((e) => (split.has(e) ? { ...e, split: true } : e)),
  );
}

/** Merges named one by one in their line; past this many the rest are counted. */
const MERGES = 12;

/** The merges the save undid, one line for all; none when it undid none. */
export function undoneLine(notes: SheetApplied["notes"]): string[] {
  const all = [...new Set(notes.flatMap((n) => (n.note === "merge_undone" ? [n.merge] : [])))];
  if (all.length === 0) return [];
  const more = all.length > MERGES ? ` and ${all.length - MERGES} more` : "";
  const [what, their] = all.length === 1 ? ["merge", "its"] : ["merges", "their"];
  return [
    `${what} undone, as the save gives ${their} cells values of their own: ${all.slice(0, MERGES).join(", ")}${more}; each cell keeps its look`,
  ];
}
