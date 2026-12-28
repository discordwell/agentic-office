// Two tables in a row. Word joins two tables that touch into one, so a paragraph always stands between them: a Word
// file's shows as its bare {anchor} line. In the agent's lines an empty line between two tables' lines parts them: a
// blank line, one of spaces, or one of [ ] words only. The rows after it are a new table, not rows added to the one
// above, and the line writes no paragraph of its own: wherever a new table would touch another table, the save writes
// the empty paragraph Word keeps there (NewBlock.apart), and an empty paragraph the agent deleted between two tables
// that stay is kept. A new table made of the document's own lines lays them out (NewBlock.layout).
import type { FolderLine } from "@agentic-office/contracts/folder";
import type { AnchorId, NewBlock } from "@agentic-office/types";
import { NEW_TABLE_LINE } from "../parse/line.ts";
import type { BaseEntry } from "./base.ts";
import { showsEmpty } from "./empty-line.ts";
import type { MadePart } from "./new-cells.ts";
import type { Entry, Seq } from "./seq.ts";

/** A new table's line, which heads the new rows under it (parse/line.ts NEW_TABLE_LINE). */
export const isNewTableLine = (e: Entry): boolean =>
  e.base === null && e.line.kind === "fixed" && NEW_TABLE_LINE.test(e.line.raw);

export const isTableLine = (e: Entry): boolean =>
  e.line.kind === "row" ||
  (e.line.kind === "fixed" && e.base?.block.kind === "table") ||
  isNewTableLine(e);

/** The table an entry's line is of, or null for a new row and any other line. */
const tableOf = (e: Entry): AnchorId | null => {
  const b = e.base?.block;
  return b === undefined ? null : b.kind === "row" ? b.table : b.kind === "table" ? b.anchor : null;
};

/** A new line with no words and no marker: an empty line, as an agent types one to part two tables. */
const wordless = (e: Entry): boolean =>
  e.base === null &&
  !e.refused &&
  e.line.kind === "block" &&
  e.line.marker === null &&
  e.line.label === null &&
  e.line.text.every((t) => t.t === "text" && t.text.trim() === "");

export interface Partings {
  /** Empty lines between two tables' lines, which write nothing. */
  readonly separators: ReadonlySet<Entry>;
  /** The first line of a table after an empty line, a blank one included: a new row there starts a new table. */
  readonly parted: ReadonlySet<Entry>;
}

/** The lines of the sequence that part two tables, and those that start a table so parted. */
export function partings(seq: Seq): Partings {
  const es = seq.entries;
  const separators = new Set<Entry>();
  const parted = new Set<Entry>();
  // Two of one table's lines are never parted: a line between two rows is refused (walk.ts inserts). Nor is a new
  // table's line from the rows under it, which it heads whatever empty line stands between.
  const apart = (a: Entry, b: Entry): boolean =>
    isTableLine(a) &&
    isTableLine(b) &&
    !isNewTableLine(a) &&
    (tableOf(a) === null || tableOf(a) !== tableOf(b));
  // One whose [ ] asks for a look that shows without words is a paragraph of its own between them.
  const empty = (k: number): boolean => {
    const [e, next] = [es[k], es[k + 1]];
    if (e === undefined || !wordless(e) || e.line.kind !== "block") return false;
    return !showsEmpty(e.line, next !== undefined && isTableLine(next));
  };
  for (let k = 0; k < es.length; k++) {
    if (!empty(k)) continue;
    let end = k;
    while (empty(end)) end++;
    const [before, after] = [es[k - 1], es[end]];
    if (before !== undefined && after !== undefined && apart(before, after)) {
      for (const s of es.slice(k, end)) separators.add(s);
      parted.add(after);
    }
    k = end - 1;
  }
  // A blank line is no line the parser keeps: it shows as a gap in line numbers that no ↳ line fills. So does the rule
  // Markdown has under a table's first row, which parts nothing.
  const attached = new Set(seq.attach.map((a) => `${a.at.file}:${a.at.line}`));
  const gap = (a: FolderLine, b: FolderLine): boolean => {
    // A long row goes on over lines of its own.
    const end = a.at.line + (a.kind === "row" ? (a.goesOn ?? 0) : 0);
    if (a.at.file !== b.at.file || b.at.line <= end + 1) return false;
    if (b.kind === "row" && b.underRule === true) return false;
    for (let l = end + 1; l < b.at.line; l++)
      if (!attached.has(`${a.at.file}:${l}`)) return true;
    return false;
  };
  for (let k = 1; k < es.length; k++) {
    const [a, b] = [es[k - 1] as Entry, es[k] as Entry];
    if (b.line.kind === "row" && apart(a, b) && gap(a.line, b.line)) parted.add(b);
  }
  return { separators, parted };
}

/**
 * The empty paragraphs a new table of the lines from `first` to before `end` needs beside it: before it where the
 * nearest line that stays above it is a table's, after it where the nearest below is an existing table's (a new table
 * there asks for its own, before it).
 */
export function apartOf(
  seq: Seq,
  separators: ReadonlySet<Entry>,
  first: number,
  end: number,
): Pick<NewBlock, "apart"> {
  const near = (from: number, step: 1 | -1): Entry | undefined => {
    for (let j = from; j >= 0 && j < seq.entries.length; j += step) {
      const e = seq.entries[j] as Entry;
      if (!separators.has(e) && e.away !== true) return e;
    }
    return undefined;
  };
  const above = near(first - 1, -1);
  const below = near(end, 1);
  const before = above !== undefined && isTableLine(above);
  const after = below !== undefined && isTableLine(below) && tableOf(below) !== null;
  if (before && after) return { apart: "both" };
  return before ? { apart: "before" } : after ? { apart: "after" } : {};
}

/**
 * A new table lays out the document's own lines (NewBlock.layout): a row holds a line moved into it, but for a row of
 * another table, a cell names a paragraph by its {anchor}, or a cell holds a heading or a styled line. Cells of several paragraphs or list items are
 * blocks side by side where they are its only row, or its first and the document has no table to be like (`like`), or
 * its line asks for no lines; under a row of labels, or where its line asks for a header row, they are data's.
 */
export function laysOut(
  rows: readonly Entry[],
  made: readonly (readonly (readonly MadePart[])[])[],
  like: boolean,
  asked: NewBlock["lined"],
): boolean {
  const theirs = (e: Entry | undefined): boolean => e?.from?.block.kind === "row";
  const taken = made.some((r, i) => !theirs(rows[i]) && r.some((c) => c.some((p) => p.id !== null)));
  if (taken || rows.some((e) => e.moved && !theirs(e))) return true;
  if (rows.some(theirs)) return false;
  const parts = made.flat(2);
  if (parts.some((p) => p.form?.marker?.m === "heading" || p.form?.tag !== undefined)) return true;
  if (asked?.header === true) return false;
  const blocks = made.map((r) =>
    r.some((c) => c.length > 1 || c.some((p) => p.typed !== null || p.form?.marker !== undefined)),
  );
  if (asked?.lines === false) return blocks.includes(true);
  return blocks[0] === true && (made.length === 1 || !like);
}

/**
 * An empty paragraph between two tables the agent deleted while both stay: Word would join them, so it is kept. Its
 * neighbours in the base are a row and a table's line, whose lines still stand next to each other.
 */
export function keptBetween(
  base: readonly BaseEntry[],
  seq: Seq,
  b: BaseEntry,
  gone: ReadonlySet<AnchorId>,
): boolean {
  if (!("text" in b.block) || b.block.text !== "" || b.block.inCell !== null) return false;
  const [prev, next] = [base[b.order - 1], base[b.order + 1]];
  if (prev?.block.kind !== "row" || next?.block.kind !== "table") return false;
  if (gone.has(prev.anchor) || gone.has(next.anchor)) return false;
  const at = (a: AnchorId): number => seq.entries.findIndex((e) => e.base?.anchor === a);
  const [i, j] = [at(prev.anchor), at(next.anchor)];
  return i >= 0 && j === i + 1;
}
