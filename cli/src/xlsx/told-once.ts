// The cells a save wrote alike, side by side: formulas that go on with the row above, `D3:F21 (empty) → the formulas
// of D2:F2, carried down`, one formula along a row, one word down a column. The receipt names each such range once, so
// that a line of the file names only what differs in it.
import { linesMoved, type From, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, parseA1, type Area } from "@agentic-office/types";
import { formulaAt, type Carried } from "./carried.ts";

/** Cells of one typed word that make a range; fewer are named one by one. Two formulas alike make one. */
const WORDS = 5;
/** Cells that held something, named one by one in a range's words; past this many the rest are counted. */
const HELD = 3;

/** A range of cells written alike: its first edit, by which its line stands, where all of it is from, and its words. */
export interface Told {
  readonly first: SheetEdit;
  readonly from: From;
  readonly text: string;
}

type SetEdit = Extract<SheetEdit, { kind: "set" }>;
/** A cell written by an address of the file as it was laid out, on a line the file holds. */
const ownCell = (e: SheetEdit): e is SetEdit =>
  e.kind === "set" && e.under === undefined && e.left !== true && e.down === undefined && e.from.gone !== true;
interface Cell {
  readonly e: SetEdit;
  readonly row: number;
  readonly col: number;
  /** What the cell was given, the same words for cells that were given the same. */
  readonly key: string;
}
interface Block extends Area {
  readonly key: string;
  readonly cells: readonly Cell[];
}

/** What a line's words give a cell, in short: `content` drops the value a formula shows. */
export interface Words {
  readonly content: (text: string) => string;
  readonly short: (text: string) => string;
}

/** Cells of one column, one under the other, given the same. */
function runsDown(cells: readonly Cell[]): Block[] {
  const out: Block[] = [];
  for (const c of cells.toSorted((a, b) => a.col - b.col || a.row - b.row)) {
    const last = out.at(-1);
    if (last !== undefined && last.left === c.col && last.bottom === c.row - 1 && last.key === c.key)
      out[out.length - 1] = { ...last, bottom: c.row, cells: [...last.cells, c] };
    else out.push({ top: c.row, bottom: c.row, left: c.col, right: c.col, key: c.key, cells: [c] });
  }
  return out;
}

/** Runs of the same rows in columns side by side, one block. */
function besideEachOther(runs: readonly Block[]): Block[] {
  const out: Block[] = [];
  for (const r of runs.toSorted((a, b) => a.top - b.top || a.bottom - b.bottom || a.left - b.left)) {
    const last = out.at(-1);
    if (last?.top === r.top && last.bottom === r.bottom && last.right === r.left - 1 && last.key === r.key)
      out[out.length - 1] = { ...last, right: r.right, cells: [...last.cells, ...r.cells] };
    else out.push(r);
  }
  return out;
}

/** "(empty)" for cells that all were, "(empty but D5 20, D6 30 and 4 more)", or what each of them held. */
function heldBefore(cells: readonly Cell[], words: Words): string {
  const held = cells.filter((c) => c.e.from.before !== "");
  if (held.length === 0) return "(empty)";
  const was = (c: Cell): string => words.short(words.content(c.e.from.before));
  if (held.length === cells.length && new Set(held.map(was)).size === 1) return `(each ${was(held[0] as Cell)})`;
  const some = held.slice(0, HELD).map((c) => `${c.e.at} ${was(c)}`);
  const more = held.length - some.length;
  return `(${held.length === cells.length ? "" : "empty but "}${some.join(", ")}${more > 0 ? ` and ${more} more` : ""})`;
}

/** What a block's cells were given, its first cell's formula `reading` the columns it reads. */
function given(b: Block, words: Words, reading: (e: SheetEdit) => string): string {
  const wide = b.right > b.left;
  if (b.key.startsWith("^")) {
    const row = Number(b.key.slice(1));
    return `the formula${wide ? "s" : ""} of ${formatA1({ ...b, top: row, bottom: row }, null)}, carried down`;
  }
  const first = (b.cells[0] as Cell).e;
  if (first.from.after === "") return "(empty)";
  const said = words.short(words.content(first.from.after));
  return b.key.startsWith(">") ? `${said}, and so on to the right${reading(first)}` : said;
}

/**
 * The edits told as part of a range, each by the range it is in. `carried` gives the cell whose formula an edit goes on
 * with, `reading` the columns its formula reads, and `named` a sheet's name in the saved book `after`.
 */
export function toldOnce(
  edits: readonly SheetEdit[],
  after: WorkbookModel,
  named: (sheet: string) => string,
  { carried, reading, words }: { carried: Carried; reading: (e: SheetEdit) => string; words: Words },
): ReadonlyMap<SheetEdit, Told> {
  const sheets = new Map(after.sheets.map((s) => [s.name, s]));
  const cellOf = (e: SheetEdit): Cell | null => {
    const p = ownCell(e) ? parseA1(e.at) : null;
    if (!ownCell(e) || p?.ok !== true) return null;
    const { top: row, left: col } = p.range;
    const cell = (key: string): Cell => ({ e, row, col, key });
    const above = carried(e);
    if (above !== null) return cell(`^${above.replace(/\D/gu, "")}`);
    if (typeof e.value !== "string" || !e.value.startsWith("=")) return cell(`=${e.from.after}`);
    const sheet = linesMoved(edits, e.sheet).length > 0 ? undefined : sheets.get(named(e.sheet));
    const formula = sheet === undefined ? null : formulaAt(sheet, row, col);
    return formula === null ? null : cell(`>${formula}`);
  };
  const out = new Map<SheetEdit, Told>();
  const cells = edits.flatMap((e) => cellOf(e) ?? []);
  for (const own of Map.groupBy(cells, (c) => `${c.e.from.file}\n${c.e.sheet}`).values())
    for (const b of besideEachOther(runsDown(own))) {
      if (b.cells.length < (b.key.startsWith("=") ? WORDS : 2)) continue;
      const all = b.cells.map((c) => c.e);
      const lines = [...new Set(all.flatMap((e) => e.from.lines))].toSorted((x, y) => x - y);
      const first = all.reduce((x, y) => ((y.from.lines[0] ?? 0) < (x.from.lines[0] ?? 0) ? y : x));
      const told = {
        first,
        from: { ...first.from, lines },
        text: `${formatA1(b, null)} ${heldBefore(b.cells, words)} → ${given(b, words, reading)}`,
      };
      for (const e of all) out.set(e, told);
    }
  return out;
}
