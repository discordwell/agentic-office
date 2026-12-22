// Where a table goes on over a page's end: the head row the PDF repeats on the next page, set apart from the table, is
// left out, as Word repeats it; and rows that stand alone at the top of the next page, too few for the reader to see a
// table in them, are the table's where their words stand in its columns.
import type { TextLine } from "../../core/pdf/read/index.ts";
import { cellsOf, type Cell } from "./breaks.ts";
import type { RawUnit } from "./read.ts";

/** A unit's words, its lines' text split at spaces. */
const unitWords = (u: RawUnit): string[] => u.lines.flatMap((l) => l.text.split(/\s+/u)).filter((w) => w !== "");

/** A table unit's first line of words: those on its top baseline, left to right. */
function headWords(u: RawUnit): string[] {
  const top = Math.min(...u.lines.map((l) => l.base));
  const first = u.lines.filter((l) => l.base - top <= 2).sort((a, b) => a.rect.x0 - b.rect.x0);
  return first.flatMap((l) => l.text.split(/\s+/u)).filter((w) => w !== "");
}

/**
 * The units without the head row a table repeats where it goes on over a page end, when the PDF sets it apart from
 * the table (a tagged file marks it as a page's artifact): the lines on the next page, above the table that goes on
 * there and nothing else between, whose words are the table's first line's. `repeated`: the lines left out, on their pages.
 */
export function withoutRepeatedHeads(units: readonly RawUnit[]): { units: RawUnit[]; repeated: { page: number; text: string }[] } {
  const out: RawUnit[] = [];
  const repeated: { page: number; text: string }[] = [];
  for (let k = 0; k < units.length; k++) {
    const u = units[k] as RawUnit;
    out.push(u);
    if (u.k !== "table") continue;
    let j = k + 1;
    while (units[j] !== undefined && units[j]?.k !== "table" && units[j]?.page === u.page + 1) j++;
    const next = units[j];
    if (j === k + 1 || next === undefined || next.k !== "table" || next.page !== u.page + 1) continue;
    const between = units.slice(k + 1, j);
    const top = Math.min(...next.lines.map((l) => l.rect.top));
    const above = between.every((b) => b.lines.every((l) => l.rect.bottom <= top + 1));
    const words = between.flatMap(unitWords).join(" ");
    if (!above || words !== headWords(u).join(" ")) continue;
    repeated.push({ page: next.page, text: words });
    k = j - 1;
  }
  return { units: out, repeated };
}

const sizeOf = (l: TextLine | undefined): number => l?.spans[0]?.size ?? 10;

/** Whether cells stand each in a column of its own of a table's: its left or its right side where the table's cells have theirs. */
function inColumns(cells: readonly Cell[], table: readonly Cell[]): boolean {
  const near = (a: number, b: number): boolean => Math.abs(a - b) <= 1.5;
  return cells.every((c) => table.some((t) => near(c.x0, t.x0) || near(c.x1, t.x1)));
}

/** The lines at the top of a page that are rows of `table`, or a row's cell going on, down to the first that is none. */
function rowsAtTop(lines: readonly TextLine[], table: RawUnit): TextLine[] {
  const cells = table.lines.flatMap(cellsOf);
  const size = sizeOf(table.lines.at(-1));
  const out: TextLine[] = [];
  const left = [...lines].sort((a, b) => a.base - b.base);
  while (left.length > 0) {
    const base = left[0]?.base ?? 0;
    const row = left.splice(0, left.filter((l) => l.base - base <= 2).length);
    const its = row.flatMap(cellsOf);
    const goesOn = out.length > 0 && base - (out.at(-1)?.base ?? 0) <= 1.3 * size;
    const alike = row.every((l) => l.dir === 0 && Math.abs(sizeOf(l) - size) <= 0.5);
    if (!alike || !inColumns(its, cells) || (its.length < 2 && !goesOn)) break;
    out.push(...row);
  }
  return out;
}

/** The units with the rows a table leaves for the top of the next page as a table's unit there, after it. */
export function withRowsOver(units: readonly RawUnit[]): RawUnit[] {
  const out: RawUnit[] = [];
  let taken = new Set<TextLine>();
  units.forEach((u, k) => {
    const lines = u.lines.filter((l) => !taken.has(l));
    if (lines.length === 0) return;
    out.push(lines.length === u.lines.length ? u : { ...u, lines });
    const next = units[k + 1];
    if (u.k !== "table" || next === undefined || next.k === "table" || next.page !== u.page + 1) return;
    const page = units.filter((o) => o.page === next.page);
    // The page's own first table takes its rows itself.
    const before = page.slice(0, Math.max(0, page.findIndex((o) => o.k === "table")) || page.length);
    const rows = rowsAtTop(before.flatMap((o) => o.lines), u);
    if (rows.length === 0) return;
    taken = new Set([...taken, ...rows]);
    out.push({ k: "table", kind: "table", page: next.page, lines: rows, tag: null, table: null, apart: new Map() });
  });
  return out;
}
