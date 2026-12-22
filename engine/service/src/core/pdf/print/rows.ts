// The printed rows a new line of a page's file stands between, and which of them it is like: an entry of a contents
// list, a row of a table or a point of a list, by what the line says and what the rows are.
import type { Rect } from "@agentic-office/types";
import { tableCells, type TextLine } from "../read/index.ts";
import type { Page, PathAt } from "../words/page.ts";
import { lineChars } from "../words/printed.ts";
import type { NewLine } from "./lines.ts";

/** A row as the page prints it: a table's with its cells, a list's point, an entry, or a paragraph whole. */
export interface RowAt {
  /** Its block by its place among the page's. */
  readonly block: number;
  /** Its lines by their place among the page's, cell by cell. */
  readonly cells: readonly (readonly number[])[];
  /** The baselines of its first line and of its last. */
  readonly first: number;
  readonly last: number;
  readonly rect: Rect;
  readonly table: boolean;
}

const RUNNING: ReadonlySet<string> = new Set(["header", "footer", "page_number", "form_area"]);
export const sizeOf = (l: TextLine | undefined): number => Math.max(1, ...(l?.spans.map((s) => s.size) ?? []));

function rowAt(p: Page, block: number, cells: readonly (readonly number[])[]): RowAt | null {
  const lines = cells.flat().flatMap((k) => p.page.lines[k] ?? []);
  if (lines.length === 0 || lines.some((l) => l.dir !== 0)) return null;
  const bases = lines.map((l) => l.base);
  const rects = lines.map((l) => l.rect);
  return {
    block,
    cells,
    table: p.page.blocks[block]?.kind === "table",
    first: Math.min(...bases),
    last: Math.max(...bases),
    rect: { x0: Math.min(...rects.map((r) => r.x0)), x1: Math.max(...rects.map((r) => r.x1)), top: Math.min(...rects.map((r) => r.top)), bottom: Math.max(...rects.map((r) => r.bottom)) },
  };
}

/** What stands before a list's point: a sign of its own, or its number or letter. */
export const MARK: RegExp = /^([^\p{L}\p{N}\s]|\(?(?:\d{1,3}|[a-z]|[ivx]+)[.)])\s+(?=\S)/u;

/** The mark drawn before a line, as a dot or a square that is no letter; null where it has none. */
export function drawnMark(p: Page, k: number | undefined): PathAt | null {
  const l = p.page.lines[k ?? -1];
  const size = sizeOf(l);
  const small = (n: number): boolean => n > 0.12 * size && n < 0.9 * size;
  const found = p.paths.find(({ rect: r, drawn }) => {
    const y = (r.top + r.bottom) / 2;
    return l !== undefined && drawn.painted && small(r.x1 - r.x0) && small(r.bottom - r.top) && r.x1 < l.rect.x0 && r.x0 > l.rect.x0 - 2.5 * size && y > l.base - 0.9 * size && y < l.base;
  });
  return found ?? null;
}
/** A block's lines as the points of a list the reader takes for one paragraph; whole for any other. */
function pointsOf(p: Page, lines: readonly number[]): (readonly number[])[] {
  const marked = lines.map((k) => drawnMark(p, k) !== null || MARK.test(`${p.page.lines[k]?.text.trim() ?? ""} x`));
  if (marked[0] !== true || marked.filter(Boolean).length < 2) return [lines];
  const out: number[][] = [];
  lines.forEach((k, n) => (marked[n] === true ? out.push([k]) : out.at(-1)?.push(k)));
  return out;
}

/** The rows of a block, by its place among the page's; `lines`: each line of it a row, as the page's file parts them. */
export function rowsOf(p: Page, block: number, lines: boolean): RowAt[] {
  const b = p.page.blocks[block];
  if (b === undefined) return [];
  if (b.kind === "table") return tableCells(p.page.lines, b.lines).flatMap((cells) => rowAt(p, block, cells) ?? []);
  const rows = lines ? b.lines.map((k) => rowAt(p, block, [[k]])) : pointsOf(p, b.lines).map((ls) => rowAt(p, block, [ls]));
  return rows.flatMap((r) => r ?? []);
}

export interface Among {
  readonly over: RowAt | null;
  readonly next: RowAt | null;
  /** The rows round them, from the top down, theirs among them. */
  readonly rows: readonly RowAt[];
}

/** The rows a new line goes between; `at`: the block it follows, as blockAt has it; `done`: the new line it follows. */
export function amongOf(p: Page, l: NewLine, at: number | null, done: RowAt | null): Among {
  const body = p.page.blocks.flatMap((b, k) => (RUNNING.has(b.kind) ? [] : [k]));
  const block = at !== null && body.includes(at) ? at : null;
  const own = block === null ? [] : rowsOf(p, block, l.row !== null);
  const over = done ?? (l.row === null ? (own.at(-1) ?? null) : (own[l.row] ?? null));
  const all = body.flatMap((k) => (k === block ? own : rowsOf(p, k, false))).sort((a, b) => a.first - b.first);
  const from = over?.last ?? own[0]?.rect.top ?? Number.NEGATIVE_INFINITY;
  const next = all.find((r) => r.first > from + 0.3 * sizeOf(p.page.lines[r.cells[0]?.[0] ?? -1])) ?? null;
  return { over, next, rows: all };
}

/** A line's letters with the glyphs that draw them, in the order of its text; null where one has none. */
export interface Drawn {
  readonly i: number;
  readonly ch: string;
  readonly x0: number;
  readonly x1: number;
}
export function lettersOf(p: Page, k: number | undefined): Drawn[] | null {
  const line = p.page.lines[k ?? -1];
  const list = line === undefined ? null : lineChars(line, p.chars);
  if (list === null) return null;
  const out = list.flatMap((i) => {
    const [c, g] = [p.chars[i], p.glyphs[i]?.[0]];
    return c === undefined || g === undefined ? [] : [{ i, ch: c.ch, x0: g.from.x, x1: g.to.x }];
  });
  return out.length === list.length && out.length > 0 ? out.sort((a, b) => a.x0 - b.x0) : null;
}
