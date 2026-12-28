// A row put in or taken out by hand, as in a text file: a new row's line typed among a block's, and the rows under it
// numbered on by one, or left as they were so that two lines have one number, or the new line with no number at all. Read
// a cell at a time, the rows under it would be typed over one another, their looks would stay a row above, and a total
// under them would leave the new row out. The file is put as the folder says it, `+ | …` for the new row and each other
// row under the number it has, where every row of the sheet from there on is found again in the file; else it stays as
// typed.
import { barParts } from "./bars.ts";
import { parseSheet, type Parsed } from "./parse.ts";
import type { SheetLayout } from "./sheet.ts";
import { formulaPart } from "./text.ts";

interface Laid {
  readonly row: number;
  readonly cells: readonly string[];
  readonly line: string;
}
interface Typed {
  /** The line's place in the file, from 0; its row, null where it gives none. */
  readonly k: number;
  readonly row: number | null;
  readonly cells: readonly string[];
}
/** What the file says of its rows so far: how many are put in and taken out, and what each line that changes becomes. */
interface Walk {
  added: number;
  gone: number;
  /** The first row the changes move, and whether the rows under it are typed with the numbers they come to have. */
  from: number | null;
  renumbered: boolean;
  readonly put: Map<number, string>;
  readonly after: Map<number, number>;
}

const REF = /(\$?[A-Z]{1,3}\$?)(\d{1,7})(?![\d(])/gu;
/** Whether `typed` is `laid` but for rows named up to `added` further on or `gone` further back. */
function alike(typed: string, laid: string, w: Pick<Walk, "added" | "gone">): boolean {
  if (typed === laid) return true;
  const [a, b] = [typed, laid].map((t) => ({ rest: t.replace(REF, "$1#"), rows: [...t.matchAll(REF)].map((m) => Number(m[2])) }));
  return a !== undefined && b !== undefined && a.rest === b.rest && a.rows.every((r, k) => r - (b.rows[k] ?? 0) <= w.added && (b.rows[k] ?? 0) - r <= w.gone);
}

/** A typed cell as the laid row's cell says it, where it is that one; null for another formula, which only its own row can say. */
function cellRead(typed: string, laid: string, w: Walk): string | null {
  if (laid.startsWith("→") || (laid.startsWith("=") && typed.startsWith("=") && alike(formulaPart(typed), formulaPart(laid), w))) return laid;
  return typed.startsWith("=") ? null : typed;
}

/** The typed row's cells where it is the laid row, some of its other cells changed; null where it is another. */
function rowRead(t: Typed, laid: Laid, w: Walk): readonly string[] | null {
  if (t.row !== null && (t.row < laid.row - w.gone || t.row > laid.row + w.added)) return null;
  const first = laid.cells.findIndex((c) => c !== "");
  if (first < 0 || cellRead(t.cells[first] ?? "", laid.cells[first] ?? "", w) !== laid.cells[first]) return null;
  const n = Math.max(t.cells.length, laid.cells.length);
  const cells = Array.from({ length: n }, (_, k) => cellRead(t.cells[k] ?? "", laid.cells[k] ?? "", w));
  if (cells.includes(null)) return null;
  const held = laid.cells.flatMap((c, k) => (c === "" ? [] : [cells[k] === c]));
  return held.filter(Boolean).length * 2 >= held.length ? cells.map((c) => c ?? "") : null;
}

const rowsOf = (base: SheetLayout): Laid[] => {
  const lines = base.text.split("\n");
  return [...base.entries.values()].flatMap((e) => (e.kind === "row" ? [{ row: e.row, cells: e.cells, line: lines[e.line - 1] ?? "" }] : []));
};

/** The file's row lines, one with bars and no number too. */
function typedRows(parsed: readonly Parsed[]): Typed[] {
  return parsed.flatMap((p): Typed[] => {
    if (p.kind === "row") return [{ k: p.line - 1, row: p.row, cells: p.cells }];
    const bare = p.kind === "unknown" && p.text.trim().startsWith("|") ? barParts(p.text) : null;
    return bare === null ? [] : [{ k: p.line - 1, row: null, cells: bare }];
  });
}

/** Puts `rows[j]` in as the laid row `laid`. */
function matched(w: Walk, t: Typed, laid: Laid, cells: readonly string[]): void {
  const same = cells.length === laid.cells.length && cells.every((c, k) => c === laid.cells[k]);
  w.renumbered ||= t.row !== laid.row;
  if (t.row !== laid.row || same) w.put.set(t.k, same ? laid.line : `${laid.row} | ${cells.join(" | ")}`);
}

/** How many of the lines from `j` on, `most` at the most, are new rows over the laid row `want`; 0 where none is. */
function newOver(rows: readonly Typed[], j: number, want: Laid, w: Walk, most: number): number {
  for (let n = 1; j + n < rows.length && n <= most; n++) {
    const t = rows[j + n - 1];
    // Each new line has the number its place gives it, or that of the row it stands over, or none.
    if (t === undefined || (t.row !== null && t.row !== want.row + w.added - w.gone + n - 1 && t.row !== want.row)) return 0;
    const next = rows[j + n];
    if (next !== undefined && rowRead(next, want, { ...w, added: w.added + n }) !== null) return n;
  }
  return 0;
}

/** The laid row further on, `most` at the most, that `t` is, those between taken out and it numbered so; 0 for none. */
function furtherOn(laid: readonly Laid[], i: number, t: Typed, w: Walk, most: number): number {
  for (let n = 1; n <= most; n++) {
    const l = laid[i + n];
    if (l !== undefined && t.row === l.row + w.added - w.gone - n && rowRead(t, l, { ...w, gone: w.gone + n }) !== null) return i + n;
  }
  return 0;
}

/**
 * Walks the typed rows beside the laid ones; null where one cannot be placed. Rows are put in or taken out, as many as
 * the file has more or fewer: both at once may be rows typed in another order, which stay the rows they are.
 */
function walked(rows: readonly Typed[], laid: readonly Laid[]): Walk | null {
  const more = rows.length - laid.length;
  if (more === 0) return null;
  const w: Walk = { added: 0, gone: 0, from: null, renumbered: false, put: new Map(), after: new Map() };
  let i = 0;
  for (let j = 0; j < rows.length; j++) {
    const [t, want] = [rows[j], laid[i]];
    if (t === undefined) return null;
    if (want === undefined) {
      if (w.from !== null) return null;
      break;
    }
    const cells = rowRead(t, want, w);
    if (cells !== null) {
      matched(w, t, want, cells);
      i++;
      continue;
    }
    const n = i > 0 && laid[i - 1]?.row === want.row - 1 ? newOver(rows, j, want, w, more - w.added) : 0;
    if (n > 0) {
      for (const x of rows.slice(j, j + n)) w.put.set(x.k, `+ | ${x.cells.join(" | ")}`);
      w.after.set(want.row - 1, n);
      [w.added, w.from, j] = [w.added + n, w.from ?? want.row, j + n - 1];
      continue;
    }
    const on = furtherOn(laid, i, t, w, -more - w.gone);
    if (on > 0) {
      [w.gone, w.from, i, j] = [w.gone + on - i, w.from ?? want.row, on, j - 1];
      continue;
    }
    // A row typed anew under its own number, over any row put in or taken out.
    if (w.from !== null || t.row === null) return null;
    while ((laid[i]?.row ?? Infinity) <= t.row) i++;
  }
  return w.from === null || i < laid.length ? null : w;
}

/** A line's text with no rows in its addresses. */
const unplaced = (line: string): string => formulaPart(line).replace(REF, "$1#");

/** The other lines the folder did not lay out, each as the laid line it is; null where one names a row the changes move. */
function othersRead(parsed: readonly Parsed[], lines: readonly string[], base: SheetLayout, w: Walk): Map<number, string> | null {
  const laid = new Set(base.text.split("\n"));
  const typed = new Set(lines);
  const left = Map.groupBy([...laid].filter((l) => l.trim() !== "" && !typed.has(l)), unplaced);
  const last = base.entries.values().reduce((n, e) => Math.max(n, e.kind === "range" ? e.area.bottom : e.row), 0);
  const out = new Map<number, string>();
  for (const p of parsed) {
    const line = lines[p.line - 1] ?? "";
    if (p.kind === "structure" || p.kind === "new_row" || p.kind === "sort") return null;
    if (p.kind === "row" || p.kind === "blank" || w.put.has(p.line - 1) || laid.has(line)) continue;
    // What it asks for is not known, so neither is what the rows about it are.
    if (p.kind === "unknown") return null;
    const own = left.get(unplaced(line))?.find((l) => alike(formulaPart(line), formulaPart(l), w));
    const as = own ?? under(p, line, last, w);
    if (as !== null) out.set(p.line - 1, as);
    else if (p.kind !== "fact" && [...line.matchAll(REF)].some((m) => Number(m[2]) >= (w.from ?? 1))) return null;
  }
  return out;
}

/** A cell typed under every row of the sheet, no formula, by its number before the changes; null for any other line. */
function under(p: Parsed, line: string, last: number, w: Walk): string | null {
  const moved = w.renumbered ? w.added - w.gone : 0;
  if (p.kind !== "cell" || p.text.startsWith("=") || p.row <= last + moved) return null;
  return line.replace(/^(\s*[A-Za-z]{1,3})\d+/u, (_, col: string) => `${col}${p.row - moved}`);
}

/** Each row line that has the number of a row whose own line stands further down the file, and where that one stands. */
export function overOwn(parsed: readonly Parsed[], base: SheetLayout): ReadonlyMap<Parsed, number> {
  const first = (cells: readonly string[]): string => cells.find((c) => c !== "") ?? "";
  const laid = new Map(rowsOf(base).map((l) => [l.row, first(l.cells)]));
  const own = new Map(parsed.flatMap((p) => (p.kind === "row" && first(p.cells) !== "" && first(p.cells) === laid.get(p.row) ? [[p.row, p.line] as const] : [])));
  return new Map(
    parsed.flatMap((p) => {
      const at = p.kind === "row" ? own.get(p.row) : undefined;
      return p.kind === "row" && at !== undefined && p.line < at && first(p.cells) !== laid.get(p.row) ? [[p, at] as const] : [];
    }),
  );
}

const rowsSaid = (n: number): string => (n === 1 ? "a row" : `${n} rows`);

/**
 * A sheet's file with rows put in and taken out by hand as the folder's lines, and what the receipt says of it; null
 * where there is none, or where a line elsewhere, `others`, names a row the changes move.
 */
export function withRowsPutIn(
  text: string,
  base: SheetLayout | undefined,
  sheet: string,
  others: readonly string[],
): { readonly text: string; readonly notes: readonly string[] } | null {
  if (base === undefined || text === base.text) return null;
  const parsed = parseSheet(text);
  const w = walked(typedRows(parsed), rowsOf(base));
  if (w === null) return null;
  const from = w.from ?? 1;
  if (others.some((l) => [...l.matchAll(REF)].some((m) => Number(m[2]) >= from))) return null;
  const lines = text.split("\n");
  const rest = othersRead(parsed, lines, base, w);
  if (rest === null) return null;
  const put = new Map([...w.put, ...rest]);
  if ([...put].every(([k, l]) => lines[k] === l)) return null;
  const added = [...w.after].map(([row, n]) => `${rowsSaid(n)} put in under row ${row}`);
  const said = [...added, ...(w.gone === 0 ? [] : [`${rowsSaid(w.gone)} taken out`])].join(" and ");
  return {
    text: lines.map((l, k) => put.get(k) ?? l).join("\n"),
    notes: [`${sheet}: read as ${said}, the rows below moving with their looks and formulas; \`+ | …\` under a row's line puts one in, and the other lines keep their numbers`],
  };
}
