// Where on a page its tables stand, for a PDF that names none: the lines its closed boxes hold, then runs of rows
// whose words part into cells, from the first such row to the last with the short lines of a wrapped cell between them.
// A caption, a heading, a list's item or a line of running words ends one.
import { cellsOf } from "../../core/pdf/read/cells.ts";
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import { FIGURE, type Row, type Word } from "../word-from-pdf/rows.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { boxedTable, touching } from "./boxed.ts";
import { columnedTable } from "./columned.ts";
import { dayOf } from "./day.ts";
import { besideRows } from "./gutters.ts";
import { rowsWithout, runsOf, wordsText } from "./kinds.ts";
import { isBold, type FaceOf } from "./look.ts";
import type { RawTable } from "./raw.ts";

/** What the reader of the page's words says of a line: its table's, one that ends a table, or neither. */
export type LineIs = (l: TextLine) => "table" | "stop" | "heading" | null;

interface Seen extends Row {
  /** Its words part into cells. */
  readonly tab: boolean;
  /** A caption is among its words. */
  readonly caption: boolean;
  /** Running words. */
  readonly prose: boolean;
  readonly is: ReturnType<LineIs>;
}

/** Some rows read as a table, in these columns where they are known. */
type Reader = (rows: readonly Seen[], columns: readonly Span[] | null) => RawTable | null;

/** Words a caption says of a table that goes on from the page before. */
export const GOES_ON: RegExp = /\b(?:continued|cont(?:['\u2019]?d)?)\b\.?/iu;

const figures = (words: readonly Word[]): number => words.filter((w) => FIGURE.test(wordsText([w]))).length;
const LABEL = /^(?:[-\u2013\u2022\u2023\u25a0\u25a1\u25aa\u25cb\u25cf\u25e6*o]|\(?(?:\d{1,3}|[a-z]{1,3})[.)])$/iu;

/** How many cells a row's words part into. */
const cellsIn = (r: Row): number => runsOf(r).length;

/** The longest run of rows that part their words into as many cells, three or more, where it is three rows or more: a table among lines that are none of it. */
function alike(group: readonly Seen[]): Seen[] {
  const runs: Seen[][] = [];
  for (const r of group) {
    const last = runs.at(-1);
    if (last !== undefined && cellsIn(last[0] as Seen) === cellsIn(r)) last.push(r);
    else runs.push([r]);
  }
  const best = runs.filter((g) => g.length >= 3 && cellsIn(g[0] as Seen) >= 3).sort((a, b) => b.length - a.length)[0];
  return best ?? [];
}

function seen(row: Row, is: LineIs, led: boolean): Seen {
  const runs = runsOf(row);
  const running = (r: readonly Word[]): boolean => r.length >= 7 && figures(r) < 0.3 * r.length;
  const says = row.words.map((w) => is(w.line));
  const listed = runs.length === 2 && LABEL.test(wordsText(runs[0] ?? []));
  // A name led by dots to a page's number is a list of contents'.
  const contents = led && runs.length <= 2 && /^(?:\d{1,3}|[ivxl]+)$/iu.test(wordsText(runs.at(-1) ?? []));
  const caption = says.includes("stop");
  const stop = caption || listed || contents;
  return {
    ...row,
    caption,
    tab: !stop && !runs.every(running) && (runs.length > 1 || (figures(row.words) >= 2 && !running(row.words))),
    prose: runs.every(running),
    is: stop ? "stop" : says.includes("table") ? "table" : says.every((s) => s === "heading") ? "heading" : null,
  };
}

/** The white between two rows in sizes of the lower's type, as if letters of each reached below its line. */
const gap = (a: Row, b: Row): number => (b.top - Math.max(a.bottom, a.base + 0.2 * a.size)) / b.size;

/** Whether a line of running words is one of a cell's in the rows over it: close under them, between where their cells start. */
function inCell(r: Seen, group: readonly Seen[]): boolean {
  const last = group.at(-1);
  const [x0, x1] = [r.words[0]?.x0 ?? 0, r.words.at(-1)?.x1 ?? 0];
  const starts = group.flatMap((g) => (g.tab ? runsOf(g).map((run) => run[0]?.x0 ?? 0) : []));
  const beyond = starts.filter((x) => x > x0 + 1.5);
  const narrow = beyond.length > 0 ? x1 < Math.min(...beyond) : starts.some((x) => x < x0 - 1.5);
  return last !== undefined && gap(last, r) <= 0.45 && narrow && starts.some((x) => Math.abs(x - x0) <= 1.5);
}

/** The rows with the last line of a paragraph as running words too, however few they are and whatever figures stand in it. */
function withLastLines(rows: readonly Seen[]): Seen[] {
  const out: Seen[] = [];
  for (const r of rows) {
    const last = out.at(-1);
    const ends = last !== undefined && last.prose && !last.tab && cellsIn(r) === 1 && gap(last, r) <= 0.45 && Math.abs((r.words[0]?.x0 ?? 0) - (last.words[0]?.x0 ?? 0)) <= 1.5;
    out.push(ends ? { ...r, tab: false, prose: true } : r);
  }
  return out;
}

/** Whether some rows after a table's are another's: further under it than any two of its own rows stand apart, with cells past the first that line up with none of its. */
function another(own: readonly Seen[], next: readonly Seen[]): boolean {
  const [last, first] = [own.at(-1), next[0]];
  if (last === undefined || first === undefined || own.length < 3) return false;
  const within = Math.max(...own.slice(1).map((r, k) => gap(own[k] as Seen, r)));
  if (gap(last, first) < Math.max(0.8, within + 0.4)) return false;
  const sides = (rows: readonly Seen[], from: number): Span[] => rows.flatMap((r) => runsOf(r).slice(from).map((run) => ({ x0: run[0]?.x0 ?? 0, x1: run.at(-1)?.x1 ?? 0 })));
  const theirs = sides(own, 0);
  const cells = sides(next.filter((r) => r.tab).slice(0, 4), 1);
  const lined = cells.filter((c) => theirs.some((o) => Math.abs(o.x0 - c.x0) <= 1.5 || Math.abs(o.x1 - c.x1) <= 1.5));
  return cells.length > 0 && lined.length < 0.35 * cells.length;
}

/** The rows of each table: tab rows near one another, what stands between two of them, and all that rules between their columns hold together (`ruled`). */
function groupsOf(rows: readonly Seen[], bold: (r: Row) => boolean, ruled: (group: readonly Row[], b: Row) => boolean): Seen[][] {
  const out: Seen[][] = [];
  let open: Seen[] | null = null;
  let between: Seen[] = [];
  rows.forEach((r, k) => {
    const last = between.at(-1) ?? open?.at(-1);
    if (open !== null && last !== undefined && !r.caption && ruled([...open, ...between], r)) {
      open.push(...between, r);
      between = [];
      return;
    }
    if (open !== null && last !== undefined && r.is !== "stop" && (!r.prose || r.tab || inCell(r, [...open, ...between]))) {
      const near = gap(last, r) <= (r.tab ? 2.2 : 1.2) && Math.abs(r.size - last.size) <= 0.25 * last.size;
      // A row in bold under one that ends the last heads a table of its own.
      const anew = r.tab && between.some((b) => b.is === "heading") && bold(r) && bold(open[0] as Row);
      if (near && r.tab && !anew && !another([...open, ...between], rows.slice(k, k + 8))) {
        open.push(...between, r);
        between = [];
        return;
      }
      if (near && !r.tab && between.length < 3) {
        between.push(r);
        return;
      }
    }
    open = r.tab ? [r] : null;
    between = [];
    if (open !== null) out.push(open);
  });
  return out;
}

/** The rows with the lines right over and under them that are one of their cells' first or last, set as close as its lines. */
function withEnds(group: readonly Seen[], rows: readonly Seen[], bold: (r: Row) => boolean): Seen[] {
  const out = [...group];
  // As far apart as a cell's lines are set within it, and no further than single-spaced ones where it shows none.
  const inside = group.flatMap((r, k) => (k > 0 && !r.tab ? [gap(group[k - 1] as Seen, r)] : []));
  const close = inside.length === 0 ? 0.45 : Math.max(0.45, Math.min(0.8, ...inside) + 0.03);
  const fits = (r: Seen, by: Seen): boolean => {
    const wide = Math.max(...out.flatMap((o) => runsOf(o).map((run) => (run.at(-1)?.x1 ?? 0) - (run[0]?.x0 ?? 0))));
    const [x0, x1] = [r.words[0]?.x0 ?? 0, r.words.at(-1)?.x1 ?? 0];
    const under = by.words.some((w) => w.x0 <= x1 && w.x1 >= x0);
    return !r.prose && r.is !== "stop" && !r.tab && under && x1 - x0 <= wide * 1.2 && Math.abs(r.size - by.size) < 0.3 && bold(r) === bold(by);
  };
  for (let k = rows.indexOf(group[0] as Seen) - 1; k >= 0; k--) {
    const [r, first] = [rows[k] as Seen, out[0] as Seen];
    if (gap(r, first) > close || !fits(r, first)) break;
    out.unshift(r);
  }
  for (let k = rows.indexOf(group.at(-1) as Seen) + 1; k < rows.length; k++) {
    const [r, last] = [rows[k] as Seen, out.at(-1) as Seen];
    if (gap(last, r) > close || !fits(r, last)) break;
    out.push(r);
  }
  return out;
}

/** The table with the line over it as its heading row, one whose words stand too close to part by themselves; null where it heads no columns. */
function headed(over: Seen | undefined, rows: readonly Seen[], read: Reader): RawTable | null {
  const first = rows[0];
  if (over === undefined || first === undefined || over.is === "stop" || over.prose || over.words.length < 2 || gap(over, first) > 1.2) return null;
  if (Math.abs(over.size - first.size) > 0.3) return null;
  const t = read([over, ...rows], null);
  const names = t?.cells.filter((c) => c.row === 0 && c.words.length > 0).length ?? 0;
  return t !== null && t.head !== null && t.head >= 1 && names >= Math.max(2, t.cols - 1) ? t : null;
}

/** Whether the lines of a table are a paragraph's, set to both edges of a narrow column: the gaps of each but the last are of one width. */
function drawnOut(t: RawTable): boolean {
  const rows = Array.from({ length: t.rows }, (_, k) => t.cells.flatMap((c) => (c.row === k ? c.words : [])).sort((a, b) => a.x0 - b.x0));
  return rows.slice(0, -1).every((ws) => {
    const gaps = ws.slice(1).map((w, k) => w.x0 - (ws[k]?.x1 ?? 0));
    return gaps.length > 1 && Math.max(...gaps) - Math.min(...gaps) <= 0.3 * (ws[0]?.size ?? 10);
  });
}

/** Whether a table no reader but this one sees is one: three rows or more, of three columns or with a column of figures, most with words in two of them. */
function likely(t: RawTable): boolean {
  if (drawnOut(t)) return false;
  const filled = Array.from({ length: t.rows }, (_, k) => t.cells.filter((c) => c.row === k && c.words.length > 0).length);
  if (filled.filter((n) => n > 1).length < 0.5 * t.rows) return false;
  const value = (words: readonly Word[]): boolean => FIGURE.test(wordsText(words).replace(/\s/gu, "")) || dayOf(wordsText(words)) !== null;
  const under = t.cells.filter((c) => c.words.length > 0 && c.row >= (t.head ?? 0));
  const column = (j: number): boolean => {
    const own = under.filter((c) => c.col === j);
    return own.length >= 2 && own.filter((c) => value(c.words)).length >= 0.6 * own.length;
  };
  return t.rows >= 3 && Array.from({ length: t.cols }, (_, j) => j).some((j) => j > 0 && column(j)) ? true : t.rows >= 4 && t.cols >= 3;
}

export interface OnPage {
  readonly tables: readonly RawTable[];
  /** Rows that part into cells and fall into no columns. */
  readonly unread: readonly {
    readonly rows: number;
    readonly words: string;
    /** The lines of those among them that part alike, a table's as a person sees it; none where none do. */
    readonly lines: readonly TextLine[];
  }[];
}

/** A table of the page before that may go on: its columns, and whether a table read on this page is its rest. */
export interface Before {
  readonly columns: readonly Span[];
  readonly goesOn: (next: RawTable) => boolean;
}

/** The first rows of a page, down to the last of `group`, read in the columns of the table before it; null where another table or other words stand there. */
function restOf(before: Before | null, group: readonly Seen[], rows: readonly Seen[], read: Reader): RawTable | null {
  const end = rows.indexOf(group.at(-1) as Seen) + 1;
  const own = rows.slice(0, end).filter((r) => r.is !== "stop" || !GOES_ON.test(wordsText(r.words)));
  if (before === null || own.some((r) => r.is === "stop" || (r.prose && !r.tab))) return null;
  const t = read(own, before.columns);
  return t !== null && before.goesOn(t) ? t : null;
}

interface Read {
  readonly rows: readonly Seen[];
  readonly table: RawTable;
}

/** A table and the rows under a heading or two in it as one: they have no heading row of their own and stand in its columns. */
function underOne(prior: Read, group: readonly Seen[], own: RawTable | null, rows: readonly Seen[], read: Reader): Read | null {
  const [from, last, first, to] = [prior.rows[0], prior.rows.at(-1), group[0], group.at(-1)].map((r) => rows.indexOf(r as Seen)) as [number, number, number, number];
  const all = rows.slice(from, to + 1);
  const between = rows.slice(last + 1, first);
  const near = all.slice(last - from + 1).every((r, k) => gap(all[last - from + k] as Seen, r) <= 3);
  if ((prior.table.head ?? 0) === 0 || (own?.head ?? 0) > 0 || between.length > 4 || !near) return null;
  if (between.some((r) => r.is === "stop" || r.prose)) return null;
  const table = read(all, null);
  const doubts = prior.table.doubts.length + (own?.doubts.length ?? 0);
  return table !== null && table.head === prior.table.head && table.cols >= prior.table.cols && table.doubts.length <= doubts ? { rows: all, table } : null;
}

const topOf = (t: RawTable): number => Math.min(...[...t.lines].map((l) => l.rect.top));

/** The tables among some lines of page `n`, top down. */
export function tablesOn(page: PageModel, n: number, lines: readonly TextLine[], is: LineIs, face: FaceOf, before: Before | null): OnPage {
  const tables: RawTable[] = [];
  let left = lines.filter((l) => l.dir === 0);
  const take = (t: RawTable): void => {
    tables.push(t);
    left = left.filter((l) => !t.lines.has(l));
  };
  let boxes = cellsOf(page.strokes);
  while (boxes.length > 0) {
    const its = touching([boxes[0] as (typeof boxes)[number]], boxes);
    boxes = boxes.filter((b) => !its.includes(b));
    if (its.length < 4) continue;
    const [x0, x1] = [Math.min(...its.map((b) => b.x0)), Math.max(...its.map((b) => b.x1))];
    const [top, bottom] = [Math.min(...its.map((b) => b.top)), Math.max(...its.map((b) => b.bottom))];
    const inside = left.filter((l) => l.base > top && l.base <= bottom && (l.rect.x0 + l.rect.x1) / 2 > x0 && (l.rect.x0 + l.rect.x1) / 2 < x1);
    const t = inside.length === 0 ? null : boxedTable(inside, page, n);
    if (t !== null) take(t);
  }
  const bold = (r: Row): boolean => isBold(r.words.map((w) => ({ ...w, page: n })), face);
  const linesOf = (of: readonly Row[]): TextLine[] => [...new Set(of.flatMap((r) => r.words.map((w) => w.line)))];
  const read: Reader = (of, columns) => columnedTable(linesOf(of), page, n, face, columns);
  const { rows: lined, led } = rowsWithout(left);
  const rows = withLastLines(besideRows(lined).map((r) => seen(r, is, led.has(r))));
  const downs = page.strokes.filter((s) => s.x1 - s.x0 <= 3 && s.bottom - s.top > 6);
  const ruled = (group: readonly Row[], b: Row): boolean => {
    const last = group.at(-1) as Row;
    const words = group.flatMap((r) => r.words);
    const [y, foot, x0, x1] = [(last.base + b.top) / 2, b.base - 0.3 * b.size, Math.min(...words.map((w) => w.x0)), Math.max(...words.map((w) => w.x1))];
    return new Set(downs.filter((s) => s.top < y && s.bottom > foot && s.x0 > x0 && s.x1 < x1).map((s) => Math.round(s.x0))).size >= 2;
  };
  const unread: { rows: number; words: string; lines: TextLine[] }[] = [];
  let prior: Read | null = null;
  groupsOf(rows, bold, ruled).forEach((group, k) => {
    const all = withEnds(group, rows, bold);
    const rest = k === 0 && tables.every((t) => topOf(t) > (group[0]?.top ?? 0)) ? restOf(before, all, rows, read) : null;
    if (rest !== null) return take(rest);
    const own = group.length < 2 ? null : read(all, null);
    const t = own === null || (own.head ?? 0) > 0 ? own : (headed(rows[rows.indexOf(all[0] as Seen) - 1], all, read) ?? own);
    const one = prior === null ? null : underOne(prior, all, t, rows, read);
    if (prior !== null && one !== null) {
      tables.splice(tables.indexOf(prior.table), 1);
      prior = { rows: one.rows, table: one.table };
      return take(one.table);
    }
    const known = group.length > 1 && group.some((r) => r.is === "table");
    const full = group.filter((r) => figures(r.words) >= 2).length;
    const core = alike(group);
    const within = core.length === 0 || (t !== null && (known || likely(t))) ? null : read(core, null);
    if (t !== null && (known || likely(t))) {
      prior = { rows: all, table: t };
      take(t);
    } else if (within !== null && likely(within)) {
      prior = { rows: core, table: within };
      take(within);
    } else if (known || (t === null && (full >= 2 || group.some((r) => figures(r.words) >= 4))))
      unread.push({ rows: group.length, words: wordsText(group[0]?.words ?? []).split(" ").slice(0, 6).join(" "), lines: linesOf(core) });
  });
  return { tables: tables.sort((a, b) => topOf(a) - topOf(b)), unread };
}
