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
import { beside } from "./gutters.ts";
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
const LABEL = /^(?:[-\u2022\u25cf\u25aa*]|\(?(?:\d{1,3}|[a-z]{1,3})[.)])$/iu;

/** The page's rows: lines that stand beside one another are one, a cell of two lines beside a cell of one. */
function pageRows(lines: readonly TextLine[]): { readonly rows: Row[]; readonly led: ReadonlySet<Row> } {
  const out: Row[] = [];
  const { rows, led } = rowsWithout(lines);
  for (const r of rows) {
    const last = out.at(-1);
    if (last === undefined || !beside(last.base, r)) out.push(r);
    else out[out.length - 1] = { ...last, base: r.base, bottom: Math.max(last.bottom, r.bottom), words: [...last.words, ...r.words] };
  }
  return { rows: out, led };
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

const gap = (a: Row, b: Row): number => (b.top - a.bottom) / b.size;

/** The rows of each table: tab rows near one another, what stands between two of them, and all that rules between their columns hold together (`ruled`). */
function groupsOf(rows: readonly Seen[], bold: (r: Row) => boolean, ruled: (group: readonly Row[], b: Row) => boolean): Seen[][] {
  const out: Seen[][] = [];
  let open: Seen[] | null = null;
  let between: Seen[] = [];
  for (const r of rows) {
    const last = between.at(-1) ?? open?.at(-1);
    if (open !== null && last !== undefined && !r.caption && ruled([...open, ...between], r)) {
      open.push(...between, r);
      between = [];
      continue;
    }
    if (open !== null && last !== undefined && r.is !== "stop" && !(r.prose && !r.tab)) {
      const near = gap(last, r) <= (r.tab ? 2.2 : 1.2) && Math.abs(r.size - last.size) <= 0.25 * last.size;
      // A row in bold under one that ends the last heads a table of its own.
      const anew = r.tab && between.some((b) => b.is === "heading") && bold(r) && bold(open[0] as Row);
      if (near && r.tab && !anew) {
        open.push(...between, r);
        between = [];
        continue;
      }
      if (near && !r.tab && between.length < 3) {
        between.push(r);
        continue;
      }
    }
    open = r.tab ? [r] : null;
    between = [];
    if (open !== null) out.push(open);
  }
  return out;
}

/** The rows with the lines right over and under them that are one of their cells' first or last, set as close as its lines. */
function withEnds(group: readonly Seen[], rows: readonly Seen[], bold: (r: Row) => boolean): Seen[] {
  const out = [...group];
  const fits = (r: Seen, by: Seen): boolean => {
    const wide = Math.max(...out.flatMap((o) => runsOf(o).map((run) => (run.at(-1)?.x1 ?? 0) - (run[0]?.x0 ?? 0))));
    const [x0, x1] = [r.words[0]?.x0 ?? 0, r.words.at(-1)?.x1 ?? 0];
    const under = by.words.some((w) => w.x0 <= x1 && w.x1 >= x0);
    return !r.prose && r.is !== "stop" && !r.tab && under && x1 - x0 <= wide * 1.2 && Math.abs(r.size - by.size) < 0.3 && bold(r) === bold(by);
  };
  for (let k = rows.indexOf(group[0] as Seen) - 1; k >= 0; k--) {
    const [r, first] = [rows[k] as Seen, out[0] as Seen];
    if (gap(r, first) > 0.45 || !fits(r, first)) break;
    out.unshift(r);
  }
  for (let k = rows.indexOf(group.at(-1) as Seen) + 1; k < rows.length; k++) {
    const [r, last] = [rows[k] as Seen, out.at(-1) as Seen];
    if (gap(last, r) > 0.45 || !fits(r, last)) break;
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

/** Whether a table no reader but this one sees is one: three rows or more, of three columns or with a column of figures. */
function likely(t: RawTable): boolean {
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
  readonly unread: readonly { readonly rows: number; readonly words: string }[];
}

/** A table of the page before that may go on: its columns, and whether a table read on this page is its rest. */
export interface Before {
  readonly columns: readonly Span[];
  readonly goesOn: (next: RawTable) => boolean;
}

/** The first rows of a page read in the columns of the table before it; null where another table or other words stand there. */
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
  const read: Reader = (of, columns) => columnedTable([...new Set(of.flatMap((r) => r.words.map((w) => w.line)))], page, n, face, columns);
  const { rows: lined, led } = pageRows(left);
  const rows = lined.map((r) => seen(r, is, led.has(r)));
  const downs = page.strokes.filter((s) => s.x1 - s.x0 <= 3 && s.bottom - s.top > 6);
  const ruled = (group: readonly Row[], b: Row): boolean => {
    const last = group.at(-1) as Row;
    const words = group.flatMap((r) => r.words);
    const [y, foot, x0, x1] = [(last.base + b.top) / 2, b.base - 0.3 * b.size, Math.min(...words.map((w) => w.x0)), Math.max(...words.map((w) => w.x1))];
    return new Set(downs.filter((s) => s.top < y && s.bottom > foot && s.x0 > x0 && s.x1 < x1).map((s) => Math.round(s.x0))).size >= 2;
  };
  const unread: { rows: number; words: string }[] = [];
  let prior: Read | null = null;
  groupsOf(rows, bold, ruled).forEach((group, k) => {
    const rest = k === 0 && tables.every((t) => topOf(t) > (group[0]?.top ?? 0)) ? restOf(before, group, rows, read) : null;
    if (rest !== null) return take(rest);
    const all = withEnds(group, rows, bold);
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
    if (t !== null && (known || likely(t))) {
      prior = { rows: all, table: t };
      take(t);
    } else if (known || (t === null && (full >= 2 || group.some((r) => figures(r.words) >= 4))))
      unread.push({ rows: group.length, words: wordsText(group[0]?.words ?? []).split(" ").slice(0, 6).join(" ") });
  });
  return { tables: tables.sort((a, b) => topOf(a) - topOf(b)), unread };
}
