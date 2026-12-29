// A range line written in the numbers a row insert of the same save gives its rows. A line the folder shows names
// rows as laid out, but a column's range line written again with its end past the line the layout showed by exactly
// the rows the save inserts among those rows, onto rows that are empty or hold another formula, a total, names the
// rows after the insert: `C6:C8` written `C6:C9` beside a row inserted after 8 means the three rows and the new one,
// never the total laid out as row 9. It is read so, and the receipt says so: the rows as laid out keep the line's
// formula, the new rows take it, and the cells it would name as laid out keep what they hold. Onto a row the save
// types there as laid out, in a column the formula reads and with the line's columns left empty, the line is read as
// the folder numbers it: that row takes it. A line the layout does not show is read so too where its end, as laid
// out, runs onto rows that hold nothing for its formula to read and the new rows account for them: the file shows its
// rows, the new ones among them, and names the last.
import { columnNumber, formatA1, type Area } from "@agentic-office/types";
import { arrowHolds, movedTo, rowCellText, same, type Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import { shifted } from "./either-way.ts";
import type { NewLines } from "./new-lines.ts";
import type { Parsed } from "./parse.ts";
import { lineLeft } from "./row-below.ts";
import { cellKey, rowKey } from "./sheet.ts";
import { typed, unescaped, writtenPart } from "./text.ts";

type Range = Extract<Parsed, { kind: "range" }>;

/** Rows a save inserts after row `after` as laid out, and the columns a `+ |` line types a value in, by new row. */
export interface RowInsert {
  readonly after: number;
  readonly count: number;
  readonly typed: readonly ReadonlySet<number>[];
}

/** A `+ |` line's cell that types a value: not empty, no `→`. */
const typedCell = (t: string): boolean => t !== "" && !t.startsWith("→");

/** The file's row inserts: its insert lines, and each run of `+ |` lines under the row line above it. */
export function rowInserts(
  parsed: readonly Parsed[],
  nl: NewLines,
  left: (row: number) => number,
): RowInsert[] {
  const out: RowInsert[] = nl.added.flatMap((a) =>
    a.axis === "rows" ? [{ after: a.after, count: a.count, typed: [] }] : [],
  );
  let [last, run] = [0, [] as Extract<Parsed, { kind: "new_row" }>[]];
  const flush = (): void => {
    if (run.length > 0 && last > 0)
      out.push({
        after: last,
        count: run.length,
        typed: run.map(
          (p) => new Set(p.cells.flatMap((t, k) => (typedCell(t) ? [left(last) + k] : []))),
        ),
      });
    run = [];
  };
  for (const p of parsed) {
    if (p.kind === "new_row") run.push(p);
    else if (p.kind !== "note") {
      flush();
      if (p.kind === "row" && !nl.fills.has(p.line)) last = Math.max(last, p.row);
    }
  }
  flush();
  return out;
}

/** What a cell shows at the layout: its line's text, its row's, or its range line's formula; "" for none. */
function shownAt(c: Ctx, row: number, col: number): string {
  const e = c.base.entries.get(cellKey(row, col));
  if (e?.kind === "cell") return e.text;
  const t = rowCellText(c.base, row, col);
  if (t !== null && !t.startsWith("→")) return t;
  return arrowHolds(c.base, cellKey(row, col)) ?? t ?? "";
}

/**
 * The columns the file types a value in on row `row` as laid out, on its row line or cell lines; none when the layout
 * shows the row.
 */
function typedAnew(c: Ctx, row: number): Set<number> {
  const out = new Set<number>();
  if (c.base.entries.has(rowKey(row))) return out;
  const left = lineLeft(c, row);
  for (const [k, t] of (c.rows.get(row) ?? []).entries()) if (typedCell(t)) out.add(left + k);
  for (const [key, n] of c.named) {
    const at = /^([A-Z]+)(\d+)$/u.exec(key);
    if (at?.[1] !== undefined && Number(at[2]) === row && !c.base.entries.has(key) && typedCell(n.text))
      out.add(columnNumber(at[1]));
  }
  return out;
}

/** The columns a range line's formula reads on its first row, `row`: B for `=B2*2.5` written on C2:C5. */
function readsOnRow(formula: string, row: number): Set<number> {
  const refs = formula
    .replace(/"[^"]*"/gu, "")
    .matchAll(/(?<![A-Za-z_$.!\d])\$?([A-Z]{1,3})(\d+)(?![\d(A-Za-z_])/gu);
  return new Set(
    [...refs].flatMap((m) => (m[1] !== undefined && Number(m[2]) === row ? [columnNumber(m[1])] : [])),
  );
}

/** The rows of an insert a line covers, `count` from its first, which the save leaves at `first`. */
interface NewRows {
  readonly ins: RowInsert;
  readonly first: number;
  readonly count: number;
}

/** What a line written in the numbers after the save's row inserts covers: rows as laid out, and the new ones. */
interface Past {
  /** Its area over the rows as laid out. */
  readonly was: Area;
  readonly news: readonly NewRows[];
}

/** The rows the inserts among the area's rows, `among`, leave it over, its own numbers read as after them. */
function afterInserts(a: Area, among: readonly RowInsert[]): Past | null {
  let shift = 0;
  const news = among.toSorted((x, y) => x.after - y.after).map((ins) => {
    const first = ins.after + shift + 1;
    shift += ins.count;
    return { ins, first, count: Math.min(ins.count, a.bottom - first + 1) };
  });
  const by = (row: number): number =>
    among.reduce((n, ins) => (ins.after < row ? n + ins.count : n), 0);
  let bottom = a.bottom;
  while (bottom >= a.top && bottom + by(bottom) > a.bottom) bottom--;
  return bottom < a.top ? null : { was: { ...a, bottom }, news: news.filter((n) => n.count > 0) };
}

/**
 * The range line `p` read in the numbers after an insert: the layout's range line of its columns from its first row,
 * and the one insert among those rows, when the line ends past that one by exactly the rows it inserts, onto cells
 * that are empty or hold a formula of their own other than the line's, and onto no row the file types for the formula
 * to read; or one that runs past its rows' data (pastData); else null. A line of the rows the layout shows it with is
 * in the layout's numbers, wherever its rows' data ends.
 */
export function pastInserts(c: Ctx, p: Range): Past | null {
  if (c.base.entries.get(p.key)?.kind === "range") return null;
  return pastLine(c, p) ?? pastData(c, p.area, readsOnRow(writtenPart(p.text), p.area.top));
}

function pastLine(c: Ctx, p: Range): Past | null {
  const a = p.area;
  const was = [...c.base.entries.values()].find(
    (e) =>
      e.kind === "range" &&
      e.area.top === a.top &&
      e.area.left === a.left &&
      e.area.right === a.right,
  );
  if (was?.kind !== "range" || was.area.bottom >= a.bottom) return null;
  const among = c.inserts.filter((i) => i.after >= a.top - 1 && i.after <= was.area.bottom);
  const [ins] = among;
  if (among.length !== 1 || ins === undefined || was.area.bottom + ins.count !== a.bottom)
    return null;
  // A row the file types anew there, in a column the formula reads, leaving the line's columns to it, is the row the
  // line grows onto in the numbers the folder shows, as the guide has it written: the line is read as laid out.
  const formula = writtenPart(p.text);
  const reads = readsOnRow(formula, a.top);
  for (let row = was.area.bottom + 1; row <= a.bottom; row++) {
    const cols = [...typedAnew(c, row)];
    if (cols.some((col) => reads.has(col)) && cols.every((col) => col < a.left || col > a.right))
      return null;
  }
  for (let row = was.area.bottom + 1; row <= a.bottom; row++)
    for (let col = a.left; col <= a.right; col++) {
      const t = writtenPart(shownAt(c, row, col));
      const line = movedTo(unescaped(formula), a, cellKey(row, col));
      const other = t.startsWith("=") && !same(t, line);
      if (t !== "" && !other) return null;
    }
  return afterInserts(a, among);
}

/** Whether row `row` holds something as laid out, or the file types it there: in a column of `reads`, or anywhere. */
function holdsData(c: Ctx, row: number, reads: ReadonlySet<number>): boolean {
  const typedThere = typedAnew(c, row);
  if (reads.size > 0)
    return [...reads].some((col) => typedThere.has(col) || shownAt(c, row, col) !== "");
  const laid = [...c.base.entries.values()].some(
    (e) => (e.kind === "row" || e.kind === "cell") && e.row === row,
  );
  return laid || typedThere.size > 0;
}

/**
 * An area that ends, as laid out, on rows that hold nothing in the columns it `reads` (none: in any), read in the
 * numbers after the inserts among its rows, when those account for every row past the last that holds something: the
 * file shows its new rows there. Null for any other.
 */
function pastData(c: Ctx, a: Area, reads: ReadonlySet<number>): Past | null {
  if (c.inserts.length === 0) return null;
  let last = a.bottom;
  while (last >= a.top && !holdsData(c, last, reads)) last--;
  if (last < a.top || last === a.bottom) return null;
  const among = c.inserts.filter((i) => i.after >= a.top - 1 && i.after <= last);
  const rows = among.reduce((n, i) => n + i.count, 0);
  return a.bottom > last + rows ? null : afterInserts(a, among);
}

/** The text of a line read so on its first row as laid out, in the layout's numbers; null when it names a new row. */
function readBackAt(c: Ctx, p: Range, { was, news }: Past): string | null {
  const text = writtenPart(p.text);
  if (!text.startsWith("=")) return text;
  const gone = news.map(({ ins, first }) => ({
    kind: "delete" as const,
    axis: "rows" as const,
    first,
    last: first + ins.count - 1,
  }));
  // The first row as laid out is lower where rows go in above it.
  const top = news.reduce((n, x) => (x.ins.after < was.top ? n + x.ins.count : n), was.top);
  const f = movedTo(unescaped(text), p.area, cellKey(top, was.left));
  const back = shifted(gone, c.sheet)(f.slice(1));
  return back === null ? null : `=${back}`;
}

/**
 * A range line down a new column over its rows as laid out, and the rows the save inserts among them, which it takes in
 * as the block's own columns do; the new ones at its end too where the line is written in the numbers after the insert.
 */
export function columnRows(c: Ctx, p: Range): { readonly p: Range; readonly news: readonly NewRows[] } {
  const a = p.area;
  const past = pastData(c, a, readsOnRow(writtenPart(p.text), a.top));
  const back = past === null ? null : readBackAt(c, p, past);
  if (past !== null && back !== null)
    return { p: { ...p, area: past.was, text: back }, news: past.news };
  const news = c.inserts.filter((i) => i.after >= a.top && i.after < a.bottom);
  return { p, news: news.map((ins) => ({ ins, first: ins.after + 1, count: ins.count })) };
}

/** What the receipt says of a line read so: the rows it covers, and those past them it would name as laid out. */
function readNote(c: Ctx, p: Range, { was, news }: Past): string {
  const key = formatA1(was, null);
  const count = news.reduce((n, x) => n + x.count, 0);
  const rows = count === 1 ? "row" : "rows";
  const read = `${c.path} line ${p.line}: ${p.key} is read as the rows after the insert, ${key} and the new ${rows}`;
  const beyond = { ...p.area, top: was.bottom + 1 };
  let held = false;
  for (let row = beyond.top; row <= beyond.bottom; row++)
    for (let col = beyond.left; col <= beyond.right; col++) held ||= shownAt(c, row, col) !== "";
  if (!held) return read;
  const now = { ...beyond, top: beyond.top + count, bottom: beyond.bottom + count };
  const one = beyond.top === beyond.bottom && beyond.left === beyond.right;
  return `${read}, as its end runs past ${key} by the ${rows} this save inserts there; ${formatA1(beyond, null)} as laid out, ${formatA1(now, null)} now, ${one ? "keeps what it holds" : "keep what they hold"}`;
}

/**
 * The range line written in the numbers after the insert, as the edits that write it: the rows as laid out, its formula
 * read back into the layout's numbers, through `asLaid`, and each new row's cell, once the insert has made it; a
 * cell a `+ |` line types keeps its value. The line is refused when its formula names a new row.
 */
export function readAsNew(
  c: Ctx,
  p: Range,
  past: Past,
  asLaid: (c: Ctx, p: Range) => void,
): void {
  const { was, news } = past;
  const text = writtenPart(p.text);
  const formula = text.startsWith("=");
  const on = (row: number, col: number): string =>
    formula ? movedTo(unescaped(text), p.area, cellKey(row, col)) : text;
  const back = readBackAt(c, p, past);
  const key = formatA1(was, null);
  if (back === null) {
    c.problems.push({
      file: c.path,
      line: p.line,
      text: `${p.key}: ${p.text}`,
      why: `it runs past ${key} by the rows this save inserts there, and its formula names one of them: write it again after this save, when the folder shows the new rows`,
    });
    return;
  }
  asLaid(c, { ...p, key, area: was, text: back });
  const from: SheetEdit["from"] = { file: c.path, lines: [p.line], before: "", after: p.text };
  for (const { ins, first, count } of news)
    for (let k = 1; k <= count; k++)
      for (let col = p.area.left; col <= p.area.right; col++) {
        if (ins.typed[k - 1]?.has(col) === true) continue;
        // A `+ |` line's row goes by the number the save leaves it at; an insert line's by its place in the insert, with
        // all else its formula names as laid out, which the insert then moves.
        const isPlus = ins.typed.length > 0;
        const t = typed(isPlus || !formula ? on(first + k - 1, col) : movedTo(unescaped(back), was, cellKey(ins.after + k, col)));
        if (t.kind === "problem") continue;
        c.edits.push({
          kind: "set",
          sheet: c.sheet,
          at: cellKey(ins.after + k, col),
          value: t.value,
          expect: null,
          departure: !formula,
          from,
          under: { axis: "rows", after: ins.after, ranged: true },
        });
      }
  c.notes.push(readNote(c, p, past));
}
