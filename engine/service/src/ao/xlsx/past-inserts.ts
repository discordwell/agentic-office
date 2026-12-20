// A range line written in the numbers a row insert of the same save gives its rows. A line the folder shows names
// rows as laid out, but a column's range line written again with its end past the line the layout showed by exactly
// the rows the save inserts among those rows, onto rows that are empty or hold another formula, a total, names the
// rows after the insert: `C6:C8` written `C6:C9` beside a row inserted after 8 means the three rows and the new one,
// never the total laid out as row 9. It is read so, and the receipt says so: the rows as laid out keep the line's
// formula, the new rows take it, and the cells it would name as laid out keep what they hold. Onto a row the save
// types there as laid out, in a column the formula reads and with the line's columns left empty, the line is read as
// the folder numbers it: that row takes it.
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

/** The layout's range line `p` writes again with a later end, the one insert among its rows, and the rows past it. */
interface Past {
  readonly was: Area;
  readonly ins: RowInsert;
}

/**
 * The range line `p` read in the numbers after an insert: the layout's range line of its columns from its first row,
 * and the one insert among those rows, when the line ends past that one by exactly the rows it inserts, onto cells
 * that are empty or hold a formula of their own other than the line's, and onto no row the file types for the formula
 * to read; else null.
 */
export function pastInserts(c: Ctx, p: Range): Past | null {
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
  return { was: was.area, ins };
}

/**
 * The range line written in the numbers after the insert, as the edits that write it: the rows as laid out, its formula
 * read back into the layout's numbers, through `onRange`, and each new row's cell, once the insert has made it; a
 * cell a `+ |` line types keeps its value. The line is refused when its formula names a new row.
 */
export function readAsNew(
  c: Ctx,
  p: Range,
  past: Past,
  onRange: (c: Ctx, p: Range) => void,
): void {
  const { was, ins } = past;
  const text = writtenPart(p.text);
  const formula = text.startsWith("=");
  const [first, last] = [ins.after + 1, ins.after + ins.count];
  const gone = { kind: "delete", axis: "rows", first, last } as const;
  const back = formula ? shifted([gone], c.sheet)(unescaped(text).slice(1)) : text;
  if (back === null) {
    c.problems.push({
      file: c.path,
      line: p.line,
      text: `${p.key}: ${p.text}`,
      why: `it runs past ${formatA1(was, null)} by the rows this save inserts there, and its formula names one of them: write it again after this save, when the folder shows the new rows`,
    });
    return;
  }
  const key = formatA1(was, null);
  onRange(c, { ...p, key, area: was, text: formula ? `=${back}` : text });
  const under = { axis: "rows", after: ins.after } as const;
  const from: SheetEdit["from"] = { file: c.path, lines: [p.line], before: "", after: p.text };
  for (let k = 1; k <= ins.count; k++)
    for (let col = p.area.left; col <= p.area.right; col++) {
      if (ins.typed[k - 1]?.has(col) === true) continue;
      const at = cellKey(ins.after + k, col);
      const v = formula ? movedTo(unescaped(text), p.area, at) : text;
      const t = typed(v);
      if (t.kind === "problem") continue;
      c.edits.push({
        kind: "set",
        sheet: c.sheet,
        at,
        value: t.value,
        expect: null,
        departure: !formula,
        from,
        under,
      });
    }
  const beyond = { ...p.area, top: was.bottom + 1 };
  const now = { ...beyond, top: beyond.top + ins.count, bottom: beyond.bottom + ins.count };
  const one = beyond.top === beyond.bottom && beyond.left === beyond.right;
  const rows = ins.count === 1 ? "row" : "rows";
  c.notes.push(
    `${c.path} line ${p.line}: ${p.key} is read as the rows after the insert, ${key} and the new ${rows}, as its end runs past ${key} by the ${rows} this save inserts there; ${formatA1(beyond, null)} as laid out, ${formatA1(now, null)} now, ${one ? "keeps what it holds" : "keep what they hold"}`,
  );
}
