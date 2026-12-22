// The lines of a sheet file written in the numbers the save's inserts and deletes give its rows, read back into the
// numbers the folder shows, which the guide asks for (readings.ts): under `insert 1 row after 5` the new row's lines and
// then `A7: Lay paths`, the folder having shown `A6: Lay paths`. A formula that is the folder's own as the save leaves
// it asks for no change, and one that names a new row goes in as written once the inserts are made. Read as written,
// the row pushed down took another row's place, or its own was emptied.
import { tokenizeFormula } from "../../core/formula/index.ts";
import { formatA1, type Area } from "@agentic-office/types";
import { same, within } from "./diff-ctx.ts";
import { expectOf, type Problem, type SheetEdit, type Under } from "./edits.ts";
import { areaOf } from "./inserted.ts";
import type { Parsed } from "./parse.ts";
import { opsOf, readingsIn, type Reading } from "./readings.ts";
import { groupsOf, layoutWords, quoted, rowOf, sameWord, shared, words, type Group, type Words } from "./row-groups.ts";
import { cellKey, rowKey, type SheetLayout } from "./sheet.ts";
import { formulaPart, typed } from "./text.ts";

/** The file's lines as the folder numbers them, and what the receipt says of those it reads otherwise than written. */
export interface ReadBack {
  readonly parsed: readonly Parsed[];
  readonly notes: readonly string[];
  readonly problems: readonly Problem[];
  /** The cells whose formula names new rows as the save leaves them, each written once the inserts are made. */
  readonly edits: readonly SheetEdit[];
}

/** Why a row line standing below one of a later row is not read as its row moved, and what sorts rows. */
export const ROW_MOVED =
  "rows are not moved by moving their lines: this row stays where it is. To sort rows, leave the numbers in their order and move what stands after each number, a formula of a cell's own naming its new row's cells; a line `sort by Boat`, with a column's heading, does it in one and takes the rows' looks and notes along";

const WRITE = "under an insert or a delete line, write";

/** Whether every line that names cells is the folder's own, each row once and in order, none under an insert line. */
function asShown(parsed: readonly Parsed[], base: SheetLayout, at: Words, groups: readonly Group[]): boolean {
  let last = 0;
  for (const p of parsed) {
    const e = p.kind === "range" ? base.entries.get(p.key) : undefined;
    if (p.kind === "range" && (e?.kind !== "range" || !same(e.formula, p.text))) return false;
  }
  return groups.every((g) => {
    const u = g.under;
    if (u !== null && g.row > u.after && g.row <= u.after + u.count) return false;
    const next = g.row > last && shared(base, at, g, g.row, null) === words(base, g);
    last = g.row;
    return next;
  });
}

/** The line at `row`, each cell's text as `read` gives it by its column. */
function put(p: Parsed, row: number, left: number, read: (col: number, text: string) => string): Parsed {
  if (p.kind === "cell") return { ...p, row, key: cellKey(row, p.col), text: read(p.col, p.text) };
  if (p.kind === "note") return { ...p, row };
  if (p.kind === "row") return { ...p, row, cells: p.cells.map((t, k) => read(left + k, t)) };
  if (p.kind !== "range") return p;
  const area = { ...p.area, top: row, bottom: row + p.area.bottom - p.area.top };
  return { ...p, area, key: formatA1(area, null), text: read(p.area.left, p.text) };
}

/** The areas a formula names on its own sheet, by the sheet names left off. */
function areasOf(formula: string): (Area | null)[] {
  const t = tokenizeFormula(formula.replace(/^=/u, ""));
  if (!t.ok) return [null];
  return t.tokens.list.flatMap((k) => (k.kind === "ref" && k.prefix === null ? [areaOf(k)] : []));
}

/** The most cells a reference is looked through for one that holds something. */
const LOOKED = 5000;

/**
 * Whether the cells formula `is` names and `was` does not are all empty at the layout, or `own`, the formula's own
 * cell: no line numbered as the folder has it would name them.
 */
function emptyBeyond(at: Words, is: string, was: string, own: string): boolean {
  const [now, before] = [areasOf(is), areasOf(was)];
  return now.every((a, k) => {
    const b = before[k];
    if (a === null || b === undefined || b === null) return false;
    if ((a.bottom - a.top + 1) * (a.right - a.left + 1) > LOOKED) return false;
    for (let row = a.top; row <= a.bottom; row++)
      for (let col = a.left; col <= a.right; col++) {
        const one = { top: row, bottom: row, left: col, right: col };
        if (!within(one, b) && cellKey(row, col) !== own && at(row, col) !== "") return false;
      }
    return true;
  });
}

const span = (a: number, z: number): string => (a === z ? `${a}` : `${a} to ${z}`);

/** What the receipt says of groups read as moved rows, a run of them in one sentence. */
function movedNote(path: string, run: readonly (readonly [Group, Reading])[]): string {
  const [first, last] = [run[0] as readonly [Group, Reading], run.at(-1) as readonly [Group, Reading]];
  const [top, end] = [first[0].lines[0] as Parsed, last[0].lines.at(-1) as Parsed];
  const by = "each row by the number the folder shows";
  const [now, was] = [span(first[0].row, last[0].row), span(first[1].row, last[1].row)];
  if (top === end)
    return `${path} line ${top.line}, ${quoted(top)}, is read as row ${was}'s line, which this save moves to ${now}: ${WRITE} ${by}`;
  const rows = run.length === 1 ? `row ${was}'s` : `the lines of rows ${was}`;
  return `${path} lines ${top.line} to ${end.line}, ${quoted(top)} to ${quoted(end)}, are read as ${rows}${run.length === 1 ? " lines" : ""}, which this save moves to ${now}: ${WRITE} ${by}`;
}

/** The file's lines, those written in the numbers the save leaves read back into the folder's. */
export function readBack(path: string, sheet: string, parsed: readonly Parsed[], base: SheetLayout): ReadBack {
  const [notes, problems, edits]: [string[], Problem[], SheetEdit[]] = [[], [], []];
  const plain = opsOf(parsed, false);
  const at = layoutWords(base);
  if (plain.all.length === 0 || asShown(parsed, base, at, groupsOf(parsed, base, plain.inserts)))
    return { parsed, notes, problems, edits };
  const { ops, back, now, groups } = readingsIn(parsed, base, at, sheet, plain);
  const out = new Map<number, Parsed>();
  const unsaid = (p: Parsed, whose: string): void => {
    const why = `its formula names a row this save inserts, and the line is read as ${whose}: write it again after this save, when the folder shows the new row`;
    problems.push({ file: path, line: p.line, text: quoted(p), why, anew: true });
  };
  /** A cell's formula written as given once the inserts are made, its line left as the folder has it. */
  const late = (p: Parsed, at: string, before: string, after: string): void => {
    const t = typed(after, at);
    if (t.kind === "problem") problems.push({ file: path, line: p.line, text: `${at}: ${after}`, why: t.why });
    else {
      const from = { file: path, lines: [p.line], before, after };
      const moved = before.startsWith("=") ? now(formulaPart(before).slice(1)) : null;
      const expect = moved === null ? expectOf(before) : `=${moved}`;
      edits.push({ kind: "set", sheet, at, value: t.value, expect, departure: false, from, left: true });
    }
  };
  /** A cell's text in the folder's numbers: the folder's own where it is that, as the save leaves it. */
  const laidText = (p: Parsed, row: number) => (col: number, text: string): string => {
    if (!text.startsWith("=")) return text;
    const laid = at(row, col);
    if (sameWord(text, laid, now)) return laid;
    const f = back.formula(formulaPart(text).slice(1));
    const again = f === null ? null : now(f);
    if (f !== null && again !== null && same(`=${again}`, formulaPart(text))) return `=${f}`;
    if (p.kind === "range") unsaid(p, `row ${row}'s as the folder shows it`);
    else late(p, cellKey(row, col), laid, text);
    return laid;
  };
  const newText = (p: Parsed, under: Under) => (_: number, text: string): string => {
    if (!text.startsWith("=")) return text;
    const f = back.newFormula(formulaPart(text).slice(1), under);
    if (f !== null) return `=${f}`;
    unsaid(p, "a new row's");
    return "";
  };
  /** The rows of groups read as moved, each row as written with the row it is. */
  const movedRows = new Map<number, number>();
  for (const [g, r] of groups) if (r.how === "moved") movedRows.set(g.row, r.row);
  const left = (row: number): number => {
    const e = base.entries.get(rowKey(row));
    return e?.kind === "row" ? e.left : 1;
  };
  const own = (p: Parsed, row: number): Parsed =>
    put(p, row, left(row), (col, text) => {
      const laid = at(row, col);
      if (!text.startsWith("=") || !laid.startsWith("=") || same(text, laid)) return text;
      const [was, is, key] = [formulaPart(laid), formulaPart(text), cellKey(row, col)];
      const stays = sameWord(text, laid, now);
      // The folder's formula over the new rows at its range's end too: read as laid out, it takes in one row more.
      const f = stays || p.kind === "range" ? null : back.formula(is.slice(1));
      if (!stays && (f === null || !same(`=${f}`, was))) return text;
      if (movedRows.size === 0 && !emptyBeyond(at, is, was, key)) {
        const saved = now(is.slice(1));
        if (saved !== null)
          notes.push(
            `${path} line ${p.line}, ${key}: ${is}, is read by the numbers the folder shows, so it is saved as =${saved}: for the rows this save leaves at those numbers, write \`${is}\` again once saved`,
          );
        return text;
      }
      if (stays)
        notes.push(
          `${path} line ${p.line}, ${key}: ${is}, is read as the folder's own ${was}, which this save makes ${is}: ${WRITE} each reference by the number the folder shows`,
        );
      else late(p, key, laid, text);
      return laid;
    });
  let run: [Group, Reading][] = [];
  const flush = (): void => {
    if (run.length > 0) notes.push(movedNote(path, run));
    run = [];
  };
  for (const [g, r] of groups) {
    if (r.how !== "moved") flush();
    else run.push([g, r]);
    for (const p of g.lines)
      if (r.how === "moved") out.set(p.line, put(p, r.row, left(r.row), laidText(p, r.row)));
      else if (r.how === "laid") out.set(p.line, own(p, g.row));
      else if (g.under !== null && r.row !== g.row) out.set(p.line, put(p, r.row, 1, newText(p, g.under)));
  }
  flush();
  for (const p of parsed) {
    const o = ops.inserts.get(p.line);
    if (p.kind === "structure" && p.op.verb === "insert" && o !== undefined)
      out.set(p.line, { ...p, op: { ...p.op, after: o.after } });
    if (p.kind !== "range" || rowOf(p) !== null) continue;
    const e = base.entries.get(p.key);
    if (e?.kind === "range") {
      out.set(p.line, own(p, p.area.top));
      continue;
    }
    const [top, bottom] = [movedRows.get(p.area.top) ?? p.area.top, back.laid(p.area.bottom)];
    if (bottom === null || !base.entries.has(formatA1({ ...p.area, top, bottom }, null))) continue;
    // In a file whose rows keep the folder's numbers, an end past an insert is read where it is written (past-inserts.ts).
    if (movedRows.size > 0)
      out.set(p.line, put({ ...p, area: { ...p.area, bottom: p.area.top + bottom - top } }, top, 1, laidText(p, top)));
  }
  return { parsed: parsed.map((p) => out.get(p.line) ?? p), notes, problems, edits };
}
