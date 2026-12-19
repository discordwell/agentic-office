// The lines an `insert` line adds, and the lines that fill them. The lines right under an insert line fill the lines it
// adds for as long as each names them by their new numbers or letters and none names a cell a line before it in the
// run named: a line there that the folder held at that address is the new line's too when a line further down names
// that cell again, the folder's own line for the cell the insert moves; else it is that line, and the run ends. A
// changed or new line anywhere else that names a number or letter an insert adds could mean the new line or the one it
// moves, so no save writes it.
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
import { mapped, type Moving } from "./changed.ts";
import { arrowHolds, movedTo, problem, rowCellText, same, type Ctx } from "./diff-ctx.ts";
import { onNote } from "./diff-note.ts";
import type { Under } from "./edits.ts";
import type { Insert, Parsed } from "./parse.ts";
import { cellKey, noteKey, rowKey, type SheetLayout } from "./sheet.ts";
import { typed, unescaped, writtenPart } from "./text.ts";

/** The lines an insert line adds, after line `after` as laid out. */
export interface Added extends Under {
  readonly count: number;
  /** The insert line as written. */
  readonly text: string;
  /** Where line `after` is once the file's inserts and deletes are done. */
  readonly at: number;
}

export interface NewLines {
  /** Each line that fills lines an insert adds, by its line in the file. */
  readonly fills: ReadonlyMap<number, Added>;
  readonly added: readonly Added[];
  /** A line's new place once the file's inserts and deletes are done. */
  readonly moved: (n: number, axis: Under["axis"]) => number | null;
}

export type Keyed = Extract<Parsed, { kind: "cell" | "range" | "row" | "note" }>;

export const keyed = (p: Parsed): p is Keyed =>
  p.kind === "cell" || p.kind === "range" || p.kind === "row" || p.kind === "note";

/** The lines a line names along an axis, first and last; a row line names no column. */
function spanOf(p: Keyed, axis: Under["axis"]): readonly [number, number] | null {
  if (p.kind === "range")
    return axis === "rows" ? [p.area.top, p.area.bottom] : [p.area.left, p.area.right];
  if (p.kind === "row") return axis === "rows" ? [p.row, p.row] : null;
  return axis === "rows" ? [p.row, p.row] : [p.col, p.col];
}

/** Whether the folder held the line: it asks for nothing the layout does not show at its address. */
function held(p: Keyed, base: SheetLayout): boolean {
  if (p.kind === "cell") {
    const e = base.entries.get(p.key);
    const before =
      e?.kind === "cell"
        ? e.text
        : (rowCellText(base, p.row, p.col) ?? arrowHolds(base, p.key) ?? "");
    return same(before, p.text);
  }
  if (p.kind === "range") {
    const e = base.entries.get(p.key);
    return e?.kind === "range" && same(e.formula, p.text);
  }
  if (p.kind === "row") {
    const e = base.entries.get(rowKey(p.row));
    if (e?.kind !== "row") return false;
    const n = Math.max(e.cells.length, p.cells.length);
    return Array.from({ length: n }, (_, k) => k).every((k) =>
      same(e.cells[k] ?? "", p.cells[k] ?? ""),
    );
  }
  const e = base.entries.get(noteKey(p.row, p.col));
  return e?.kind === "note" && e.text.trim() === p.text;
}

/** The cell, range, row or note a line names, as the save tells two lines for one apart. */
export const lineKey = (p: Keyed): string =>
  p.kind === "cell" || p.kind === "range"
    ? p.key
    : p.kind === "row"
      ? rowKey(p.row)
      : noteKey(p.row, p.col);

/** The left column of a new row line's cells: its block's, the block the row goes in or the one at its number. */
const rowLeft = (base: SheetLayout, a: Under, row: number): number =>
  (blockOf(base.blocks, a.after) ?? blockOf(base.blocks, row))?.left ?? 1;

/** The cells a line over new lines writes, a row line's from its block's left column; a note writes none. */
function cellsOf(p: Keyed, base: SheetLayout, a: Under): Area | null {
  if (p.kind === "note") return null;
  if (p.kind === "range") return p.area;
  if (p.kind === "cell") return { top: p.row, bottom: p.row, left: p.col, right: p.col };
  const left = rowLeft(base, a, p.row);
  return { top: p.row, bottom: p.row, left, right: left + Math.max(1, p.cells.length) - 1 };
}

const meet = (a: Area, b: Area): boolean =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

/** The file's inserts, and the lines right under each that name the lines it adds. */
export function newLinesOf(
  parsed: readonly Parsed[],
  base: SheetLayout,
  lines: readonly string[],
): NewLines {
  const ops: Moving[] = parsed.flatMap((p): Moving[] => {
    if (p.kind !== "structure") return [];
    const o = p.op;
    return [o.verb === "insert" ? { kind: "insert", ...o } : { kind: "delete", ...o }];
  });
  const moved = (n: number, axis: Under["axis"]): number | null => mapped(n, axis, ops);
  const lastLine = new Map(parsed.flatMap((p) => (keyed(p) ? [[lineKey(p), p.line] as const] : [])));
  const added: Added[] = [];
  const fills = new Map<number, Added>();
  let open: Added | null = null;
  let named = new Set<string>();
  let written: Area[] = [];
  for (const p of parsed) {
    if (p.kind === "structure") {
      const o = p.op;
      const text = (lines[p.line - 1] ?? "").trim();
      open = o.verb === "insert" ? { ...o, text, at: moved(o.after, o.axis) ?? o.after } : null;
      if (open !== null) added.push(open);
      [named, written] = [new Set(), []];
      continue;
    }
    if (p.kind === "blank" || open === null || !keyed(p)) {
      if (p.kind !== "blank") open = null;
      continue;
    }
    const span = spanOf(p, open.axis);
    const [key, cells] = [lineKey(p), cellsOf(p, base, open)];
    const inside = span !== null && span[0] > open.after && span[1] <= open.after + open.count;
    const folders = held(p, base) && (lastLine.get(key) ?? 0) <= p.line;
    const again = named.has(key) || (cells !== null && written.some((w) => meet(w, cells)));
    if (!inside || again || folders) {
      open = null;
      continue;
    }
    named.add(key);
    if (cells !== null) written.push(cells);
    fills.set(p.line, open);
  }
  return { fills, added, moved };
}

/** A line as the folder will show it with its address on `axis` moved by `by`. */
function lineAt(p: Keyed, axis: Under["axis"], by: number): string {
  const [down, right] = axis === "rows" ? [by, 0] : [0, by];
  if (p.kind === "row") return `${p.row + down} | ${p.cells.join(" | ")}`;
  if (p.kind === "note") return `note on ${cellKey(p.row + down, p.col + right)}: ${p.text}`;
  if (p.kind === "cell") return `${cellKey(p.row + down, p.col + right)}: ${p.text}`;
  const { top, bottom, left, right: last } = p.area;
  const area = { top: top + down, bottom: bottom + down, left: left + right, right: last + right };
  return `${formatA1(area, null)}: ${p.text}`;
}

/** Why a line that names line `n`, which insert `a` adds and which the folder shows, is not written. */
function eitherWay(p: Keyed, a: Added, n: number, fresh: number, old: number): string {
  const [what, name] =
    a.axis === "rows" ? ["row", String] : ["column", (x: number) => columnLetters(x)];
  const one = a.count === 1 ? "the" : "a";
  const [mine, theirs] = [lineAt(p, a.axis, fresh - n), lineAt(p, a.axis, old - n)];
  return `${what} ${name(n)} is both ${one} ${what} \`${a.text}\` adds and the ${what} laid out as ${name(n)}, which it moves to ${name(old)}, so it is not written and the folder shows them anew: write \`${mine}\` for the new ${what}, or \`${theirs}\` for the ${what} that was ${name(n)}`;
}

/**
 * A changed or new line away from an insert line that names a line it adds, by its number as laid out or as the save
 * leaves it: which line it means cannot be told, so it is not written, and the folder shows its lines anew. False when
 * it names none.
 */
export function namesAdded(c: Ctx, nl: NewLines, p: Parsed, text: string): boolean {
  if (!keyed(p) || held(p, c.base)) return false;
  for (const a of nl.added) {
    const span = spanOf(p, a.axis);
    for (const first of new Set([a.after, a.at])) {
      if (span === null || span[0] > first + a.count || span[1] <= first) continue;
      const n = Math.max(span[0], first + 1);
      const old = nl.moved(n, a.axis);
      if (old === null) continue;
      const why = eitherWay(p, a, n, a.at + n - first, old);
      c.problems.push({ file: c.path, line: p.line, text: text.trim(), why, anew: true });
      return true;
    }
  }
  return false;
}

/** A new line's cell set to what its line types; an empty cell or a `→` one is left to what fills the line. */
function setNew(c: Ctx, p: Parsed, at: string, text: string, under: Under): void {
  if (text === "" || text.startsWith("→")) return;
  const t = typed(text);
  if (t.kind === "problem") return problem(c, p, `${at}: ${text}`, t.why);
  const value = t.value;
  c.edits.push({
    kind: "set",
    sheet: c.sheet,
    at,
    value,
    expect: null,
    departure: !(typeof value === "string" && value.startsWith("=")),
    from: { file: c.path, lines: [p.line], before: "", after: text },
    under,
  });
}

/** Each cell of a range line over new lines: its formula moved to the cell, or its value. */
function rangeNew(c: Ctx, p: Extract<Parsed, { kind: "range" }>, under: Under): void {
  const text = writtenPart(p.text);
  const area: Area = p.area;
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const at = cellKey(row, col);
      const cell = text.startsWith("=") ? movedTo(unescaped(text), area, at) : text;
      setNew(c, p, at, cell, under);
    }
}

/** A new line's key, apart from the key of the cell the folder shows at that address. */
export const newKey = (a: Under, key: string): string => `new ${a.axis} ${a.after} ${key}`;

/** A line that fills lines an insert adds, as the edits that write them once the insert has made them. */
export function onNewLine(c: Ctx, p: Keyed, a: Added): void {
  const under: Under = { axis: a.axis, after: a.after };
  if (p.kind === "cell") return setNew(c, p, p.key, p.text, under);
  if (p.kind === "range") return rangeNew(c, p, under);
  if (p.kind === "note") return onNote(c, p, { under, at: cellKey(p.row, p.col) });
  const left = rowLeft(c.base, a, p.row);
  p.cells.forEach((cell, k) => setNew(c, p, cellKey(p.row, left + k), cell, under));
}
