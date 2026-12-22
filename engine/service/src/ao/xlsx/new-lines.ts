// The lines an `insert` line adds, and the lines that fill them. The lines right under an insert line fill the lines it
// adds, whatever values they carry, for as long as each names them by their new numbers or letters and none that the
// folder could have laid out (a line of its form at its address) names a cell a line before it in the run named: a
// line the folder never shows there, as `B5: 1` after `B4:B5: 2`, is the new line's, and the later line's value is the
// cell's (later-lines.ts). A line there that the folder laid out, word for word, is the new line's too
// when another line of the file names that cell again, the folder's own line for the cell the insert moves; else it is
// that line, and the run ends. A cell line in a block laid out a row a line is never the folder's: it showed that cell in
// its row's line. A changed or new line anywhere else that names only numbers or letters an insert adds is the
// row's laid out there where it stands with that row's words or right under the new row's lines (own-rows.ts); else it
// could mean the new lines or the ones it moves, so no save writes it (either-way.ts says what to write); a range that names a line
// the folder shows besides names lines as laid out, and grows with the lines inserted inside it.
import type { Area } from "@agentic-office/types";
import { blockOf } from "./blocks.ts";
import { anchored, mapped, type Moving } from "./changed.ts";
import { movedTo, problem, same, type Ctx } from "./diff-ctx.ts";
import { onNote } from "./diff-note.ts";
import { eitherWay } from "./either-way.ts";
import type { SheetEdit, Under } from "./edits.ts";
import { ownRows } from "./own-rows.ts";
import type { Insert, Parsed } from "./parse.ts";
import { columnRows } from "./past-inserts.ts";
import { cellKey, noteKey, rowKey, type SheetLayout } from "./sheet.ts";
import { typed, unescaped, writtenPart } from "./text.ts";
import { tooWide } from "./wide-row.ts";

/** The lines an insert line adds, after line `after` as laid out. */
export interface Added extends Under {
  readonly count: number;
  /** The insert line as written. */
  readonly text: string;
  /** Where line `after` is once the file's inserts and deletes are done, or the line kept above it if it goes. */
  readonly at: number;
}

/** A cell's or note's line the folder laid out, right under lines that fill lines an insert adds. */
export interface Stays {
  readonly p: Extract<Parsed, { kind: "cell" | "note" }>;
  readonly a: Added;
}

export interface NewLines {
  /** Each line that fills lines an insert adds, by its line in the file. */
  readonly fills: ReadonlyMap<number, Added>;
  /** Each line that ends such a run as the folder's own, which might have been typed for the new lines. */
  readonly stays: readonly Stays[];
  readonly added: readonly Added[];
  /** The lines that name rows an insert adds and are the folder's rows of those numbers (own-rows.ts). */
  readonly own: ReadonlySet<number>;
  /** A line's new place once the file's inserts and deletes are done. */
  readonly moved: (n: number, axis: Under["axis"]) => number | null;
  /** The file's inserts and deletes, each at the layout. */
  readonly ops: readonly Moving[];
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

/** Whether the folder laid the line out: the layout shows a line of its form at its address that says the same. */
export function laidOut(p: Keyed, base: SheetLayout): boolean {
  if (p.kind === "cell") {
    const e = base.entries.get(p.key);
    return e?.kind === "cell" && same(e.text, p.text);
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

/** An insert line's lines before the save's inserts and deletes place them. */
type Run = Omit<Added, "at">;

interface Runs {
  readonly fills: ReadonlyMap<number, Run>;
  readonly stays: readonly { readonly p: Stays["p"]; readonly a: Run }[];
  readonly added: readonly Run[];
}

/** The file's inserts, and the lines right under each that name the lines it adds. */
function runsOf(parsed: readonly Parsed[], base: SheetLayout, lines: readonly string[]): Runs {
  const lastLine = new Map(parsed.flatMap((p) => (keyed(p) ? [[lineKey(p), p.line] as const] : [])));
  const times = new Map<string, number>();
  for (const p of parsed) if (keyed(p)) times.set(lineKey(p), (times.get(lineKey(p)) ?? 0) + 1);
  const added: Run[] = [];
  const fills = new Map<number, Run>();
  const stays: Runs["stays"][number][] = [];
  let open: Run | null = null;
  let named = new Set<string>();
  let written: Area[] = [];
  for (const p of parsed) {
    if (p.kind === "structure") {
      const o = p.op;
      open = o.verb === "insert" ? { ...o, text: (lines[p.line - 1] ?? "").trim() } : null;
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
    const last = (lastLine.get(key) ?? 0) <= p.line;
    const folders = laidOut(p, base) && times.get(key) === 1;
    // A line over cells the run wrote already is the folder's own line for them, written again, unless the folder's
    // own line for its name still follows it.
    const again =
      base.entries.get(key)?.kind === p.kind &&
      (named.has(key) || (last && cells !== null && written.some((w) => meet(w, cells))));
    if (!inside || again || folders) {
      if (inside && !again && named.size > 0 && (p.kind === "cell" || p.kind === "note"))
        stays.push({ p, a: open });
      open = null;
      continue;
    }
    named.add(key);
    if (cells !== null) written.push(cells);
    fills.set(p.line, open);
  }
  return { fills, stays, added };
}

/**
 * The file's inserts and deletes at the layout: its insert and delete lines, and a delete of each row whose line the
 * file no longer holds, as the save deletes it (diff.ts), a line that fills a new row being none of the row's. A row
 * a delete line deletes too is deleted once.
 */
function opsOf(parsed: readonly Parsed[], base: SheetLayout, fills: Runs["fills"]): Moving[] {
  const kept = new Set(parsed.flatMap((p) => (p.kind === "row" && !fills.has(p.line) ? [p.row] : [])));
  const written = parsed.flatMap((p): Moving[] => {
    if (p.kind !== "structure") return [];
    const o = p.op;
    return [o.verb === "insert" ? { kind: "insert", ...o } : { kind: "delete", ...o }];
  });
  const byLine = (row: number): boolean =>
    written.some((o) => o.kind === "delete" && o.axis === "rows" && o.first <= row && row <= o.last);
  const gone = [...base.entries.values()].flatMap((e): Moving[] =>
    e.kind === "row" && !kept.has(e.row) && !byLine(e.row)
      ? [{ kind: "delete", axis: "rows", first: e.row, last: e.row }]
      : [],
  );
  return [...written, ...gone];
}

/** The file's inserts, the lines right under each that name the lines it adds, and where the save leaves lines. */
export function newLinesOf(
  parsed: readonly Parsed[],
  base: SheetLayout,
  lines: readonly string[],
): NewLines {
  const runs = runsOf(parsed, base, lines);
  const ops = opsOf(parsed, base, runs.fills);
  const moved = (n: number, axis: Under["axis"]): number | null => mapped(n, axis, ops);
  const placed = new Map(runs.added.map((r) => [r, { ...r, at: anchored(r.after, r.axis, ops) }]));
  const at = (r: Run): Added => placed.get(r) ?? { ...r, at: r.after };
  return {
    fills: new Map([...runs.fills].map(([line, r]) => [line, at(r)])),
    stays: runs.stays.map((s) => ({ p: s.p, a: at(s.a) })),
    added: runs.added.map(at),
    own: ownRows(parsed, base, runs.fills),
    moved,
    ops,
  };
}

/**
 * A changed or new line away from an insert line that names only lines it adds, by their numbers as laid out or as the
 * save leaves them: which lines it means cannot be told, so it is not written, and the folder shows its lines anew.
 * False when it names none, or a line the folder shows besides: then it names lines as laid out.
 */
export function namesAdded(c: Ctx, nl: NewLines, p: Parsed, text: string): boolean {
  if (!keyed(p) || laidOut(p, c.base) || nl.own.has(p.line)) return false;
  for (const a of nl.added) {
    const span = spanOf(p, a.axis);
    for (const first of new Set([a.after, a.at])) {
      if (span === null || span[0] <= first || span[1] > first + a.count) continue;
      const n = span[0];
      const old = nl.moved(n, a.axis);
      if (old === null) continue;
      const why = eitherWay(p, a, [n, a.at + n - first, old], nl.ops, c.sheet);
      c.problems.push({ file: c.path, line: p.line, text: text.trim(), why, anew: true });
      return true;
    }
  }
  return false;
}

/**
 * What the receipt says of a line `stays` holds: the save read it as the folder's own line for its cell, as it cannot
 * be told from that line typed in its place for the new lines, and the line that gives the new lines the value.
 */
export function stayNote(path: string, s: Stays, nl: NewLines): string {
  const { p, a } = s;
  const [row, col] = [nl.moved(p.row, "rows"), nl.moved(p.col, "cols")];
  const at = cellKey(p.row, p.col);
  const to = row === null || col === null ? "" : `, which this save moves to ${cellKey(row, col)}`;
  const what = a.axis === "rows" ? "row" : "column";
  const line = p.kind === "note" ? `note on ${at}: ${p.text}` : `${at}: ${p.text.trim()}`;
  return `${path} line ${p.line}, ${line}, is read as the folder's own line for ${at}${to}, not as the new ${what}'s ${at}: to fill that, write a line for it under the insert line, above this one`;
}

type NewSet = Extract<SheetEdit, { kind: "set" }>;

/** A new line's cell set to what its line types; an empty cell or a `→` one is left to what fills the line. */
function setNew(c: Ctx, p: Parsed, at: string, text: string, under: Under, down?: NewSet["down"]): void {
  if (text === "" || text.startsWith("→")) return;
  const t = typed(text, at);
  // The folder keeps no line for it where its insert is not made: the receipt quotes it whole.
  if (t.kind === "problem") {
    c.problems.push({ file: c.path, line: p.line, text: `${at}: ${text}`, why: t.why, whole: true });
    return;
  }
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
    ...(down === undefined ? {} : { down }),
  });
}

/**
 * Each cell of a range line over new lines: its formula moved to the cell, or its value. A line down a new column
 * takes in the rows the save inserts among its own.
 */
function rangeNew(c: Ctx, line: Extract<Parsed, { kind: "range" }>, under: Under, nl: NewLines): void {
  const { p, news } = under.axis === "cols" ? columnRows(c, line) : { p: line, news: [] };
  const text = writtenPart(p.text);
  const area: Area = p.area;
  const formula = text.startsWith("=");
  const on = (at: string): string => (formula ? movedTo(unescaped(text), area, at) : text);
  // With rows put in among its own the line goes down from its first cell, so that a formula which reads the row
  // above it reads the new one.
  const whole = formula && news.length > 0 && nl.moved(area.top, "rows") !== null;
  const down = (col: number): NewSet["down"] => {
    const at = cellKey(area.top, col);
    return whole ? { line: line.key, at, formula: on(at) } : undefined;
  };
  for (let row = area.top; row <= area.bottom; row++)
    for (let col = area.left; col <= area.right; col++) {
      const at = cellKey(row, col);
      setNew(c, p, at, on(at), under, down(col));
    }
  for (const { ins, count } of news)
    for (let k = 1; k <= count; k++)
      for (let col = area.left; col <= area.right; col++) {
        const at = cellKey(ins.after + k, col);
        setNew(c, p, at, on(at), { ...under, row: ins.after }, down(col));
      }
}

/** A new line's key, apart from the key of the cell the folder shows at that address. */
export const newKey = (a: Under, key: string): string =>
  `new ${a.axis} ${a.after}${a.row === undefined ? "" : ` row ${a.row}`} ${key}`;

/**
 * What the receipt says of a cell or range line under an insert line that writes nothing, empty or a `→` and what it
 * shows: its cells keep what the insert puts in them, as a row line's empty cells do, and the line has a word.
 */
function leftNote(c: Ctx, p: Extract<Parsed, { kind: "cell" | "range" }>, a: Under): void {
  const text = writtenPart(p.text).trim();
  if (text !== "" && !text.startsWith("→")) return;
  const one = p.kind === "cell";
  const whose = a.axis === "rows" ? `new row${one ? "'s" : "s'"}` : `new column${one ? "'s" : "s'"}`;
  const what =
    a.axis === "rows"
      ? "its column's formula where the column holds one"
      : "the header or formula its insert line gives";
  c.notes.push(
    `${c.path} line ${p.line}, ${`${p.key}: ${p.text.trim()}`.trim()}, writes nothing: the ${whose} ${p.key} ${one ? "holds" : "hold"} what the insert puts there, ${what}`,
  );
}

/** A line that fills lines an insert adds, as the edits that write them once the insert has made them. */
export function onNewLine(c: Ctx, p: Keyed, a: Added, nl: NewLines): void {
  const under: Under = { axis: a.axis, after: a.after };
  if (p.kind === "cell" || p.kind === "range") leftNote(c, p, under);
  if (p.kind === "cell") return setNew(c, p, p.key, p.text, under);
  if (p.kind === "range") return rangeNew(c, p, under, nl);
  if (p.kind === "note") return onNote(c, p, { under, at: cellKey(p.row, p.col) });
  if (tooWide(c, p, a.after)) return;
  const left = rowLeft(c.base, a, p.row);
  p.cells.forEach((cell, k) => setNew(c, p, cellKey(p.row, left + k), cell, under));
}
