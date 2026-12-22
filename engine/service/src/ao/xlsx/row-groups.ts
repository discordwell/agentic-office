// A sheet file's lines a row at a time: the consecutive lines that name cells of one row, a new group where a line
// names a cell its group has named, as the lines of a new row and those of the row it pushes down stand one above the
// other. Each group says which insert line it stands under, and how many words it shares with a row laid out.
import type { Area } from "@agentic-office/types";
import type { Moving } from "./changed.ts";
import { movedTo, rowCellText, same, within } from "./diff-ctx.ts";
import type { Keyed } from "./new-lines.ts";
import type { Parsed } from "./parse.ts";
import { besideAt, cellKey, noteKey, rowKey, type SheetLayout } from "./sheet.ts";
import { formulaPart, unescaped, writtenPart } from "./text.ts";

/** A line that names cells of one row. */
export type RowLine = Keyed;

export interface Group {
  readonly row: number;
  readonly lines: RowLine[];
  /** The insert line the group follows with nothing but such groups and blank lines between, or null. */
  readonly under: Insert | null;
}

/** An insert line's rows, as the file writes them. */
export type Insert = Extract<Moving, { kind: "insert" }>;

/** Each insert line's rows as the file numbers them, by its line. */
export const insertsOf = (parsed: readonly Parsed[]): ReadonlyMap<number, Insert> =>
  new Map(
    parsed.flatMap((p) =>
      p.kind === "structure" && p.op.verb === "insert" && p.op.axis === "rows"
        ? [[p.line, { kind: "insert", axis: "rows", after: p.op.after, count: p.op.count }] as const]
        : [],
    ),
  );

const oneRow = (a: Area): boolean => a.top === a.bottom;

/** The row a line names, where it names cells of one row only. */
export function rowOf(p: Parsed): number | null {
  if (p.kind === "cell" || p.kind === "row" || p.kind === "note") return p.row;
  return p.kind === "range" && oneRow(p.area) ? p.area.top : null;
}

/** The cells and the notes a row's line gives a word in, and a row line its row. */
const keysOf = (base: SheetLayout, p: RowLine): string[] => [
  ...(p.kind === "row" ? [rowKey(p.row)] : p.kind === "note" ? [noteKey(p)] : [p.key]),
  ...wordsOf(base, p, rowOf(p) ?? 0).map(([col]) => cellKey(rowOf(p) ?? 0, col)),
];

/** The file's groups, in its order; `inserts` holds each insert line's rows by its line. */
export function groupsOf(
  parsed: readonly Parsed[],
  base: SheetLayout,
  inserts: ReadonlyMap<number, Insert>,
): Group[] {
  const out: Group[] = [];
  let [under, open, keys]: [Insert | null, Group | null, Set<string>] = [null, null, new Set()];
  let added = false;
  for (const p of parsed) {
    // A note under a `+ |` line is that new row's, which has no number in the file.
    if (added && p.kind === "note") continue;
    added = p.kind === "new_row";
    const row = rowOf(p);
    if (row === null) {
      // A range line down a column stands among the lines of the rows it starts at.
      if (p.kind === "blank" || p.kind === "range") continue;
      [under, open] = [inserts.get(p.line) ?? null, null];
      continue;
    }
    const line = p as RowLine;
    const named = keysOf(base, line);
    if (open === null || open.row !== row || named.some((k) => keys.has(k))) {
      open = { row, lines: [], under };
      out.push(open);
      keys = new Set();
    }
    open.lines.push(line);
    for (const k of named) keys.add(k);
  }
  return out;
}

/** What the layout shows in each cell, "" for none: its line's text, its row's, or its range line's formula there. */
export type Words = (row: number, col: number) => string;

export function layoutWords(base: SheetLayout): Words {
  const ranges = [...base.entries.values()].flatMap((e) => (e.kind === "range" ? [e] : []));
  return (row, col) => {
    const at = cellKey(row, col);
    const e = base.entries.get(at);
    if (e?.kind === "cell") return e.text;
    const t = rowCellText(base, row, col) ?? "";
    if (t !== "" && !t.startsWith("→")) return t;
    const r = ranges.find((x) => within({ top: row, bottom: row, left: col, right: col }, x.area));
    return r === undefined ? t : movedTo(unescaped(r.formula), r.area, at);
  };
}

/** A formula, with its `=`, as other rows give it; null when it cannot be read there. */
export type Reads = (formula: string) => string | null;

/** Whether a line's word is the layout's, a formula of the layout read as `now` gives it. */
export function sameWord(written: string, laid: string, now: Reads | null): boolean {
  if (now === null || !laid.startsWith("=")) return same(written, laid);
  const f = now(formulaPart(laid).slice(1));
  return f !== null && same(formulaPart(written), `=${f}`);
}

/** The cells a row's line gives a word in, by column, an empty cell and a `→` value none. */
export function wordsOf(base: SheetLayout, p: RowLine, row: number): readonly (readonly [number, string])[] {
  const word = (t: string): boolean => t !== "" && !t.startsWith("→");
  if (p.kind === "cell") return word(p.text) ? [[p.col, p.text]] : [];
  if (p.kind === "range") return word(writtenPart(p.text)) ? [[p.area.left, p.text]] : [];
  if (p.kind === "note") return [];
  const e = base.entries.get(rowKey(row));
  const left = e?.kind === "row" ? e.left : 1;
  return p.cells.flatMap((t, k) => (word(t) ? [[left + k, t] as const] : []));
}

/** How many words of the group the layout shows in row `row`, each formula there read as `now` gives it. */
export function shared(base: SheetLayout, at: Words, g: Group, row: number, now: Reads | null): number {
  let n = 0;
  for (const p of g.lines) {
    if (p.kind === "note") {
      const e = base.entries.get(noteKey({ ...p, row }));
      if (e?.kind === "note" && e.text.trim() === p.text) n++;
    } else for (const [col, t] of wordsOf(base, p, row)) if (sameWord(t, at(row, col), now)) n++;
  }
  return n;
}

/** How many words the group gives. */
export const words = (base: SheetLayout, g: Group): number =>
  g.lines.reduce((n, p) => n + (p.kind === "note" ? 1 : wordsOf(base, p, g.row).length), 0);

/** A line as the receipt quotes it. */
export const quoted = (p: Parsed): string =>
  p.kind === "row"
    ? `${p.row} | ${p.cells.join(" | ")}`
    : p.kind === "note"
      ? `${besideAt(p, cellKey(p.row, p.col))}: ${p.text}`
      : p.kind === "cell" || p.kind === "range"
        ? `${p.key}: ${p.text.trim()}`
        : "";
