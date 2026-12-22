// Lists typed side by side. A row line is known by its sheet row alone, as the folder shows a whole row on one line; a
// writer who fills a sheet gives each list a heading and rows of its own, `## A1:B4: a row a line` over rows 1 to 4 and
// `## D1:E4: a row a line` over rows 1 to 4 again. The rows under a heading of other columns than those a line of their
// number is read from are cells of the columns it names, each read as a line of that cell, and a `+ |` line under the
// last of them is the list's next row. A list that says something else of a cell another line of the file writes is not
// written at all, so no line of it is read in the other's place.
import { columnLetters, formatA1 } from "@agentic-office/types";
import { same, within } from "./diff-ctx.ts";
import { laidOut, newLinesOf } from "./new-lines.ts";
import { rowLines } from "./own-values.ts";
import { headedRows, headingArea, type Headed, type Parsed } from "./parse.ts";
import { lineLeft, type RowsRead } from "./row-below.ts";
import { cellKey, emptyLayout, type SheetLayout } from "./sheet.ts";
import { wideSaid } from "./wide-row.ts";

type Typed = Extract<Parsed, { kind: "row" | "new_row" }>;
type Cell = Extract<Parsed, { kind: "cell" }>;

/** A line of a list typed beside another's rows: the sheet row it is, and the heading it stands under. */
export interface BesideLine {
  readonly p: Typed;
  readonly row: number;
  readonly head: Headed;
}

/** The line as the folder keeps it, a `+ |` line with its sheet row; `lines` are the file's. */
export const besideText = ({ p, row }: BesideLine, lines: readonly string[]): string =>
  p.kind === "row" ? (lines[p.line - 1] ?? "") : `${row} | ${p.cells.join(" | ")}`;

/** Lines of such a list that no save writes, all for one reason. */
export interface Unwritten {
  readonly lines: readonly BesideLine[];
  readonly why: string;
}

export interface ListsBeside {
  /** The file's lines, those of the lists typed beside another's rows read as lines of their cells. */
  readonly parsed: readonly Parsed[];
  readonly refused: readonly Unwritten[];
}

type Row = Extract<Parsed, { kind: "row" }>;

/** The rows typed under one heading: `beside` where its columns are others than its rows' own lines are read from. */
interface Group {
  readonly head: Headed;
  readonly beside: boolean;
  readonly lines: BesideLine[];
}

/** The line a row's number is read by, the column it starts at, and the heading it stands under. */
interface Home {
  readonly p: Row;
  readonly left: number;
  readonly head: Headed | null;
}

/** The lists of the file whose rows another line names already, or the folder shows in other columns. */
function groupsOf(
  parsed: readonly Parsed[],
  base: SheetLayout,
  at: RowsRead,
  fills: ReadonlyMap<number, unknown>,
): { readonly groups: readonly Group[]; readonly homes: ReadonlyMap<number, Home> } {
  const homes = new Map<number, Home>();
  const groups: Group[] = [];
  const rows = parsed.flatMap((p) => (p.kind === "row" && !fills.has(p.line) ? [p.row] : []));
  const times = Map.groupBy(rows, (row) => row);
  const moves = parsed.some((p) => p.kind === "structure");
  let [head, last, open]: [Headed | null, number, Group | null] = [null, 0, null];
  const added = (to: Group | null, p: Typed, row: number, under: Headed, beside: boolean): Group => {
    const g = to?.beside === beside ? to : { head: under, beside, lines: [] };
    if (g !== to) groups.push(g);
    g.lines.push({ p, row, head: under });
    return g;
  };
  for (const p of parsed) {
    const area = headingArea(p);
    if (area !== null) [head, last, open] = [area, area.bottom, null];
    // The rows under an insert or a delete line are numbered by it, not by the heading above it.
    else if (p.kind === "structure") [head, open] = [null, null];
    else if (p.kind === "new_row" && open !== null)
      open = added(open, p, (open.lines.at(-1)?.row ?? 0) + 1, open.head, open.beside);
    if (p.kind !== "row" || fills.has(p.line)) continue;
    const own = head !== null && p.row >= head.top && p.row <= last + 1 ? head : null;
    if (own !== null) last = Math.max(last, p.row);
    const [left, home] = [lineLeft(at, p.row), homes.get(p.row)];
    // With no other line of the row, the folder's own line under a heading of older columns stays that row's.
    const alone = (times.get(p.row)?.length ?? 0) < 2;
    const beside = own !== null && own.left !== left && (!alone || (!moves && !laidOut(p, base)));
    if (own !== null && (beside || (home !== undefined && home.head !== own && !moves)))
      open = added(open, p, p.row, own, beside);
    else {
      open = null;
      if (home === undefined) homes.set(p.row, { p, left, head: own });
    }
  }
  return { groups, homes };
}

/** What a line of the file gives a cell, and that line's number. */
interface Given {
  readonly text: string;
  readonly line: number;
  readonly col: number;
}

/** Each cell a line writes: its own line first, then its row's; an empty cell of a row line writes nothing. */
function givenBy(parsed: readonly Parsed[], homes: ReadonlyMap<number, Home>, fills: ReadonlyMap<number, unknown>): Map<string, Given> {
  const out = new Map<string, Given>();
  const put = (key: string, g: Given): void => void (out.has(key) || out.set(key, g));
  for (const p of parsed)
    if (p.kind === "cell" && !fills.has(p.line)) put(p.key, { text: p.text, line: p.line, col: p.col });
  for (const [row, { p, left }] of homes)
    p.cells.forEach((text, k) => {
      if (text !== "") put(cellKey(row, left + k), { text, line: p.line, col: left + k });
    });
  return out;
}

/** The cells of a list's line that hold something, but a `→` one, which a range line fills. */
const cellsOf = ({ p, row, head }: BesideLine, covered: (row: number, col: number) => boolean): Cell[] =>
  p.cells.flatMap((text, k): Cell[] => {
    const col = head.left + k;
    if (text === "" || (text.startsWith("→") && covered(row, col))) return [];
    return [{ kind: "cell", line: p.line, key: cellKey(row, col), row, col, text, of: head }];
  });

/** Whether a line runs past its list's columns, where no heading names the next one and no formula alone stands there. */
function runsOver({ head, lines }: Group, { p, row }: BesideLine): boolean {
  const [width, top] = [head.right - head.left + 1, head.header ?? head.top];
  const past = p.cells.slice(width).filter((t) => t !== "");
  if (past.length === 0 || row === top) return false;
  if ((lines.find((l) => l.row === top)?.p.cells.length ?? 0) >= p.cells.length) return false;
  return past.some((t) => !t.startsWith("=")) || (p.cells[width - 1] ?? "").startsWith("=");
}

const linesSaid = (lines: readonly BesideLine[]): string => {
  const [a, z] = [lines[0]?.p.line ?? 0, lines.at(-1)?.p.line ?? 0];
  return a === z ? "it is" : `lines ${a} to ${z} are`;
};

/** Why a list is not written: the first cell another line of the file gives other words, and a heading that is free. */
function clashWhy({ head, lines }: Group, cell: Cell, was: Given, given: ReadonlyMap<string, Given>): string {
  const rows = new Set(lines.map((l) => l.row));
  const right = [...given].reduce((far, [key, g]) => (rows.has(Number(/\d+$/u.exec(key)?.[0])) ? Math.max(far, g.col) : far), head.right);
  const free = { ...head, left: right + 2, right: right + 2 + head.right - head.left };
  return `${linesSaid(lines)} not written, as line ${was.line} gives ${cell.key} "${was.text}" and line ${cell.line} "${cell.text}": write a cell on one line alone; a list beside that one takes a heading of columns no other line writes, as \`## ${formatA1(free, null)}: a row a line\``;
}

const fillsIn = (parsed: readonly Parsed[], base: SheetLayout): ReadonlyMap<number, unknown> =>
  parsed.some((p) => p.kind === "structure") ? newLinesOf(parsed, base, []).fills : new Map();

const rowsRead = (parsed: readonly Parsed[], base: SheetLayout, fills: ReadonlyMap<number, unknown>): RowsRead => ({
  base,
  rows: rowLines(parsed, fills),
  under: headedRows(parsed),
  aboveRun: new Map(),
});

/** The column a row line of the file starts at, by its row. */
export function leftsOf(parsed: readonly Parsed[], base: SheetLayout = emptyLayout("")): (row: number) => number {
  const at = rowsRead(parsed, base, fillsIn(parsed, base));
  return (row) => lineLeft(at, row);
}

/**
 * The lines of a sheet's file with each list typed beside another's rows read as the cells of the columns its heading
 * names, right after the line of the row they are in, and the lists no save writes. `base` is the sheet as the folder
 * showed it; none for one the save makes.
 */
export function listsBeside(parsed: readonly Parsed[], base: SheetLayout = emptyLayout("")): ListsBeside {
  if (!parsed.some((p) => headingArea(p) !== null)) return { parsed, refused: [] };
  const fills = fillsIn(parsed, base);
  const { groups, homes } = groupsOf(parsed, base, rowsRead(parsed, base, fills), fills);
  if (groups.length === 0) return { parsed, refused: [] };
  const ranges = parsed.flatMap((p) => (p.kind === "range" ? [p.area] : []));
  const covered = (row: number, col: number): boolean =>
    ranges.some((a) => within({ top: row, bottom: row, left: col, right: col }, a));
  const given = givenBy(parsed, homes, fills);
  const refused: Unwritten[] = [];
  const read = new Set<Parsed>();
  // The cells of each such row, by the line they are read after: its number's own, or the one they stand on.
  const cells = new Map<Parsed, Cell[]>();
  for (const g of groups) {
    const lines = g.lines.map((l) => ({ l, wide: g.beside && runsOver(g, l), cells: cellsOf(l, covered) }));
    const mine = new Map<string, Given>();
    let clash: { readonly cell: Cell; readonly was: Given } | null = null;
    for (const cell of lines.flatMap((x) => (x.wide ? [] : x.cells))) {
      const was = mine.get(cell.key) ?? given.get(cell.key);
      if (was === undefined) mine.set(cell.key, { text: cell.text, line: cell.line, col: cell.col });
      else if (!same(was.text, cell.text)) clash ??= { cell, was };
    }
    if (clash !== null) refused.push({ lines: g.lines, why: clashWhy(g, clash.cell, clash.was, given) });
    // Lines that say again what the first ones say are refused each as a second line of its row (diff.ts).
    else if (!g.beside) continue;
    for (const { l, wide, cells: own } of lines) {
      read.add(l.p);
      if (clash !== null) continue;
      if (wide) refused.push({ lines: [l], why: wideSaid(g.head, l.p.cells, l.row) });
      const after = homes.get(l.row)?.p ?? l.p;
      const fresh = wide ? [] : own.filter((c) => mine.get(c.key)?.line === c.line);
      cells.set(after, [...(cells.get(after) ?? []), ...fresh]);
    }
    if (clash === null) for (const [key, x] of mine) given.set(key, x);
  }
  return { parsed: parsed.flatMap((p) => [...(read.has(p) ? [] : [p]), ...(cells.get(p) ?? [])]), refused };
}
