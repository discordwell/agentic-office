// Cells typed side by side on one cell's line, `A2: Jan | 10 | 200`, on a range's, `A2:C2: Jan | 10 | 200`, or on a line
// of bars with no row, `| Jan | 10 | 200 |`, put in the folder's file as its row's line, `2 | Jan | 10 | 200`: where the
// file holds that row's line, in it, its other cells as they are. A row line cannot say cells left of its first
// column, nor rows an insert line of the file moves: those stand a cell a line. Every step of the save then reads one
// text. A range of another size than its cells is left for the diff, which refuses it (`partsMisfit`).
import { columnLetters, formatA1, parseA1, type Area } from "@agentic-office/types";
import { barParts, barsKept, partAddress } from "./bars.ts";
import { blockOf } from "./blocks.ts";
import { headingArea, parseSheet, rowCells, type Headed } from "./parse.ts";
import { rowNumbers } from "./row-numbers.ts";
import { runsOf, spanName } from "./line-spans.ts";
import { laidOut } from "./new-lines.ts";
import { cellKey, rowKey, type SheetLayout } from "./sheet.ts";
import { formulaPart, unescaped } from "./text.ts";

interface CellText {
  readonly row: number;
  readonly col: number;
  readonly text: string;
}
/** A line's cells, and the lines of its own that a range after a bar is. */
interface Asked {
  readonly cells: readonly CellText[];
  readonly lines: readonly string[];
}

const HEAD = /^\s*([A-Za-z]{1,3}\d{1,7})(?::([A-Za-z]{1,3}\d{1,7}))?(?::(?= |$)| ?(?=\|))(.*)$/u;
const BARE = /^\s*(?:\|.*|[^|]*[\p{L}\p{N}][^|]* \| .*)$/u;
const RULE = /^\s*\|?(?:\s*:?-{2,}:?\s*\|?)+\s*$/u;

const areaOf = (from: string, to: string | null): Area | null => {
  const p = parseA1((to === null ? from : `${from}:${to}`).toUpperCase());
  return p.ok ? p.range : null;
};

/** Where each of `n` texts typed on a range goes: along its one row, or down its one column; null where they do not fit. */
function placesIn(a: Area, n: number): { readonly row: number; readonly col: number }[] | null {
  const [wide, tall] = [a.right - a.left + 1, a.bottom - a.top + 1];
  if (tall === 1 && n === wide) return Array.from({ length: n }, (_, k) => ({ row: a.top, col: a.left + k }));
  return wide === 1 && n === tall ? Array.from({ length: n }, (_, k) => ({ row: a.top + k, col: a.left })) : null;
}

/** The parts typed on a range, null where it has none: the folder's own `=B2*2 → 4 | 6` gives values, not cells. */
function partsOn(text: string): string[] | null {
  const parts = barParts(text);
  if (parts === null || !text.trim().startsWith("=")) return parts;
  return barParts(formulaPart(text.trim())) !== null || parts.slice(1).some((p) => p.startsWith("=")) ? parts : null;
}

/** The cells a cell's or a range's line holds between bars; null for a line that holds none, or that no save can place. */
function askedBy(line: string): Asked | null {
  const m = HEAD.exec(line);
  const [from = "", to, text = ""] = m === null ? [] : [m[1], m[2] ?? null, m[3]];
  const area = m === null ? null : areaOf(from, to ?? null);
  const parts = area === null ? null : to == null ? barParts(text) : partsOn(text);
  if (area === null || parts === null || parts.length === 0) return null;
  if (to != null) {
    const at = placesIn(area, parts.length);
    return at === null ? null : { cells: at.map((x, k) => ({ ...x, text: parts[k] ?? "" })), lines: [] };
  }
  const [cells, lines]: [CellText[], string[]] = [[], []];
  let [row, col] = [area.top, area.left];
  for (const part of parts) {
    const own = partAddress(part);
    const at = own === null ? null : areaOf(own.from, null);
    if (own !== null && own.to !== null) lines.push(part);
    else {
      if (at !== null) [row, col] = [at.top, at.left];
      cells.push({ row, col, text: own?.text ?? part });
      col++;
    }
  }
  return { cells, lines };
}

/** Why a range's line whose bars part it into another number of cells is not written, and what to write; else null. */
export function partsMisfit(text: string, a: Area): string | null {
  const parts = partsOn(text);
  if (parts === null || placesIn(a, parts.length) !== null) return null;
  const [wide, tall] = [a.right - a.left + 1, a.bottom - a.top + 1];
  const first = cellKey(a.top, a.left);
  const [side, one] = [parts.join(" | "), parts.join(" \\| ")];
  const row = tall === 1 || parts.length !== wide ? `\`${first}: ${side}\` gives ${parts.length} cells from ${first} on` : `a line a row, as \`${first}: ${side}\``;
  return `a bare | parts cells, and it gives ${parts.length} for the ${wide * tall} of ${formatA1(a, null)}: ${row}, and \`${first}: ${one}\` one cell with the bar in its text`;
}

interface File {
  readonly lines: string[];
  readonly base: SheetLayout | undefined;
  /** Where each row's line stands. */
  readonly at: Map<number, number>;
  /** Where the line of each cell the folder laid out stands. */
  readonly own: ReadonlyMap<string, number>;
  /** The heading over each line. */
  readonly over: readonly (Headed | null)[];
  /** Whether the file inserts or deletes lines, so a row's number may be another row's. */
  readonly moves: boolean;
}

function fileOf(text: string, base: SheetLayout | undefined): File {
  const [at, own] = [new Map<number, number>(), new Map<string, number>()];
  const over: (Headed | null)[] = [];
  let [head, moves]: [Headed | null, boolean] = [null, false];
  for (const p of parseSheet(text)) {
    if (p.kind === "cell" && base !== undefined && laidOut(p, base)) own.set(p.key, p.line - 1);
    head = headingArea(p) ?? head;
    over.push(head);
    moves ||= p.kind === "structure" || p.kind === "new_row";
    if (p.kind === "row" && !at.has(p.row)) at.set(p.row, p.line - 1);
  }
  return { lines: text.split("\n"), base, at, own, over, moves };
}

/** The first column a row line for `row` at line `k` of the file starts at. */
function leftOf(f: File, row: number, k: number): number {
  const e = f.base?.entries.get(rowKey(row));
  return (e?.kind === "row" ? e.left : undefined) ?? blockOf(f.base?.blocks ?? [], row)?.left ?? f.over[k]?.left ?? 1;
}

/** A row's line, a bar of a formula's quoted text escaped, as a row line parts at every other. */
const rowLine = (row: number, cells: readonly string[]): string => `${row} | ${cells.map(barsKept).join(" | ")}`.trimEnd();

/** `held`, a row's cells from column `left`, with each of `cells` in its place. */
function withTexts(held: readonly string[], left: number, cells: readonly CellText[]): string[] {
  const out = [...held];
  for (const c of cells) {
    while (out.length < c.col - left) out.push("");
    out[c.col - left] = c.text;
  }
  return out;
}

/** The cells put in the line the file holds for their row; false where it holds none, or that line cannot say them. */
function intoRow(f: File, row: number, cells: readonly CellText[]): boolean {
  const k = f.at.get(row);
  if (k === undefined || f.moves) return false;
  const left = leftOf(f, row, k);
  const right = blockOf(f.base?.blocks ?? [], row)?.right ?? Infinity;
  if (cells.some((c) => c.col < left) || cells.every((c) => c.col > right)) return false;
  const held = rowCells(/^\s*\d+ ?\|(.*)$/u.exec(f.lines[k] ?? "")?.[1] ?? "");
  f.lines[k] = rowLine(row, withTexts(held, left, cells));
  return true;
}

/** The row line that says a line's cells, all of one row the file has no line for; null where none does. */
function asRow(f: File, cells: readonly CellText[], k: number): string | null {
  const row = cells[0]?.row ?? 0;
  const left = leftOf(f, row, k);
  const other = f.at.has(row) || f.base?.entries.has(rowKey(row)) === true;
  if (f.moves || other || cells.some((c) => c.row !== row || c.col < left)) return null;
  return rowLine(row, withTexts([], left, cells));
}

/** The cells but those the folder shows a line each, which take their text on that line. */
function pastOwn(f: File, cells: readonly CellText[]): CellText[] {
  return cells.filter((c) => {
    const key = cellKey(c.row, c.col);
    const k = f.moves ? undefined : f.own.get(key);
    if (k !== undefined) f.lines[k] = `${key}: ${c.text}`.trimEnd();
    return k === undefined;
  });
}

/** Line `k` as the row or the cells it says, and the lines that go under it; `apart`: the rows said a cell a line. */
function placed(f: File, typed: Asked, k: number, apart: ReadonlySet<number>): string[] {
  const asked = { ...typed, cells: pastOwn(f, typed.cells) };
  const line = asked.cells.length < typed.cells.length || asked.cells.some((c) => apart.has(c.row)) ? null : asRow(f, asked.cells, k);
  const row = asked.cells[0]?.row;
  if (line !== null && row !== undefined) f.at.set(row, k);
  const own =
    line !== null
      ? [line]
      : [...Map.groupBy(asked.cells, (c) => c.row)].flatMap(([n, cells]) =>
          !apart.has(n) && intoRow(f, n, cells) ? [] : cells.map((c) => `${cellKey(c.row, c.col)}: ${c.text}`.trimEnd()),
        );
  const [first = "", ...more] = [...own, ...asked.lines];
  f.lines[k] = first;
  return more;
}

/** Whether the file's cell holds the line's text already, bars and all, as a folder laid out before bars were escaped. */
function holdsIt(base: SheetLayout | undefined, line: string): boolean {
  const m = HEAD.exec(line);
  const e = m === null || m[2] !== undefined ? undefined : base?.entries.get((m[1] ?? "").toUpperCase());
  return e?.kind === "cell" && unescaped(e.text) === unescaped((m?.[3] ?? "").trim());
}

/**
 * The file with its lines of bars that name no row given one, and those lines, in a sheet that holds nothing: the rows
 * that follow one another, from 1 on or from the cell's line above them. Beside numbered rows, and in a sheet that holds
 * some, they may be of any place, and stay.
 */
function withRowless(text: string, empty: boolean): { readonly text: string; readonly read: readonly number[] } {
  const [lines, read]: [string[], number[]] = [text.split("\n"), []];
  if (!empty) return { text, read };
  let row: number | null = 0;
  for (const p of parseSheet(text)) {
    const line = lines[p.line - 1] ?? "";
    if (p.kind === "blank" || p.kind === "note" || p.kind === "fact") continue;
    if (p.kind === "unknown" && row !== null && BARE.test(line) && HEAD.exec(line) === null) {
      lines[p.line - 1] = RULE.test(line) ? "" : rowLine(++row, barParts(line) ?? []);
      read.push(p.line);
    } else row = p.kind === "cell" ? p.row : null;
  }
  return { text: lines.join("\n"), read };
}

interface Put {
  readonly text: string;
  readonly notes: readonly string[];
}

const runsSaid = (lines: readonly number[]): string =>
  runsOf([...new Set(lines)].toSorted((a, b) => a - b)).map((r) => spanName("rows", r)).join(", ");
const counted = (word: string, lines: readonly number[]): string => `${word}${new Set(lines).size === 1 ? "" : "s"} ${runsSaid(lines)}`;

function putWith(text: string, base: SheetLayout | undefined, apart: ReadonlySet<number>): { readonly text: string; readonly byLeft: ReadonlyMap<number, readonly number[]> } {
  const f = fileOf(text, base);
  const laid = new Set((base?.text ?? "").split("\n"));
  const [more, byLeft]: [Map<number, string[]>, Map<number, number[]>] = [new Map(), new Map()];
  for (const [k, line] of [...f.lines].entries()) {
    if (!line.includes("|") || laid.has(line) || holdsIt(base, line)) continue;
    const asked = askedBy(line);
    if (asked === null) continue;
    more.set(k, placed(f, asked, k, apart));
    for (const [row, cells] of Map.groupBy(asked.cells, (c) => c.row)) {
      const left = Math.min(...cells.map((c) => c.col));
      byLeft.set(left, [...(byLeft.get(left) ?? []), row]);
    }
  }
  return { text: f.lines.flatMap((l, k) => [l, ...(more.get(k) ?? [])]).join("\n"), byLeft };
}

/** The text put, a row said a cell a line where its row line would read as one that lacks its row: its address was typed. */
function putSure(text: string, base: SheetLayout | undefined): ReturnType<typeof putWith> {
  const put = putWith(text, base, new Set());
  const typed = new Set([...put.byLeft.values()].flat());
  const { given, doubt } = rowNumbers(parseSheet(put.text), base);
  const unsure = [...given, ...doubt].flatMap((r) => r.lines.map((l) => l.p.row)).filter((row) => typed.has(row));
  return unsure.length === 0 ? put : putWith(text, base, new Set(unsure));
}

/**
 * A sheet's file with each line of cells typed side by side as the row or the cells it says, and what the receipt says
 * of them; null where there is none.
 */
export function withCells(text: string, base: SheetLayout | undefined, sheet: string): Put | null {
  if (!text.includes("|")) return null;
  const bare = withRowless(text, (base?.entries.size ?? 0) === 0);
  const put = putSure(bare.text, base);
  if (put.byLeft.size === 0 && bare.read.length === 0) return null;
  const from = [...put.byLeft].map(([left, rows]) => `${counted("row", rows)} from column ${columnLetters(left)}`).join(", ");
  return {
    text: put.text,
    notes: [
      ...(from === "" ? [] : [`${sheet}: ${from} read as cells side by side, as a bare | parts cells; a | of a cell's own text is typed \\|`]),
      ...(bare.read.length === 0 ? [] : [`${sheet}: ${counted("line", bare.read)}, typed with no row, read as rows; a row line starts with its sheet row, \`2 | …\``]),
    ],
  };
}
