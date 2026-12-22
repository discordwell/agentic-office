// Row lines typed without their sheet row. A row line starts with its row, `5 | 14 | Pier 1 | 9 | 7`; written as
// `14 | Pier 1 | 9 | 7`, its first cell is read as row 14, each cell lands one column to the left, and lines that begin
// with ticket numbers scatter down the sheet. Such lines stand one cell short of their header, at numbers no row leads
// to. Where their formulas name the rows right under the line above them, or the rows of their heading are just those
// lines, they are read there; where only the number could tell, no save writes them, and the receipt gives both forms.
import { tokenizeFormula } from "../../core/formula/index.ts";
import { formatA1, type Area } from "@agentic-office/types";
import type { Problem } from "./edits.ts";
import { areaOf } from "./inserted.ts";
import { laidOut } from "./new-lines.ts";
import { headerRowIn, headingArea, type Parsed } from "./parse.ts";
import type { SheetLayout } from "./sheet.ts";
import { formulaPart } from "./text.ts";

type RowLine = Extract<Parsed, { kind: "row" }>;

/** A line that may lack its row: `to` is the row right under the line above it. */
interface Short {
  readonly p: RowLine;
  readonly to: number;
  readonly count: number;
}

/** Row lines that are short of a cell, in the file's order, right under row `above`. */
export interface Run {
  readonly lines: readonly Short[];
  readonly above: number;
  /** The first column of the rows, and the cells of a whole one. */
  readonly left: number;
  readonly width: number;
  /** Whether another line of the file names a row they would take. */
  readonly taken: boolean;
}

/** `given`: the runs read in the rows under their header; `doubt`: those no save writes. */
export interface RowNumbers {
  readonly given: readonly Run[];
  readonly doubt: readonly Run[];
}

/** The row above row lines, and the columns the rows down to it fill, from the first. */
interface Header {
  readonly row: number;
  readonly count: number;
}

/**
 * The row lines under one heading, or under the cell lines of a header with none, but those right under an insert
 * line, which name the rows it adds.
 */
interface Group {
  readonly area: Area | null;
  readonly header: Header | null;
  readonly lines: RowLine[];
}

/** Rows between a line and the one above it that are no gap a writer leaves. */
const FAR = 6;

/** Cells of a line quoted; past this many the rest are "…". */
const QUOTED = 6;

const countOf = (cells: readonly string[]): number => cells.findLastIndex((t) => t.trim() !== "") + 1;

function groupsOf(parsed: readonly Parsed[], base: SheetLayout | undefined): Group[] {
  const out: Group[] = [];
  let inserted = false;
  let [row, count] = [0, 0];
  for (const p of parsed) {
    const area = headingArea(p);
    const named = p.kind === "fact" ? headerRowIn(p.text) : null;
    if (area !== null) out.push({ area, header: named === null ? null : { row: named, count: 0 }, lines: [] });
    if (p.kind === "cell") [row, count] = [p.row, Math.max(p.row > row + 1 ? 0 : count, p.col)];
    if (p.kind === "structure" || p.kind === "new_row") inserted = true;
    if (p.kind !== "row") continue;
    if (inserted && base !== undefined && laidOut(p, base)) inserted = false;
    if (inserted) continue;
    if (out.length === 0) out.push({ area: null, header: row === 0 ? null : { row, count }, lines: [] });
    out.at(-1)?.lines.push(p);
  }
  return out;
}

/** The rows a line's formulas name on their own sheet, a row each and not fixed with $. */
function rowsNamed(p: RowLine): Set<number> {
  const out = new Set<number>();
  for (const cell of p.cells) {
    if (!cell.startsWith("=")) continue;
    const t = tokenizeFormula(formulaPart(cell).slice(1));
    for (const k of t.ok ? t.tokens.list : []) {
      if (k.kind !== "ref" || k.prefix !== null || k.target.kind === "cols") continue;
      const a = areaOf(k);
      const fixed = k.target.kind === "cell" && k.target.a.row.abs;
      if (a !== null && a.top === a.bottom && !fixed) out.add(a.top);
    }
  }
  return out;
}

/** The group's lines that are short, where the lines around them leave their rows free. */
function runOf(g: Group, parsed: readonly Parsed[], base: SheetLayout | undefined): Run | null {
  const [first] = g.lines;
  if (first === undefined) return null;
  const { area, header } = g;
  const within = area === null ? header === null : area.top <= first.row && first.row <= area.bottom;
  const head = within ? first : null;
  const width = Math.max(
    area === null ? (header?.count ?? 0) : area.right - area.left + 1,
    head === null ? 0 : countOf(head.cells),
  );
  const above = head?.row ?? header?.row ?? (area?.top ?? 1) - 1;
  const lines: Short[] = [];
  let [last, taken] = [above, false];
  let under = above;
  for (const p of head === null ? g.lines : g.lines.slice(1)) {
    const count = countOf(p.cells);
    const right = (base !== undefined && laidOut(p, base)) || count >= width || (p.row === last + 1 && count < width - 1);
    if (!right) lines.push({ p, to: last + 1, count });
    else if (lines.length === 0) under = p.row;
    else if (p.row <= last) taken = true;
    last = right ? p.row : last + 1;
  }
  const mine = new Set(lines.map((l) => l.p));
  const rows = new Set(lines.map((l) => l.to));
  const named = (p: Parsed): boolean =>
    (p.kind === "row" && !mine.has(p) && rows.has(p.row)) || (p.kind === "cell" && p.text !== "" && rows.has(p.row));
  return { lines, above: under, left: area?.left ?? 1, width, taken: taken || parsed.some(named) };
}

/** How a run is read: in the rows under its header, not at all, or, null, as its numbers say. */
function readAs(run: Run, area: Area | null, base: SheetLayout | undefined): keyof RowNumbers | null {
  const { lines, width } = run;
  if (lines.every((l) => l.p.row === l.to)) return null;
  const held = new Set(
    [...(base?.entries.values() ?? [])].flatMap((e) => (e.kind === "range" ? [e.area.top, e.area.bottom] : [e.row])),
  );
  const loose = lines.filter((l) => l.p.row !== l.to && !held.has(l.p.row));
  if (loose.length === 0 || loose.length * 2 < lines.length) return null;
  const told = loose.flatMap((l) => {
    const rows = rowsNamed(l.p);
    return rows.size === 0 ? [] : [{ typed: rows.has(l.p.row), meant: rows.has(l.to) }];
  });
  if (told.length > 0 && told.every((t) => t.typed)) return null;
  const meant = told.length > 0 && told.every((t) => t.meant);
  if (meant) return run.taken ? "doubt" : "given";
  const out = (row: number): boolean => area === null || row < area.top || row > area.bottom;
  const far = lines.some(({ p }, k) => {
    const from = lines[k - 1]?.p.row ?? run.above;
    return out(p.row) && (p.row <= from || p.row - from > FAR);
  });
  const short = lines.filter((l) => l.count === width - 1).length * 2 >= lines.length;
  if (width < 3 || !far || !short) return null;
  const fits = area !== null && lines.at(-1)?.to === area.bottom && told.length === 0;
  return fits && !run.taken ? "given" : "doubt";
}

/** The row lines of a sheet's file that lack their row, under each of its headings. */
export function rowNumbers(parsed: readonly Parsed[], base: SheetLayout | undefined): RowNumbers {
  const out: { given: Run[]; doubt: Run[] } = { given: [], doubt: [] };
  for (const g of groupsOf(parsed, base)) {
    const run = runOf(g, parsed, base);
    if (run === null || run.lines.length === 0) continue;
    const how = readAs(run, g.area, base);
    if (how !== null) out[how].push(run);
  }
  return out;
}

const span = (word: string, a: number, z: number): string => (a === z ? `${word} ${a}` : `${word}s ${a} to ${z}`);

/** "lines 4 to 9": the run's lines in the file. */
const linesOf = ({ lines }: Run): string => span("line", lines[0]?.p.line ?? 0, lines.at(-1)?.p.line ?? 0);

/** "14, 22, 31 and 3 more": the numbers the run's lines start with. */
function numbersOf({ lines }: Run): string {
  const ns = lines.map((l) => l.p.row);
  return ns.length <= 4 ? ns.join(", ").replace(/, (\d+)$/u, " and $1") : `${ns.slice(0, 3).join(", ")} and ${ns.length - 3} more`;
}

/** A line as the receipt quotes it: the first cells of a long one. */
const quoted = (p: RowLine): string => {
  const cells = [String(p.row), ...p.cells];
  return (cells.length > QUOTED ? [...cells.slice(0, QUOTED), "…"] : cells).join(" | ");
};

/**
 * A sheet's file with its row in front of each line that lacks it, where the row is plain, and what the receipt says of
 * them; null where there is no such line.
 */
export function withRows(
  path: string,
  text: string,
  parsed: readonly Parsed[],
  base: SheetLayout | undefined,
): { readonly text: string; readonly notes: readonly string[] } | null {
  const { given } = rowNumbers(parsed, base);
  if (given.length === 0) return null;
  const lines = text.split("\n");
  const notes = given.map((run) => {
    const [first, last] = [run.lines[0], run.lines.at(-1)];
    const form = `\`${first?.to} | ${first === undefined ? "" : quoted(first.p)}\``;
    for (const { p, to } of run.lines) lines[p.line - 1] = `${to} | ${(lines[p.line - 1] ?? "").trimStart()}`;
    const one = run.lines.length === 1;
    return `${path} ${linesOf(run)} ${one ? "starts" : "start"} with no sheet row, so ${numbersOf(run)} ${one ? "is" : "are"} read as ${one ? "its first cell" : "their first cells"}, written in ${span("row", first?.to ?? 0, last?.to ?? 0)}, right under row ${run.above}: a row line starts with its sheet row, ${form}`;
  });
  return { text: lines.join("\n"), notes };
}

/** What the receipt says of the lines of a run no save writes, with the line to write for each reading. */
export function rowDoubt(path: string, run: Run): Problem {
  const [first, ...rest] = run.lines.map((l) => l.p);
  const [text, one] = [first === undefined ? "" : quoted(first), rest.length === 0];
  const to = run.lines[0]?.to ?? 0;
  const form = run.taken ? `\`+ | ${text}\`, which puts a row in under the row line above it` : `\`${to} | ${text}\``;
  const numbers = numbersOf(run);
  const [top, right] = [first?.row ?? 0, run.left + run.width - 1];
  const own = formatA1({ top, left: run.left, bottom: rest.at(-1)?.row ?? top, right }, null);
  return {
    file: path,
    line: first?.line ?? null,
    text,
    why: `${one ? "it is" : `${linesOf(run)} are`} not written: a row line starts with its sheet row, and ${numbers} ${one ? "is no row" : "are no rows"} that ${one ? "follows" : "follow"} row ${run.above} above ${one ? "it, with" : "them, each line with"} a cell fewer than the ${run.width} of its header. Where ${numbers} ${one ? "is the row's first cell" : "are the rows' first cells"}, write the sheet row before ${one ? "it" : "each"}, ${form}; where ${one ? "it is the sheet row" : "they are the sheet rows"}, put a heading of ${one ? "its" : "their"} own over ${one ? "it" : "them"}, \`## ${own}: a row a line\``,
    ...(one ? {} : { also: rest.map((p) => p.line) }),
  };
}
