// The agent's lines for a sheet the save makes as a copy, laid over what the copy holds: a file written for it may hold
// a few lines or be the first sheet's file copied and changed, and its sections of format.md and charts.md hold what the
// agent adds or changes. A line the first sheet's file holds alike is no edit, so the copy keeps its own there.
import {
  besideText,
  headedLefts,
  headingArea,
  headingLine,
  listsBeside,
  parseSheet,
  rowCells,
  type Parsed,
  type SheetLayout,
} from "@agentic-office/service/ao/xlsx";
import { columnLetters } from "@agentic-office/types";
import { keyOf } from "./kept.ts";
import { aboutOf } from "./kept-looks.ts";
import { headed } from "./sheet-files.ts";

interface Laid {
  readonly text: string;
  readonly key: string | null;
  readonly row: number | null;
  readonly kind: Parsed["kind"];
}

const rowOf = (p: Parsed): number | null =>
  p.kind === "range" ? p.area.top : "row" in p ? p.row : null;

function laidLines(text: string, parsed: readonly Parsed[] = parseSheet(text)): Laid[] {
  const lines = text.replace(/\n$/u, "").split("\n");
  return parsed.map((p) => ({
    // A cell of a list typed beside another's rows shares its line with the list's others: it gets one of its own.
    text: p.kind === "cell" && p.of !== undefined ? `${p.key}: ${p.text}` : (lines[p.line - 1] ?? ""),
    key: keyOf(p),
    row: rowOf(p),
    kind: p.kind,
  }));
}

const cellsOf = (line: string): string[] => rowCells(line.slice(line.indexOf("|") + 1));

/** A row's line with each cell the first sheet's line holds alike as the copy holds it. */
function rowOver(mine: string, was: string, fresh: string): string {
  const [own, old, now] = [cellsOf(mine), cellsOf(was), cellsOf(fresh)];
  const cells = Array.from({ length: Math.max(own.length, now.length) }, (_, k) =>
    (own[k] ?? "") === (old[k] ?? "") ? (now[k] ?? "") : (own[k] ?? ""),
  );
  while (cells.at(-1) === "") cells.pop();
  return `${fresh.slice(0, fresh.indexOf("|") + 1)}${cells.map((c) => ` ${c}`).join(" |")}`;
}

/**
 * A row's line as a line for each of its cells, where the copy holds the row's cells a line each: a cell the first
 * sheet's line of the row holds alike is left out.
 */
function asCells(l: Laid, was: string | undefined, left: number): Laid[] {
  const old = was === undefined ? [] : cellsOf(was);
  return cellsOf(l.text).flatMap((text, k) =>
    text === "" || text === old[k] ? [] : laidLines(`${columnLetters(left + k)}${l.row ?? 0}: ${text}`),
  );
}

/** Where a line of no place in `out` goes: before the first line of a later row, else at the end. */
function placeOf(out: readonly Laid[], row: number | null, after: number): number {
  if (row === null) return after < 0 ? out.length : after + 1;
  const later = out.findIndex((l) => l.row !== null && l.row > row);
  return later < 0 ? out.length : later;
}

/** Whether the line is a heading with no row line under it before the next one, as its rows are read cell by cell. */
function isBare(p: Parsed, k: number, parsed: readonly Parsed[]): boolean {
  if (headingArea(p) === null) return false;
  const next = parsed.slice(k + 1).find((x) => x.kind === "row" || x.kind === "new_row" || headingArea(x) !== null);
  return next === undefined || headingArea(next) !== null;
}

/**
 * The copy's file: its own lines (`fresh`) with those of the agent's file `mine` over them. `from` is the first sheet as
 * laid out; a line of it that a copied file, which keeps its head line, holds no more is taken out. A list typed beside
 * the copy's that no save writes goes last, under its heading.
 */
export function sheetOver(fresh: string, mine: string, from: SheetLayout): string {
  const was = laidLines(from.text);
  const old = new Map(was.flatMap((l) => (l.key === null ? [] : [[l.key, l.text]])));
  const plain = new Set(was.map((l) => l.text));
  const lists = listsBeside(parseSheet(mine), from);
  const read = laidLines(mine, lists.parsed.filter((p, k, all) => !isBare(p, k, all)));
  const has = new Set(read.map((l) => l.key));
  const whole = headed(mine, from.name);
  const out = laidLines(fresh).filter(
    (l) => !whole || l.key === null || !old.has(l.key) || has.has(l.key),
  );
  const inCells = new Set(out.flatMap((l) => (l.kind === "cell" && l.row !== null ? [l.row] : [])));
  const lefts = headedLefts(lists.parsed);
  const own = read.flatMap((l) =>
    l.kind === "row" && l.row !== null && inCells.has(l.row) && !out.some((x) => x.key === l.key) && !plain.has(l.text)
      ? asCells(l, old.get(l.key ?? ""), lefts.get(l.row) ?? 1)
      : [l],
  );
  let last = -1;
  for (const l of own) {
    const at = l.key === null ? -1 : out.findIndex((x) => x.key === l.key);
    if (at >= 0) last = at;
    const heading = l.text.startsWith("## ");
    if (plain.has(l.text) || l.kind === "blank" || (l.kind === "fact" && !heading)) continue;
    const there = out[at];
    if (there === undefined) {
      last = placeOf(out, l.row, last);
      out.splice(last, 0, l);
    } else {
      const base = l.key === null ? undefined : old.get(l.key);
      const row = l.kind === "row" && there.kind === "row" && base !== undefined;
      out[at] = { ...l, text: row ? rowOver(l.text, base, there.text) : l.text };
    }
  }
  const lines = mine.split("\n");
  const apart = lists.refused.flatMap((x) => [
    ...x.lines.slice(0, 1).map((l) => headingLine(l.head)),
    ...x.lines.map((l) => besideText(l, lines)),
  ]);
  return `${[...out.map((l) => l.text), ...apart].join("\n")}\n`;
}

/** The lines of a sheet's section, from its `## ` heading to the next: where it starts, and how many. */
function sectionOf(lines: readonly string[], sheet: string): { at: number; n: number } | null {
  const at = lines.findIndex((l) => l.trim() === `## ${sheet}`);
  if (at < 0) return null;
  const next = lines.findIndex((l, k) => k > at && l.startsWith("## "));
  return { at, n: (next < 0 ? lines.length : next) - at };
}

const linesIn = (text: string, sheet: string): string[] => {
  const lines = text.replace(/\n+$/u, "").split("\n");
  const s = sectionOf(lines, sheet);
  return s === null ? [] : lines.slice(s.at + 1, s.at + s.n).filter((l) => l.trim() !== "");
};

const OF_LINES = /^(?:widths|heights):?\s*/iu;
/** A `widths` or a `heights` line with the columns or rows the agent's line names over the copy's. */
function sizesOver(fresh: string, mine: string): string {
  const words = (l: string): string[] => l.replace(OF_LINES, "").split(" · ");
  const cols = (w: string): string => (w.split(" ")[0] ?? "").toUpperCase();
  const own = words(mine);
  const named = new Set(own.map(cols));
  const head = OF_LINES.exec(fresh)?.[0] ?? "widths: ";
  return head + [...words(fresh).filter((w) => !named.has(cols(w))), ...own].join(" · ");
}

/** What a line of format.md or charts.md is about: a chart by its number, a look or a drop-down by its cells. */
const lineKey = (l: string): string | null =>
  /^conditional /iu.test(l) ? null : (/^chart \d+(?=:)/u.exec(l)?.[0] ?? aboutOf(l));

/**
 * format.md or charts.md as the agent left it, `mine`, with the copy's section as the book laid out again gives it
 * (`fresh`) and the agent's lines for the copy over it. `sheet` is the copy, `from` the first sheet, as `was` holds it.
 */
export function sectionOver(
  mine: string,
  fresh: string,
  was: string,
  { sheet, from }: { readonly sheet: string; readonly from: string },
): string {
  const own = linesIn(mine, sheet);
  const old = new Set(linesIn(was, from));
  const section = linesIn(fresh, sheet);
  for (const l of own) {
    if (l.startsWith("#") || old.has(l) || section.includes(l)) continue;
    const key = lineKey(l);
    const at = key === null || key === "" ? -1 : section.findIndex((x) => lineKey(x) === key);
    if (at < 0) section.push(l);
    else section[at] = key === "WIDTHS" || key === "HEIGHTS" ? sizesOver(section[at] ?? "", l) : l;
  }
  if (section.length === 0) return mine;
  const lines = mine.replace(/\n+$/u, "").split("\n");
  const s = sectionOf(lines, sheet) ?? { at: lines.length, n: 0 };
  lines.splice(s.at, s.n, `## ${sheet}`, ...section);
  return `${lines.join("\n")}\n`;
}
