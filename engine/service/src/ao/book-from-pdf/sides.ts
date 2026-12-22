// The parts of a page set in columns, so that a table in one is not read with the words beside it: a paragraph with
// lines beside it that stand at heights of their own is one page column's, where a table's cell of several lines has
// the row's other cells at the height of one of them.
import type { TextLine } from "../../core/pdf/read/index.ts";
import type { RawUnit } from "../word-from-pdf/read.ts";
import { FIGURE } from "../word-from-pdf/rows.ts";

/** Fewest lines of a paragraph that shows a page's column, and of those beside it at heights of their own. */
const LINES = 4;
const OWN = 2;

const words = (l: TextLine): string[] => l.text.trim().split(/\s+/u);

/** Whether a unit is running words: some lines of six words or more, few of them figures. */
function isProse(u: RawUnit): boolean {
  const all = u.lines.flatMap(words);
  return u.k === "text" && u.lines.length >= LINES && all.length >= 6 * u.lines.length && all.filter((w) => FIGURE.test(w)).length < 0.2 * all.length;
}

/** The room down the page beside a paragraph that no line near it crosses; null where nothing stands beside it, or what does is of its rows. */
function gutterBy(unit: RawUnit, lines: readonly TextLine[]): number | null {
  const [top, bottom] = [Math.min(...unit.lines.map((l) => l.base)), Math.max(...unit.lines.map((l) => l.base))];
  const [x0, x1] = [Math.min(...unit.lines.map((l) => l.rect.x0)), Math.max(...unit.lines.map((l) => l.rect.x1))];
  const near = lines.filter((l) => l.base > top - 2 && l.base < bottom + 2 && !unit.lines.includes(l));
  for (const side of ["right", "left"] as const) {
    const its = near.filter((l) => (side === "right" ? l.rect.x0 > x1 : l.rect.x1 < x0));
    const own = new Set(its.filter((l) => unit.lines.every((u) => Math.abs(u.base - l.base) > 1.5)).map((l) => Math.round(l.base)));
    if (own.size < OWN) continue;
    return side === "right" ? (x1 + Math.min(...its.map((l) => l.rect.x0))) / 2 : (x0 + Math.max(...its.map((l) => l.rect.x1))) / 2;
  }
  return null;
}

/** A page's lines in parts read each by itself: what runs across it, then each column of its text (`columns`: the one a line stands in), and each side of a paragraph that has other lines beside it. */
export function sidesOf(lines: readonly TextLine[], units: readonly RawUnit[], columns: ReadonlyMap<TextLine, number>): TextLine[][] {
  const at = [...new Set(lines.map((l) => columns.get(l) ?? -1))].sort((a, b) => a - b);
  return at.map((c) => lines.filter((l) => (columns.get(l) ?? -1) === c)).flatMap((p) => parted(p, units));
}

/** Lines in parts, top down and left to right: whole where no paragraph has others beside it. */
function parted(lines: readonly TextLine[], units: readonly RawUnit[]): TextLine[][] {
  for (const unit of units.filter(isProse)) {
    if (!unit.lines.every((l) => lines.includes(l))) continue;
    const x = gutterBy(unit, lines);
    if (x === null) continue;
    const over = (of: readonly TextLine[]): boolean => Math.min(...of.map((l) => l.rect.x0)) < x - 1 && Math.max(...of.map((l) => l.rect.x1)) > x + 1;
    const across = new Set(units.flatMap((u) => (u.k === "table" && over(u.lines) ? u.lines : [])));
    const crosses = (l: TextLine): boolean => across.has(l) || over([l]);
    const [top, bottom] = [Math.min(...unit.lines.map((l) => l.base)), Math.max(...unit.lines.map((l) => l.base))];
    const above = Math.max(-Infinity, ...lines.filter((l) => crosses(l) && l.base < top).map((l) => l.base));
    const below = Math.min(Infinity, ...lines.filter((l) => crosses(l) && l.base > bottom).map((l) => l.base));
    const beside = lines.filter((l) => l.base > above && l.base < below);
    const parts = [
      lines.filter((l) => l.base <= above),
      beside.filter((l) => (l.rect.x0 + l.rect.x1) / 2 < x),
      beside.filter((l) => (l.rect.x0 + l.rect.x1) / 2 >= x),
      lines.filter((l) => l.base >= below),
    ];
    if (parts.filter((p) => p.length > 0).length > 1) return parts.filter((p) => p.length > 0).flatMap((p) => parted(p, units));
  }
  return [[...lines]];
}
