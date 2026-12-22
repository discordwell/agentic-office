// The space a PDF leaves between its blocks, as a Word file's paragraph spacing. Each gap is measured baseline to
// baseline less the next line's own step: the larger of a paragraph's space after and the next one's space before, as
// LibreOffice lays out a Word file's paragraphs (the drawings of ao's fixtures show it). Body text's usual gap is
// Normal's space after; the gaps above and below a heading are its style's before and after; a paragraph set further
// down than the usual gap takes its gap as its own space before.
import type { TextLine } from "../../core/pdf/read/index.ts";
import { alongside, endsOf } from "./lanes.ts";
import type { Unit } from "./read.ts";
import type { Face } from "./types.ts";

export const median = (xs: readonly number[]): number | null => {
  const s = [...xs].sort((a, b) => a - b);
  return s.length === 0 ? null : (s[Math.floor(s.length / 2)] ?? null);
};

/** The steps from each line's baseline to the next's. */
const stepsOf = (lines: readonly TextLine[]): number[] =>
  lines.slice(1).map((l, k) => l.base - (lines[k]?.base ?? l.base));

const sizeOf = (u: Unit): number => u.lines[0]?.spans[0]?.size ?? 10;

export interface Spacing {
  /** Body text's baseline step over its size; null with no two lines to measure. */
  readonly pitch: number | null;
  /** The space body text's paragraphs leave between them, in points. */
  readonly after: number | null;
  /** The space above each unit beyond its line's step, where the unit before it is on its page. */
  readonly gaps: ReadonlyMap<Unit, number>;
  /** How far each unit's first baseline stands under the last of the unit before it on its page. */
  readonly drops: ReadonlyMap<Unit, number>;
}

/**
 * The baseline a unit stands under on its page: the last of the unit before it, or the lowest of the columns it follows;
 * null where it starts a page or a column.
 */
function baseOver(u: Unit, prev: Unit | undefined, units: readonly Unit[]): number | null {
  if (prev === undefined || prev.page !== u.page) return null;
  if (alongside(prev.lane, u.lane) || (prev.lane === null && u.lane?.index === 0)) return prev.lines.at(-1)?.base ?? null;
  return prev.lane === null || prev.lane.of === u.lane?.of || (u.lane?.index ?? 0) > 0 ? null : Math.max(...endsOf(units, prev.lane.of));
}

export function spacingOf(units: readonly Unit[], body: Face | null): Spacing {
  const steps = units.filter((u) => u.k === "text").flatMap((u) => stepsOf(u.lines));
  const size = body?.size ?? 10;
  const step = median(steps.filter((s) => s > 0 && s < 3 * size));
  const ratio = step === null ? 1.2 : step / size;
  const gaps = new Map<Unit, number>();
  const drops = new Map<Unit, number>();
  units.forEach((u, k) => {
    const over = baseOver(u, units[k - 1], units);
    const first = u.lines[0];
    if (over === null || first === undefined || first.base <= over) return;
    const own = median(stepsOf(u.lines)) ?? ratio * sizeOf(u);
    drops.set(u, first.base - over);
    gaps.set(u, first.base - over - own);
  });
  const between = units.flatMap((u, k) => {
    const gap = gaps.get(u);
    const prev = units[k - 1];
    if (u.k !== "text" || prev?.k !== "text" || gap === undefined || gap < 0 || gap >= 3 * size) return [];
    return [{ gap: Math.round(gap * 2) / 2, weight: prev.lines.length + u.lines.length }];
  });
  // A block the reader made of two paragraphs shows the gap between them as one long step among its lines.
  const within = units.flatMap((u) => {
    const own = median(stepsOf(u.lines));
    if (u.k !== "text" || own === null) return [];
    return stepsOf(u.lines)
      .filter((st) => st - own > 2 && st - own < 3 * size)
      .map((st) => ({ gap: Math.round((st - own) * 2) / 2, weight: u.lines.length }));
  });
  const after = usual([...between, ...within]);
  return {
    pitch: step === null || body === null ? null : Math.round(ratio * 100) / 100,
    after: after === null ? null : Math.round(after * 2) / 2,
    gaps,
    drops,
  };
}

/** The gap most body lines stand beside: each gap weighed by its paragraphs' lines, the smaller of a tie. */
function usual(gaps: readonly { gap: number; weight: number }[]): number | null {
  const by = new Map<number, number>();
  for (const g of gaps) by.set(g.gap, (by.get(g.gap) ?? 0) + g.weight);
  return [...by].sort((a, b) => b[1] - a[1] || a[0] - b[0])[0]?.[0] ?? null;
}

const points = (x: number): number => Math.max(0, Math.round(x));

/**
 * The space before and after the headings of each level: the gaps above them from body text and below them to it. One
 * between text across the page and text in columns is no style's.
 */
export function headingSpace<L>(
  units: readonly Unit[],
  levels: ReadonlyMap<Unit, L>,
  s: Spacing,
): Map<L, { before: number | null; after: number | null }> {
  const by = new Map<L, { before: number[]; after: number[] }>();
  units.forEach((u, k) => {
    const level = levels.get(u);
    if (u.k !== "heading" || level === undefined) return;
    const m = by.get(level) ?? { before: [], after: [] };
    const above = s.gaps.get(u);
    const prev = units[k - 1];
    if (above !== undefined && (prev?.k === "text" || prev?.k === "item") && alongside(prev.lane, u.lane)) m.before.push(above);
    const next = units[k + 1];
    const below = next === undefined || !alongside(u.lane, next.lane) ? undefined : s.gaps.get(next);
    if (below !== undefined && (next?.k === "text" || next?.k === "item")) m.after.push(below);
    by.set(level, m);
  });
  const of = (xs: number[]): number | null => {
    const m = median(xs);
    return m === null ? null : points(m);
  };
  return new Map([...by].map(([l, m]) => [l, { before: of(m.before), after: of(m.after) }]));
}

/** A text unit's own space before: its gap from the text above, where that is 4 pt or more beyond the usual one. */
export function ownBefore(u: Unit, prev: Unit | undefined, s: Spacing): number | null {
  const gap = s.gaps.get(u);
  if (gap === undefined || prev?.k !== "text" || s.after === null) return null;
  return gap - s.after >= 4 ? points(gap) : null;
}

/** A space this much off the one a block would have anyway is written as the block's own. */
const OWN = 3;

/** A heading's own space before where text in columns starts or ends with it, and its style's (null: unknown) is another. */
export function overColumns(u: Unit, prev: Unit | undefined, s: Spacing, usual: number | null): number | null {
  const gap = s.gaps.get(u);
  if (gap === undefined || prev === undefined || alongside(prev.lane, u.lane)) return null;
  return usual !== null && Math.abs(gap - usual) < OWN ? null : points(gap);
}

/**
 * The room between a table's edge and the words beyond it, in points: how far apart their baselines stand less a line's
 * step, and less the half of its spare height a row higher than its line stands past its words. `height`: the table's
 * rows of one line, null where unread; `words`: a line of the table's words.
 */
const fromEdge = (drop: number, step: number, height: number | null, words: number): number =>
  points(drop - step - Math.max(0, ((height ?? words) - words) / 2));

/**
 * The space after the block above a table, where the PDF's differs from `usual`, the space that block has anyway
 * (null: unknown).
 */
export function aboveTable(
  table: Unit,
  s: Spacing,
  height: number | null,
  words: number,
  usual: number | null,
): number | null {
  const drop = s.drops.get(table);
  if (drop === undefined) return null;
  const space = fromEdge(drop, words, height, words);
  return usual !== null && Math.abs(space - usual) < OWN ? null : space;
}

/** A paragraph's own space before under a table, which gives it none: null under 3 pt, as one line sits under another. */
export function belowTable(u: Unit, s: Spacing, height: number | null, words: number): number | null {
  const drop = s.drops.get(u);
  if (drop === undefined) return null;
  const space = fromEdge(drop, (s.pitch ?? 1.2) * sizeOf(u), height, words);
  return space < OWN ? null : space;
}
