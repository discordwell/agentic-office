// A table's columns sized to their text and its rows to their lines, with core/fit's own measurement
// (core/pieces/columns.ts): the table is written once into a copy of the draft and read back, so every cell's face,
// size and bold come from the chain a read draws it with, the table style's bands included. The columns fill the
// width: first each its natural width, the columns of figures at one width, the widest of theirs, all grown by one
// share, up to the point where a last column of words takes the rest (MOST_SHARE); else the narrowest at their natural
// width, each other at its least, a little over its longest word, and the rest shared by what wrapping costs it
// (wrapped), else each its least width scaled down, which breaks words.
import type { FontMetricsSource } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";
import { layoutBody } from "../../fit/index.ts";
import { median, type Drawn, type Measured } from "../../pieces/columns.ts";
import { pieceAt, readDeck, type PieceModel, type SlideModel } from "../../pml/index.ts";
import { frontOf } from "../compile.ts";
import { PartPlan } from "../parts.ts";
import type { DeckWork } from "../work.ts";

/** The path of the table piece whose element starts at `from`, at any depth. */
function pathAt(
  pieces: readonly PieceModel[],
  from: number,
  up: readonly number[] = [],
): number[] | null {
  for (const [i, p] of pieces.entries()) {
    if (p.table !== null && p.src.from === from) return [...up, i];
    const hit = pathAt(p.children, from, [...up, i]);
    if (hit !== null) return hit;
  }
  return null;
}

/** The draft with the frame in front of the slide's pieces and `extra` applied to the same plan, read back. */
export function drawnWith(
  w: DeckWork,
  slide: SlideModel,
  frame: string,
  extra: (plan: PartPlan) => void,
  replace: { readonly from: number; readonly to: number } | null = null,
): Drawn | string {
  const plan = new PartPlan(w.state.doc);
  extra(plan);
  const t = plan.tokens(slide.part);
  const at = replace ?? { from: frontOf(t), to: frontOf(t) };
  plan.splice(slide.part, { ...at, text: frame });
  const built = plan.build();
  if (!built.ok) return `package: ${built.refusal.reason} ${built.refusal.detail}`;
  const read = readDeck(built.doc);
  if (!read.ok) return `the table read back: ${read.refusal.reason} ${read.refusal.detail}`;
  const s = read.model.slides.find((x) => x.key === slide.key);
  if (s === undefined) return `slide ${slide.key} is gone from the copy`;
  const path = replace === null ? [s.pieces.length - 1] : pathAt(s.pieces, replace.from);
  return path === null ? "the table is not in the copy" : { deck: read.model, slide: s, path };
}

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);

/**
 * What a column has over its longest word, and one kept to one line over its widest line, so that another program's
 * measure of it keeps it too.
 */
const SPARE = 45_720;

/** Each column's least width with SPARE over it, or with an even share of what they leave of `total` where that is less. */
function wordRoom(least: readonly number[], total: number): number[] {
  const spare = Math.max(0, Math.min(SPARE, (total - sum(least)) / Math.max(1, least.length)));
  return least.map((x) => x + spare);
}

/** Widths in EMU that add up to `total` exactly. */
function rounded(xs: readonly number[], total: number): Emu[] {
  const out = xs.map((x) => Math.max(1, Math.floor(x)));
  const last = out.length - 1;
  if (last >= 0) out[last] = Math.max(1, total - sum(out.slice(0, last)));
  return out as Emu[];
}

/**
 * Widths across a `total` too narrow for every column's words on one line. The narrowest columns keep their natural
 * width, so a name or a price stays whole, as long as each of the others can have as much; each of those has its
 * least width, and they share the rest by what wrapping costs them.
 */
function wrapped(m: Measured, total: number): number[] {
  const out = m.natural.map((x) => x + SPARE);
  const floors = wordRoom(m.least, total);
  const least = (c: number): number => floors[c] ?? 0;
  let wide = out.map((_, c) => c).sort((a, b) => (out[a] ?? 0) - (out[b] ?? 0));
  let left = total;
  while (wide.length > 1) {
    const [c = 0, ...rest] = wide;
    const x = out[c] ?? 0;
    if (x * wide.length > left || sum(rest.map(least)) > left - x) break;
    left -= x;
    wide = rest;
  }
  const wrap = (c: number): number => Math.max(0, (m.natural[c] ?? 0) - least(c));
  const spare = left - sum(wide.map(least));
  const share = sum(wide.map(wrap));
  for (const c of wide) out[c] = least(c) + (share <= 0 ? spare / wide.length : (wrap(c) * spare) / share);
  return out;
}

/**
 * The most a column has of its widest line's width while a last column of words can take the rest: a date then stands
 * near what happens on it, where an even share puts half a slide between two short columns.
 */
const MOST_SHARE = 1.75;
/**
 * What the words of that last column fill of it at least, in a table of three columns or more: more than the 40% under
 * which a column is flagged as wide (wideColumn), so that a smaller size typed later leaves it filled enough too.
 */
const LAST_FILLED = 0.5;

/** The share of its natural width each column but the last has, `share` what an even one gives. */
function shareOf(m: Measured, base: readonly number[], total: number, share: number): number {
  if (m.figures.at(-1) !== false) return share;
  const filled = base.length < 3 ? 0 : (total - (m.body.at(-1) ?? 0) / LAST_FILLED) / sum(base.slice(0, -1));
  return Math.min(share, Math.max(MOST_SHARE, filled));
}

/** Past this share of its natural width a column's words fill under 40% of it, which is flagged where it is the widest. */
const SPARSE = 2.5;
/** The widest of such columns is this much of the others' median at most: under the 1.4 at which it is flagged. */
const WIDEST = 1.35;

/** These widths with the widest brought to WIDEST of the others' median, which share what it leaves. */
function levelled(widths: readonly number[]): number[] {
  const widest = Math.max(...widths);
  const c = widths.indexOf(widest);
  const others = widths.filter((_, k) => k !== c);
  const n = others.length;
  const most = (WIDEST * (median(others) + widest / n)) / (1 + WIDEST / n);
  if (widest <= most) return [...widths];
  return widths.map((x, k) => (k === c ? most : x + (widest - most) / n));
}

/** The columns' widths across `total` (see the head comment). */
export function fitWidths(m: Measured, total: number): Emu[] {
  const nat = sum(m.natural);
  const least = sum(m.least);
  if (nat <= 0)
    return rounded(
      m.natural.map(() => total / Math.max(1, m.natural.length)),
      total,
    );
  if (nat <= total) {
    // Figures at one width: a wide header over short figures takes no more of the spare.
    const level = Math.max(0, ...m.natural.filter((_, c) => m.figures[c] === true));
    const even = m.natural.map((x, c) => (m.figures[c] === true ? level : x));
    const base = sum(even) <= total ? even : m.natural;
    const share = total / sum(base);
    if (base.length > 2 && share > SPARSE) return rounded(levelled(base.map((x) => x * share)), total);
    const most = shareOf(m, base, total, share);
    return rounded(
      base.map((x) => x * most),
      total,
    );
  }
  if (least <= total) return rounded(wrapped(m, total), total);
  return rounded(
    m.least.map((x) => (x * total) / least),
    total,
  );
}

/** Each row's height for these widths: its tallest cell's lines and insets, never below `floor`. */
export function rowHeights(
  d: Drawn,
  widths: readonly Emu[],
  floor: number,
  fonts: FontMetricsSource,
): Emu[] {
  const table = pieceAt(d.slide.pieces, d.path)?.table;
  return (table?.rows ?? []).map((row, r) => {
    let tallest = floor;
    for (const [c, cell] of row.cells.entries()) {
      if (cell.hMerge || cell.vMerge || cell.rowSpan > 1) continue;
      const w = sum(widths.slice(c, c + cell.gridSpan));
      const box = { x: 0 as Emu, y: 0 as Emu, w: w as Emu, h: floor as Emu };
      const l = layoutBody(cell.text, box, d.deck, d.slide, { piece: d.path, cell: [r, c] }, fonts);
      if (l.status !== "not_computed") tallest = Math.max(tallest, l.needs);
    }
    return Math.ceil(tallest) as Emu;
  });
}
