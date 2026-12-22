// How a composed op's pieces fit their place, found in this order: as asked, at the size the deck's cards take or over;
// laid out another way (ways.ts); in the room over and under the place that the slide leaves free (room.ts); and last
// with smaller words, down to the least a card's are written at (pieces/house.ts). At each the largest scale that fits is
// taken, at which every row's parts need no more than the height there is (and, where one exists, at which no heading or
// label leaves one short word alone).
import type { Emu } from "@agentic-office/types";
import { measured, type LineKit } from "../line-up.ts";
import { frameNeeds, isFramePart, type FrameSized } from "./frames.ts";
import { across, type Part } from "./grid.ts";
import { GAP, scalesFor, TIGHT_GAP } from "./looks.ts";
import type { ComposeCtx, RowSized, Trial } from "./model.ts";
import { cardNeeds, type PartAt, type Sized } from "./needs.ts";
import type { Piece } from "./pieces.ts";
import { higher } from "./room.ts";
import { stepsNeeds, type StepsSized } from "./steps.ts";
import { titleSpec } from "./titles.ts";
import { piecesIn, waysOf, type Way } from "./ways.ts";
import { bodyFace } from "./widths.ts";

/** The op's parts laid out as rows, each part's left and width. */
function layoutOf(c: ComposeCtx, parts: readonly Part[]): PartAt[][] {
  const gap = c.op.gap ?? GAP;
  const rows = c.op.rows ?? [];
  return rows.map((_, r) => {
    const own = parts.filter((p) => p.row === r);
    return across(own, c.at.box.x, c.at.box.w, gap).map(([x, w], i) => ({
      part: own[i] as Part,
      x,
      w,
    }));
  });
}

/** Every row at scale k, measured; or why the text could not be measured. */
function trial(
  c: ComposeCtx,
  layout: readonly (readonly PartAt[])[],
  pieces: readonly Piece[],
  k: number,
): Trial | string {
  const kit: LineKit = { w: c.w, slide: c.at.slide.slide, x: c.x };
  const face = bodyFace(c.w, c.at.slide.slide);
  const gap = c.op.gap ?? GAP;
  const cards = layout.flat().filter((a) => a.part.arrange !== "timeline" && !isFramePart(a.part));
  const sized = cardNeeds(kit, cards, pieces, k, face, c.at.box.h, c.op.gap, c.tight);
  if (typeof sized === "string") return sized;
  const rowsIn = c.op.rows ?? [];
  const titles = rowsIn.map((r) => (r.title === null ? null : titleSpec(r.title, c.at.box.w, k)));
  const ls = titles.some((t) => t !== null)
    ? measured(
        kit,
        titles.flatMap((t) => (t === null ? [] : [t])),
      )
    : [];
  if (typeof ls === "string") return ls;
  let t = 0;
  const rows: RowSized[] = [];
  for (const [r, parts] of layout.entries()) {
    const own: (Sized | StepsSized | FrameSized)[] = [];
    for (const at of parts) {
      if (isFramePart(at.part)) {
        const f = frameNeeds(c, at, k);
        if (typeof f === "string") return f;
        own.push(f);
        continue;
      }
      if (at.part.arrange !== "timeline") {
        const s = sized.find((x) => x.part === at.part);
        if (s !== undefined) own.push(s);
        continue;
      }
      const s = stepsNeeds(
        kit,
        at,
        at.part.pieces.map((j) => pieces[j] as Piece),
        k,
        face,
      );
      if (typeof s === "string") return s;
      own.push(s);
    }
    const tl = titles[r] === null ? null : (ls[t++] ?? null);
    const titleH = tl === null ? 0 : tl.needs + Math.round(gap / 2);
    const natural = titleH + Math.max(0, ...own.map((s) => s.natural));
    rows.push({
      title: rowsIn[r]?.title ?? null,
      titleH,
      parts: own,
      natural,
      share: rowsIn[r]?.share ?? null,
    });
  }
  const total = rows.reduce((s, r) => s + r.natural, 0) + gap * (rows.length - 1);
  const widows = sized.flatMap((s) => s.widows);
  const broken = rows.some((row) => row.parts.some((p) => "broken" in p && p.broken));
  return { k, rows, total, widows, broken };
}

/** Whether a trial is one to draw: no higher than its place, and with every word whole where `whole` asks for it. */
const fitsIn = (t: Trial | string, height: number, whole: boolean): t is Trial =>
  typeof t !== "string" && t.total <= height && !(whole && t.broken);

/**
 * The scale chosen of `scales`: the largest that fits, a smaller one near it when that one leaves a word alone; the
 * last one's trial when none fits.
 */
function choose(
  run: (k: number) => Trial | string,
  height: number,
  scales: readonly number[],
  whole: boolean,
): Trial | string {
  const fits = (t: Trial | string): t is Trial => fitsIn(t, height, whole);
  let at = scales.length - 1;
  let best = run(scales[at] ?? 1);
  if (typeof best === "string") return best;
  if (fits(best))
    while (at > 0) {
      const up = run(scales[at - 1] ?? 1);
      if (!fits(up)) break;
      best = up;
      at--;
    }
  if (!fits(best) || best.widows.length === 0) return best;
  // One step smaller at most: a word left alone costs less than type a fifth smaller, and the receipt names it.
  const next = scales[at + 1];
  const t = next === undefined ? best : run(next);
  return fits(t) && t.widows.length === 0 ? t : best;
}

/** Pieces in their place: the op with the place and the look they take, the way they are laid out, and their trial. */
export interface Settled {
  readonly c: ComposeCtx;
  readonly way: Way;
  /** The pieces as that way draws them. */
  readonly pieces: readonly Piece[];
  readonly t: Trial;
  /** Whether they fit; where not, `t` is what they need at the least size, laid the way that needs the least. */
  readonly fits: boolean;
  /** Their words are at the size the deck's cards take, or over. */
  readonly own: boolean;
}

/** The op laid out this way in this place: tight, less space between its pieces, but where badges stand out over them. */
function laidIn(c: ComposeCtx, at: ComposeCtx["at"], way: Way): ComposeCtx {
  const badged = c.op.shapes.some((s) => s.slots?.badge != null);
  const gap = c.op.gap ?? (way.tight && !badged ? (TIGHT_GAP as Emu) : null);
  return { ...c, at, tight: way.tight, op: { ...c.op, gap } };
}

/** How the pieces fit their place, or why their text could not be measured. */
export function settle(c: ComposeCtx, parts: readonly Part[], pieces: readonly Piece[]): Settled | string {
  const scales = scalesFor(c.w, c.at);
  const ways = waysOf(parts);
  const run = (at: ComposeCtx["at"], way: Way, k: number): Trial | string => {
    const own = laidIn(c, at, way);
    return trial(own, layoutOf(own, way.parts), piecesIn(parts, way, pieces), k);
  };
  const done = (at: ComposeCtx["at"], way: Way, t: Trial, own: boolean): Settled => ({
    c: laidIn(c, at, way),
    way,
    pieces: piecesIn(parts, way, pieces),
    t,
    fits: true,
    own,
  });
  const grown = higher(c.w, c.at);
  const places = grown === null ? [c.at] : [c.at, grown];
  const at = places.at(-1) ?? c.at;
  const first = run(c.at, { parts, tight: false }, scales.own.at(-1) ?? 1);
  if (typeof first === "string") return first;
  // Every word whole first, in any way; a word no way holds whole breaks in the ways as asked.
  for (const whole of [true, false]) {
    const tried = whole ? ways : ways.filter((way) => way.parts === parts);
    for (const p of places)
      for (const way of tried) {
        const t = choose((k) => run(p, way, k), p.box.h, scales.own, whole);
        if (fitsIn(t, p.box.h, whole)) return done(p, way, t, true);
      }
    for (const k of scales.less)
      for (const way of tried) {
        const t = run(at, way, k);
        if (fitsIn(t, at.box.h, whole)) return done(at, way, t, false);
      }
  }
  const least = scales.less.at(-1) ?? scales.own.at(-1) ?? 1;
  const all = ways.flatMap((way) => {
    const t = run(at, way, least);
    return typeof t === "string" ? [] : [{ way, t }];
  });
  const [best] = all.sort((x, y) => Number(x.t.broken) - Number(y.t.broken) || x.t.total - y.t.total);
  if (best === undefined) return "no way to lay it out was measured";
  return { ...done(at, best.way, best.t, false), fits: false };
}

/** Whether these pieces, laid out this way in this place, fit it at scale k. */
export function fitsAt(s: Settled, pieces: readonly Piece[]): boolean {
  const t = trial(s.c, layoutOf(s.c, s.way.parts), pieces, s.t.k);
  return typeof t !== "string" && t.total <= s.c.at.box.h;
}
