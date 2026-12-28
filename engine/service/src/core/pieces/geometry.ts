// What a slide's fit and geometry say about each piece: its text body's FitFact, and the flags for overflow,
// overlap with the piece behind it, a place off the slide, a table past its place, and an empty placeholder. A face drawn with a
// substitute makes the fit approximate, and an approximate fit never overflows. A text piece whose chain gives
// no box has no layout from core/fit; it reads not_computed, "no box".
import type { DeckFlag, FitFact, FontMetricsSource, FontShown } from "@agentic-office/contracts";
import { wholeEmu, type AnchorId } from "@agentic-office/types";
import { fitSlide, frameOf, intersect, type BodyFit, type PieceExtent, type SlideFit } from "../fit/index.ts";
import { fillCrop, shownOf } from "../pml/crop.ts";
import type { DeckModel, PieceModel, SlideModel } from "../pml/index.ts";
import { pictureAside } from "./aside.ts";
import { wideColumn } from "./columns.ts";
import { densePieces } from "./dense.ts";
import { houseFloor } from "./house.ts";
import { halfEmpty, smallType } from "./look.ts";
import { titleBreak } from "./title-lines.ts";
import { hasText } from "./members.ts";
import { bodyWays } from "./body-ways.ts";
import { insideOf } from "./inside.ts";
import { footUnder, pastPlace } from "./past-place.ts";
import { sparseBox } from "./sparse.ts";
import { smallShrink } from "./shrink.ts";

export interface PieceGeometry {
  readonly fit: FitFact | null;
  readonly flags: readonly DeckFlag[];
}

/** "Carlito 1.103" reads "Carlito": the view names the face, the bundle its version. */
export const faceShown = (f: FontShown): FontShown => ({
  ...f,
  drawnWith: f.drawnWith.replace(/\s+[\d.]+$/u, ""),
});

const key = (path: readonly number[]): string => path.join(".");

const hasTextBody = (p: PieceModel): boolean => p.text?.paragraphs.some(hasText) ?? false;

function extents(level: readonly PieceExtent[], out = new Map<string, PieceExtent>()) {
  for (const p of level) {
    out.set(key(p.path), p);
    extents(p.members, out);
  }
  return out;
}

function factOf(
  b: BodyFit | undefined,
  anchor: AnchorId,
  slide: number,
  piece: PieceModel,
): FitFact {
  if (b === undefined)
    return {
      anchor,
      slide,
      status: "not_computed",
      needs: null,
      has: piece.box.h,
      lines: null,
      before: null,
      metrics: "approximate",
      faces: [],
      autofit: "none",
      overlaps: [],
      offSlide: null,
      why: "no box",
    };
  const l = b.layout;
  return {
    anchor,
    slide,
    status: l.status,
    needs: l.status === "not_computed" ? null : l.needs,
    has: l.has,
    lines: l.status === "not_computed" ? null : l.lines.reduce((s, n) => s + n, 0),
    before: null,
    metrics: l.metrics,
    faces: l.faces.map(faceShown),
    autofit: b.autofit,
    overlaps: [],
    offSlide: null,
    why: l.why,
    ...blankPast(l),
  };
}

/** The empty lines after a body's words that run past its box, where its words fit. */
function blankPast(l: BodyFit["layout"]): Pick<FitFact, "blankEnd"> {
  const past = l.blankEnd === null ? 0 : l.blankEnd.needs - l.has;
  return l.blankEnd === null || past <= 0 ? {} : { blankEnd: { lines: l.blankEnd.lines, past: wholeEmu(past) } };
}

function fitFlags(f: FitFact): DeckFlag[] {
  const over = f.needs === null ? null : wholeEmu(f.needs - f.has);
  if (f.status === "overflows" && f.needs !== null && over !== null)
    return [{ flag: "overflows", by: over, needs: f.needs }];
  if (f.status === "may_overflow")
    return [
      {
        flag: "may_overflow",
        by: over !== null && over > 0 ? over : null,
        why: f.metrics === "approximate" ? "approximate" : "near_edge",
      },
    ];
  return [];
}

/** A distortion a reader sees: the frame's aspect against the shown part of the image, past 4% (inferred). */
const STRETCH = 1.04;

/** Whether a piece's own sides are those of its box, each to a rounding of the file's whole units. */
const sameSize = (a: { readonly w: number; readonly h: number }, b: { readonly w: number; readonly h: number }): boolean =>
  Math.abs(a.w - b.w) <= 2 && Math.abs(a.h - b.h) <= 2;

/** A picture drawn at another aspect than the part of its image it shows. */
export function stretched(slide: SlideModel, path: readonly number[], p: PieceModel): Extract<DeckFlag, { readonly flag: "stretched" }>[] {
  const px = p.picture?.pixels;
  if (p.kind !== "picture" || px == null || p.box.w <= 0 || p.box.h <= 0) return [];
  const c = p.picture?.crop ?? { l: 0, t: 0, r: 0, b: 0 };
  const { w, h } = shownOf(px, c);
  if (w <= 0 || h <= 0) return [];
  // Its own sides, which a turn leaves as they are, where the box of a turned piece is the one around its corners.
  const frame = frameOf(slide, path, p);
  const ratio = frame.w / frame.h / (w / h);
  if (ratio < STRETCH && 1 / ratio < STRETCH) return [];
  // An image that does not change along the way it is stretched draws as it would at its own aspect.
  const even = p.picture?.even ?? null;
  if (even === "both" || even === (ratio > 1 ? "across" : "down")) return [];
  const by = Math.round(Math.max(ratio, 1 / ratio) * 100) / 100;
  const wide = ratio > 1;
  const fits = wide ? p.box.w / ratio : p.box.h * ratio;
  return [{ flag: "stretched", by, wide, crop: fillCrop(frame, px, c), ...(p.rotation === 0 && sameSize(frame, p.box) ? { fits: wholeEmu(fits) } : {}) }];
}

/**
 * The look flags of one slide's pieces (look.ts): a title's break, where its content ends, small type, a lone picture
 * off its area's middle, a table's wide column of short text, a box its words leave half empty (a group's member too),
 * and composed pieces whose words are small.
 */
function lookFlags(
  deck: DeckModel,
  slide: SlideModel,
  fonts: FontMetricsSource,
  bodies: ReadonlyMap<string, BodyFit>,
  out: ReadonlyMap<string, { flags: DeckFlag[] }>,
): void {
  for (const [i, p] of slide.pieces.entries()) {
    const t = titleBreak(deck, slide, p, [i], bodies.get(key([i])), fonts);
    if (t !== null) out.get(key([i]))?.flags.push(t);
  }
  const empty = halfEmpty(deck, slide, bodies);
  if (empty !== null) out.get(key([empty.index]))?.flags.push(empty.flag);
  const small = smallType(deck, slide, bodies);
  if (small !== null) out.get(key([small.index]))?.flags.push(small.flag);
  const aside = pictureAside(deck, slide);
  if (aside !== null) out.get(key([aside.index]))?.flags.push(aside.flag);
  for (const [i, p] of slide.pieces.entries()) {
    const wide = p.table === null ? null : wideColumn({ deck, slide, path: [i] }, fonts);
    if (wide !== null) out.get(key([i]))?.flags.push(wide);
  }
  const sparse = sparseBox(slide, bodies);
  if (sparse !== null) out.get(key(sparse.path))?.flags.push(sparse.flag);
  const dense = densePieces(deck, slide, houseFloor(deck), bodies, fonts);
  if (dense !== null) out.get(key([dense.index]))?.flags.push(dense.flag);
}

/** Each piece's fit and geometry flags on one slide, by spTree path, with the anchors the deck's map gives. `fit`: the slide's own, where it is made already. */
export function slideGeometry(
  deck: DeckModel,
  slide: SlideModel,
  number: number,
  fonts: FontMetricsSource,
  anchorOf: (path: readonly number[]) => AnchorId | null,
  fit: SlideFit = fitSlide(deck, slide, fonts),
): ReadonlyMap<string, PieceGeometry> {
  const byPath = extents(fit.pieces);
  const bodies = new Map(
    fit.bodies.filter((b) => b.cell === undefined).map((b) => [key(b.path), b]),
  );
  const out = new Map<string, { fit: FitFact | null; flags: DeckFlag[] }>();
  const walk = (pieces: readonly PieceModel[], base: readonly number[]): void =>
    pieces.forEach((p, i) => {
      const path = [...base, i];
      const anchor = anchorOf(path);
      const flags: DeckFlag[] = [];
      let fact: FitFact | null = null;
      if (anchor !== null && p.text !== null && hasTextBody(p)) {
        const body = bodies.get(key(path));
        fact = factOf(body, anchor, number, p);
        flags.push(
          ...fitFlags(fact).map((f) =>
            f.flag === "overflows" && body !== undefined && p.text !== null
              ? {
                  ...f,
                  ...bodyWays(deck, slide, path, p.text, body.box, fonts, p.placeholder?.type ?? null),
                }
              : f,
          ),
        );
      }
      if (p.placeholder !== null && p.kind === "text" && !hasTextBody(p))
        flags.push({ flag: "empty_placeholder" });
      flags.push(...stretched(slide, path, p));
      const shrunk = smallShrink(deck, slide, p, path);
      if (shrunk !== null) flags.push({ flag: "shrunk_small", ...shrunk });
      out.set(key(path), { fit: fact, flags });
      walk(p.children, path);
    });
  walk(slide.pieces, []);
  for (const o of fit.overlaps) {
    const front = out.get(key(o.front));
    const other = anchorOf(o.back);
    const [a, b] = [byPath.get(key(o.front)), byPath.get(key(o.back))];
    const i = a?.extent == null || b?.extent == null ? null : intersect(a.extent, b.extent);
    if (front === undefined || other === null || a === undefined || b === undefined || i === null) continue;
    front.flags.push({ flag: "overlaps", other, w: i.w, h: i.h, covers: o.covers, ...insideOf(a, b) });
    if (front.fit !== null)
      front.fit = {
        ...front.fit,
        overlaps: [...front.fit.overlaps, { other, covers: o.covers, added: false }],
      };
  }
  lookFlags(deck, slide, fonts, bodies, out);
  for (const [i, p] of slide.pieces.entries()) {
    const drawn = byPath.get(key([i]))?.box;
    const met = fit.overlaps.flatMap(({ front, back }) => (key(front) === key([i]) ? [back] : key(back) === key([i]) ? [front] : []));
    const under = footUnder(met.flatMap((x) => (x.length === 1 ? (slide.pieces[x[0] ?? -1] ?? []) : [])), p.box.y);
    const past = p.table === null || drawn === undefined ? null : pastPlace(deck, slide, [i], p, drawn, fonts, under);
    if (past !== null) out.get(key([i]))?.flags.push(past);
  }
  for (const s of fit.offSlide) {
    const g = out.get(key(s.path));
    const far = [...s.sides].sort((x, y) => y.by - x.by)[0];
    if (g === undefined || far === undefined) continue;
    // A viewer never sees text wholly off the slide, so whether it fits says nothing.
    if (s.wholly)
      g.flags = g.flags.filter((f) => f.flag !== "overflows" && f.flag !== "may_overflow");
    g.flags.push({ flag: "off_slide", side: far.side, by: far.by, wholly: s.wholly });
    if (s.wholly) g.fit = null;
    else if (g.fit !== null)
      g.fit = { ...g.fit, offSlide: { by: far.by, side: far.side, added: false } };
  }
  return out;
}

export const geometryKey: (path: readonly number[]) => string = key;
