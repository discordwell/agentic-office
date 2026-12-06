// A box its words leave half empty: a filled shape that is no placeholder, at least an inch tall, whose text and the
// shapes inside it (a marker, an icon, bars) cover under half its height, the bare part on one side; or under a third
// when they sit centred down it, which reads as meant (a process box's two lines). One flag a slide, on the emptiest
// box, naming how many others are thin.
import type { Box } from "@agentic-office/types";
import type { BodyFit } from "../fit/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import type { LookFlag } from "./look.ts";

const IN = 914_400;
/** A box shorter than this is a chip, a badge or a row of a list, whose emptiness a reader does not see. */
const TALL = IN;
/** Under this share of its height a box reads as half empty; under THIRD when its words sit centred down it. */
const HALF = 0.5;
const THIRD = 1 / 3;
/** Words this close to equal gaps above and below, as a share of the box's height, sit centred. */
const CENTRED = 0.1;
/** 0.02 in: a shape this far past a box's edge still sits inside it. */
const EDGE = 18_288;

const filled = (p: PieceModel): boolean =>
  p.fill !== "none" && (p.fill !== "inherited" || p.style?.fill != null);

const inside = (b: Box, box: Box): boolean =>
  b.x >= box.x - EDGE &&
  b.y >= box.y - EDGE &&
  b.x + b.w <= box.x + box.w + EDGE &&
  b.y + b.h <= box.y + box.h + EDGE;

/** The share of `p`'s height its words and the shapes inside it cover when that is thin; else, or with no laid-out
 * text, null. */
function covers(
  p: PieceModel,
  path: readonly number[],
  siblings: readonly PieceModel[],
  bodies: ReadonlyMap<string, BodyFit>,
): number | null {
  const body = bodies.get(path.join("."));
  const c = body?.layout.covered;
  if (body === undefined || c == null) return null;
  let top = body.box.y + c.y;
  let bottom = top + c.h;
  for (const o of siblings) {
    if (o === p || o.hidden || !inside(o.box, p.box)) continue;
    top = Math.min(top, o.box.y);
    bottom = Math.max(bottom, o.box.y + o.box.h);
  }
  const above = top - p.box.y;
  const below = p.box.y + p.box.h - bottom;
  const share = (bottom - top) / p.box.h;
  return share < (Math.abs(above - below) <= CENTRED * p.box.h ? THIRD : HALF) ? share : null;
}

/** The emptiest thin box on the slide, and how many others are thin; null when none is. */
export function sparseBox(
  slide: SlideModel,
  bodies: ReadonlyMap<string, BodyFit>,
): { readonly path: readonly number[]; readonly flag: LookFlag } | null {
  const found: { path: readonly number[]; share: number }[] = [];
  const visit = (level: readonly PieceModel[], base: readonly number[]): void =>
    level.forEach((p, i) => {
      const path = [...base, i];
      visit(p.children, path);
      if (p.placeholder !== null || p.hidden || p.box.h < TALL || !filled(p)) return;
      if (p.kind !== "shape" && p.kind !== "text") return;
      const share = covers(p, path, level, bodies);
      if (share !== null) found.push({ path, share });
    });
  visit(slide.pieces, []);
  const worst = [...found].sort((a, b) => a.share - b.share)[0];
  if (worst === undefined) return null;
  const fills = Math.round(worst.share * 100);
  return { path: worst.path, flag: { flag: "sparse_box", fills, others: found.length - 1 } };
}
