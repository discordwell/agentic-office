// A box its words leave half empty: a filled shape that is no placeholder, at least an inch tall, whose text and the
// shapes inside it (a marker, an icon, bars) cover under half its height, the bare part on one side; or under a third
// when they sit centred down it, which reads as meant (a process box's two lines); or under a sixth when they are one
// centred line, a label (a flow's step, a tile's name). A lane's head is as high as its lane, so its label is never thin.
// A shape's height is that of the area it gives its words, a diamond's middle half; any words centred in a circle are a label.
// Beside a fuller box of its height, as a row's shorter card, a box is thin under a third too. A box that holds no words
// is no box of words. One flag a slide, on the emptiest box, naming how many others are thin.
import type { Box } from "@agentic-office/types";
import { textAreaInset, type BodyFit } from "../fit/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import type { LookFlag } from "./look.ts";
import { plainText } from "./text.ts";

const IN = 914_400;
/** A box shorter than this is a chip, a badge or a row of a list, whose emptiness a reader does not see. */
const TALL = IN;
/** Under this share of its height a box reads as half empty; under THIRD when its words sit centred down it. */
const HALF = 0.5;
const THIRD = 1 / 3;
/** A single centred line is a label: under this share of the height it reads as lost in its box. */
const SIXTH = 1 / 6;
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

/** Whether two boxes stand side by side as one row: the same top and height, each a card its fullest sets the height of. */
const inRow = (a: Box, b: Box): boolean => Math.abs(a.y - b.y) <= EDGE && Math.abs(a.h - b.h) <= EDGE;

interface Cover {
  readonly share: number;
  /** Under this share the box reads as half empty. */
  readonly least: number;
}

const wordless = (p: PieceModel): boolean => (p.text?.paragraphs ?? []).every((q) => plainText(q).trim() === "");

/** Whether `p` is a lane's head: it stands on a wordless band that is as high and reaches at least as far again past it. */
const headsLane = (p: PieceModel, siblings: readonly PieceModel[]): boolean =>
  siblings.some((o) => o !== p && !o.hidden && wordless(o) && inside(p.box, o.box) && inRow(p.box, o.box) && o.box.w >= 2 * p.box.w);

/** The share of the height `p` gives its words that they and the shapes inside it cover; null for a box with no laid-out text. */
function covers(
  p: PieceModel,
  path: readonly number[],
  siblings: readonly PieceModel[],
  bodies: ReadonlyMap<string, BodyFit>,
): Cover | null {
  const body = bodies.get(path.join("."));
  const c = body?.layout.covered;
  const worded = (p.text?.paragraphs ?? []).filter((q) => plainText(q).trim() !== "");
  if (body === undefined || c == null || worded.length === 0) return null;
  let top = body.box.y + c.y;
  let bottom = top + c.h;
  for (const o of siblings) {
    if (o === p || o.hidden || !inside(o.box, p.box)) continue;
    top = Math.min(top, o.box.y);
    bottom = Math.max(bottom, o.box.y + o.box.h);
  }
  const area = textAreaInset(p, p.box.w, p.box.h);
  const above = top - p.box.y - area.t;
  const below = p.box.y + p.box.h - area.b - bottom;
  const share = (bottom - top) / (p.box.h - area.t - area.b);
  const centred = Math.abs(above - below) <= CENTRED * p.box.h;
  const label = centred && body.layout.words.length === 1;
  if (label && headsLane(p, siblings)) return null;
  return { share, least: label || (centred && p.geometry === "ellipse") ? SIXTH : centred ? THIRD : HALF };
}

/** The emptiest thin box on the slide, and how many others are thin; null when none is. */
export function sparseBox(
  slide: SlideModel,
  bodies: ReadonlyMap<string, BodyFit>,
): { readonly path: readonly number[]; readonly flag: LookFlag } | null {
  const found: { path: readonly number[]; share: number }[] = [];
  const visit = (level: readonly PieceModel[], base: readonly number[]): void => {
    const boxes = level.flatMap((p, i) => {
      const path = [...base, i];
      visit(p.children, path);
      if (p.placeholder !== null || p.hidden || p.box.h < TALL || !filled(p)) return [];
      if (p.kind !== "shape" && p.kind !== "text") return [];
      const cover = covers(p, path, level, bodies);
      return cover === null ? [] : [{ path, box: p.box, ...cover }];
    });
    const thin = boxes.filter((b) => b.share < b.least);
    for (const b of thin) {
      const full = boxes.some((o) => o.share >= o.least && inRow(o.box, b.box));
      // Level with a fuller card, a shorter one's words end higher, as a row's do.
      if (!full || b.share < Math.min(b.least, THIRD)) found.push(b);
    }
  };
  visit(slide.pieces, []);
  const worst = [...found].sort((a, b) => a.share - b.share)[0];
  if (worst === undefined) return null;
  const fills = Math.round(worst.share * 100);
  return { path: worst.path, flag: { flag: "sparse_box", fills, others: found.length - 1 } };
}
