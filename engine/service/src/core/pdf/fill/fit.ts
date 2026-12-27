// A text box's value that no viewer cuts, at the largest size its printed cell lets it show. PDFKit lays /V out
// itself at /DA's size, and PDFium and PDF.js do too where the form sets /NeedAppearances, so a value is whole only
// where this drawing and PDFKit's layout both show it. A box that cuts its value, or draws it smaller than the form
// sets, is first grown within the printed cell it sits in, stopping short of printed text and other fields: sideways
// into the room on either side, and a several-line box down or up too, since PDFKit sets its first line from the box's
// top and cuts what falls below. A one-line box then takes the first of these that shows the value whole: one line at
// the floor or above, wrapped there, one line under the floor, wrapped under it. A several-line box keeps its flag and
// takes the grown box that shows the value whole at the largest size, under the floor when no size at or above it
// does. Either is then brought back as far as the value stays whole at that size, the side the value is set against
// first, so the box grows only where and as far as its value needs.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { ObjRef, PdfBox, Rect } from "@agentic-office/types";
import { cellsOf, SLACK, type PageModel, type PdfModel } from "../read/index.ts";
import { frame, place, wrapping, type Drawing } from "./appearance.ts";
import type { DrawFont } from "./fonts.ts";
import { underFloor } from "./layout.ts";

export interface Fit {
  /** The field's one-line box set to wrap: /Ff gains the multi-line bit. */
  readonly wraps: boolean;
  /** The first widget's box grown within its printed cell: its new /Rect and display rectangle. */
  readonly widened: { readonly ref: ObjRef; readonly box: PdfBox; readonly rect: Rect } | null;
  /** A size under the floor the value is drawn at, written into each widget's /DA. */
  readonly below: number | null;
}
/** The value drawn in the form's own box at its own sizes. */
export const AS_IS: Fit = { wraps: false, widened: null, below: null };

/** The widget as its value is drawn: in its grown box, at the size under the floor. */
export function drawnAs(w: WidgetModel, fit: Fit): WidgetModel {
  const wide = fit.widened?.ref === w.ref ? { box: fit.widened.box, rect: fit.widened.rect } : {};
  return { ...w, ...wide, look: fit.below === null ? w.look : { ...w.look, size: fit.below } };
}

/** How far a grown box stays from printed text or another field, and from its cell's lines. */
const CLEAR = 2;
const EDGE = 1;

const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

/** Each page's printed cells, read once however many of its boxes cut their values. */
const cellsRead = new WeakMap<PageModel, Rect[]>();
function cellsOn(page: PageModel): Rect[] {
  const known = cellsRead.get(page);
  if (known !== undefined) return known;
  const cells = cellsOf(page.strokes);
  cellsRead.set(page, cells);
  return cells;
}

/** The smallest printed cell the box sits in. */
const cellOf = (page: PageModel, r: Rect): Rect | undefined =>
  cellsOn(page)
    .filter(
      (c) =>
        c.x0 <= r.x0 + SLACK &&
        c.x1 >= r.x1 - SLACK &&
        c.top <= r.top + SLACK &&
        c.bottom >= r.bottom - SLACK,
    )
    .sort((a, b) => a.x1 - a.x0 - (b.x1 - b.x0))[0];

/**
 * What a grown box may not reach over: the page's other fields and its printed text, by span, since a line can join
 * words printed at two heights (a cell's label and a box's caption beside it).
 */
function blocksOn(model: PdfModel, page: PageModel, w: WidgetModel): Rect[] {
  const others = (model.form?.fields ?? [])
    .flatMap((f) => f.widgets)
    .filter((o) => o.page === w.page && o.ref !== w.ref)
    .map((o) => o.rect);
  const text = page.lines.filter((l) => !l.invisible).flatMap((l) => l.spans.map((s) => s.rect));
  return [...others, ...text];
}

/** Sideways within the cell to EDGE from its lines, each side CLEAR short of what it meets. */
function sideways(r: Rect, cell: Rect, blocks: readonly Rect[]): Rect {
  const met = (x0: number, x1: number): Rect[] =>
    blocks.filter((b) => overlaps({ ...r, x0, x1 }, b));
  const left = met(Math.min(r.x0, cell.x0 + EDGE), r.x0);
  const right = met(r.x1, Math.max(r.x1, cell.x1 - EDGE));
  const x0 =
    left.length === 0
      ? Math.min(r.x0, cell.x0 + EDGE)
      : Math.min(r.x0, Math.max(...left.map((b) => b.x1)) + CLEAR);
  const x1 =
    right.length === 0
      ? Math.max(r.x1, cell.x1 - EDGE)
      : Math.max(r.x1, Math.min(...right.map((b) => b.x0)) - CLEAR);
  return { ...r, x0, x1 };
}

/** Down and up within the cell to EDGE from its lines, each edge CLEAR short of what it meets. */
function upright(r: Rect, cell: Rect, blocks: readonly Rect[]): Rect {
  const met = (top: number, bottom: number): Rect[] =>
    blocks.filter((b) => overlaps({ ...r, top, bottom }, b));
  const above = met(Math.min(r.top, cell.top + EDGE), r.top);
  const below = met(r.bottom, Math.max(r.bottom, cell.bottom - EDGE));
  const top =
    above.length === 0
      ? Math.min(r.top, cell.top + EDGE)
      : Math.min(r.top, Math.max(...above.map((b) => b.bottom)) + CLEAR);
  const bottom =
    below.length === 0
      ? Math.max(r.bottom, cell.bottom - EDGE)
      : Math.max(r.bottom, Math.min(...below.map((b) => b.top)) - CLEAR);
  return { ...r, top, bottom };
}

/** Whether a box so much wider and taller is another one to who looks at it. */
export const isGrown = (wider: number, taller: number): boolean => wider >= 1 || taller >= 0.2;

/** The widget's box grown within its printed cell, sideways and, when `tall`, upright; null when it cannot grow. */
function grown(model: PdfModel, w: WidgetModel, tall: boolean): Fit["widened"] {
  const page = model.pages.find((p) => p.key === w.page);
  if (page === undefined || page.rotate !== 0 || w.look.rotate !== 0) return null;
  const r = w.rect;
  const cell = cellOf(page, r);
  if (cell === undefined) return null;
  const blocks = blocksOn(model, page, w);
  const wide = sideways(r, cell, blocks);
  const rect = tall ? upright(wide, cell, blocks) : wide;
  if (!isGrown(rect.x1 - rect.x0 - (r.x1 - r.x0), rect.bottom - rect.top - (r.bottom - r.top))) return null;
  const [x0, y0, x1, y1] = w.box;
  const box: PdfBox = [
    Math.min(x0, x1) + rect.x0 - r.x0,
    Math.min(y0, y1) - (rect.bottom - r.bottom),
    Math.max(x0, x1) + rect.x1 - r.x1,
    Math.max(y0, y1) + (r.top - rect.top),
  ];
  return { ref: w.ref, box, rect };
}

type Placed = ReturnType<typeof place>;
type Grown = NonNullable<Fit["widened"]>;
const asTry = (g: Fit["widened"]): Fit[] =>
  g === null ? [] : [{ wraps: false, widened: g, below: null }];

type Side = "top" | "bottom" | "x0" | "x1";

/** How far a grown box's side may come back to the form's box's. */
const roomOf = (form: Grown["rect"], g: Grown["rect"], side: Side): number =>
  side === "top" || side === "x0" ? form[side] - g[side] : g[side] - form[side];

/** To a thousandth of a point, so a side brought all the way back is the form's own number. */
const thousandth = (n: number): number => Math.round(n * 1000) / 1000;

/** The grown box with one side brought `by` back toward the form's box. */
function back(g: Grown, side: Side, by: number): Grown {
  const [x0, y0, x1, y1] = g.box;
  const box: PdfBox =
    side === "top"
      ? [x0, y0, x1, thousandth(y1 - by)]
      : side === "bottom"
        ? [x0, thousandth(y0 + by), x1, y1]
        : side === "x0"
          ? [thousandth(x0 + by), y0, x1, y1]
          : [x0, y0, thousandth(x1 - by), y1];
  const shift = side === "top" || side === "x0" ? by : -by;
  return { ...g, box, rect: { ...g.rect, [side]: thousandth(g.rect[side] + shift) } };
}

/**
 * The sides brought back, each group together: the top, as a several-line value starts at the box's top; the bottom;
 * then the side the value is set against, so it stays where the form put it, a centred value's two sides at once.
 */
const SIDES: Readonly<Record<0 | 1 | 2, readonly (readonly Side[])[]>> = {
  0: [["top"], ["bottom"], ["x0"], ["x1"]],
  1: [["top"], ["bottom"], ["x0", "x1"], ["x0"], ["x1"]],
  2: [["top"], ["bottom"], ["x1"], ["x0"]],
};

/**
 * The grown box with each side brought back toward the form's while the value stays whole at `size`: a box grown up
 * more than it needs moves a several-line value up its cell, one grown down or sideways more than it needs covers its
 * cell's room for nothing, and one grown toward the side its value is set against moves the value.
 */
function trimmed(
  font: DrawFont,
  field: FieldModel,
  w: WidgetModel,
  d: Drawing,
  t: Fit,
  size: number,
): Fit {
  const holds = (f: Fit): boolean => {
    const p = place(font, f.wraps ? wrapping(field) : field, drawnAs(w, f), d);
    return p.cut === null && p.size >= size - 0.05;
  };
  let best = t;
  for (const sides of SIDES[w.look.quadding]) {
    const g = best.widened;
    if (g === null) return best;
    const room = Math.min(...sides.map((side) => roomOf(w.rect, g.rect, side)));
    for (let by = 0.5; by < room + 0.5; by += 0.5) {
      const step = Math.min(by, room);
      const next: Fit = {
        ...best,
        widened: sides.reduce((at, side) => back(at, side, step), g),
      };
      if (!holds(next)) break;
      best = next;
    }
  }
  // A box set to wrap may need no more room than the form's box gives: then it is not widened at all.
  const g = best.widened;
  const sides: readonly Side[] = ["top", "bottom", "x0", "x1"];
  const formBox = g !== null && sides.every((side) => roomOf(w.rect, g.rect, side) < 1e-3);
  return formBox ? { ...best, widened: null } : best;
}

/**
 * A several-line box keeps its flag: of its box grown sideways, and grown upright too, the one that shows the value
 * whole at the largest size, when it beats the form's box, grown no more than that size needs. When none shows it
 * whole at or above the floor, the largest size under it at which one of those boxes does, the form's box first.
 */
function severalFit(
  model: PdfModel,
  font: DrawFont,
  field: FieldModel,
  w: WidgetModel,
  d: Drawing & { readonly kind: "text" },
  c: { readonly may: boolean; readonly was: Placed },
): Fit {
  const grownTries = c.may
    ? [...asTry(grown(model, w, false)), ...asTry(grown(model, w, true))]
    : [];
  let best: { readonly fit: Fit; readonly size: number } | null = null;
  for (const t of grownTries) {
    const p = place(font, field, drawnAs(w, t), d);
    const beat = best?.size ?? (c.was.cut === null ? c.was.size : 0);
    if (p.cut === null && p.size > beat + 0.05) best = { fit: t, size: p.size };
  }
  if (best !== null) return trimmed(font, field, w, d, best.fit, best.size);
  if (c.was.cut === null || field.lockedBy.length > 0 || field.kind !== "text") return AS_IS;
  const top = w.look.size > 0 ? w.look.size : c.was.size;
  for (const t of [AS_IS, ...grownTries]) {
    const below = underFloor(font, frame(drawnAs(w, t)).box, d.text, top, true);
    if (below !== null && below > (best?.size ?? 0) + 0.05)
      best = { fit: { ...t, below }, size: below };
  }
  return best === null ? AS_IS : trimmed(font, field, w, d, best.fit, best.size);
}

/** A one-line box: grown sideways, set to wrap, or a size under the floor, the first that shows it whole. */
function lineFit(
  model: PdfModel,
  font: DrawFont,
  field: FieldModel,
  w: WidgetModel,
  d: Drawing & { readonly kind: "text" },
  c: { readonly may: boolean; readonly was: Placed },
): Fit {
  const wide = c.may ? grown(model, w, false) : null;
  const whole = (t: Fit): Placed =>
    place(font, t.wraps ? wrapping(field) : field, drawnAs(w, t), d);
  const trim = (t: Fit | undefined): Fit =>
    t === undefined ? AS_IS : trimmed(font, field, w, d, t, whole(t).size);
  // Whole already, at a size under the form's: only a wider box draws it larger.
  if (c.was.cut === null)
    return trim(
      asTry(wide).find((t) => {
        const p = whole(t);
        return p.cut === null && p.size > c.was.size + 0.05;
      }),
    );
  const wraps = c.may && field.kind === "text";
  const tries: Fit[] = [
    ...asTry(wide),
    ...(wraps ? [{ wraps: true, widened: wide, below: null }] : []),
  ];
  // An automatic size already shrinks to its box; a size a signature locks stays. A combo keeps 70% of its size, as
  // its box's width holds the combo's arrow too.
  if (w.look.size > 0 && field.lockedBy.length === 0 && field.kind === "text") {
    const box = frame(drawnAs(w, { ...AS_IS, widened: wide })).box;
    const one = underFloor(font, box, d.text, w.look.size, false);
    const two = wraps ? underFloor(font, box, d.text, w.look.size, true) : null;
    if (one !== null) tries.push({ wraps: false, widened: wide, below: one });
    if (two !== null) tries.push({ wraps: true, widened: wide, below: two });
  }
  return trim(tries.find((t) => whole(t).cut === null));
}

/**
 * How a text or combo field's value is made whole in every viewer at the largest size its printed cell allows, judged
 * on its first widget; `may` on a form with no signature and no XFA layer, the only one whose box may be grown or set
 * to wrap.
 */
export function fitOf(
  model: PdfModel,
  font: DrawFont,
  field: FieldModel,
  d: Drawing,
  may: boolean,
): Fit {
  const w = field.widgets[0];
  const f = field.flags;
  if (w === undefined || d.kind !== "text" || (field.kind !== "text" && field.kind !== "combo"))
    return AS_IS;
  // An emptied field shows nothing to fit: its box stays as the form drew it.
  if (f.comb || f.password || f.fileSelect || f.richText || d.text.trim() === "") return AS_IS;
  const was = place(font, field, w, d);
  if (was.cut === null && !(w.look.size > 0 && was.size < w.look.size - 0.05)) return AS_IS;
  if (f.multiline) return severalFit(model, font, field, w, d, { may, was });
  return lineFit(model, font, field, w, d, { may, was });
}

/** How far beside a box printed text still counts as printed around it: an inch. */
const BESIDE = 72;

/**
 * The size of the text printed level with a box, the nearest within an inch beside it, when `size`, the size viewers
 * show the value at, is at least a point under it; else null.
 */
export function printedBeside(model: PdfModel, w: WidgetModel, size: number): number | null {
  const page = model.pages.find((p) => p.key === w.page);
  const r = w.rect;
  const gap = (s: Rect): number => {
    if (s.x1 <= r.x0) return r.x0 - s.x1;
    return s.x0 >= r.x1 ? s.x0 - r.x1 : Infinity;
  };
  const level = (page?.lines ?? [])
    .filter((l) => !l.invisible)
    .flatMap((l) => l.spans)
    .filter((s) => {
      const mid = (s.rect.top + s.rect.bottom) / 2;
      return mid > r.top && mid < r.bottom && gap(s.rect) <= BESIDE;
    })
    .sort((a, b) => gap(a.rect) - gap(b.rect))[0];
  return level !== undefined && size <= level.size - 1 ? Math.round(level.size * 10) / 10 : null;
}
