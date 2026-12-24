// What a note's or a field's own look (/AP) draws on a PDF's page, which is all that some programs write of it: a ground
// that hides what is printed under it, and where its words stand.
import type { ObjRef, Rect } from "@agentic-office/types";
import { IDENTITY, point, times, walkContent, type Matrix } from "../../core/pdf/content/walk.ts";
import { opsOf } from "../../core/pdf/form/index.ts";
import { arrayOf, dictOf, nameOf, numOf, pdfRef, refOf, type ObjectDoc, type PdfValue } from "../../core/pdf/objects/index.ts";
import { at, boxOf, catalogOf, resolve, toDisplay, type PageModel } from "../../core/pdf/read/index.ts";

/** The share of its look a filled rectangle takes that is the ground, and not a rule or a mark on it. */
const GROUND = 0.8;

const numbersOf = (doc: ObjectDoc, v: PdfValue | null): number[] => (arrayOf(v) ?? []).flatMap((x) => numOf(resolve(doc, x)) ?? []);
const areaOf = (m: Matrix, [x = 0, y = 0, w = 0, h = 0]: readonly number[]): number => {
  const [a, b] = [point(m, x, y), point(m, x + w, y + h)];
  return Math.abs((b.x - a.x) * (b.y - a.y));
};

/** Whether a graphics state lets what is under it through. */
function lets(doc: ObjectDoc, states: PdfValue | null, name: string): boolean {
  const s = at(doc, states, name);
  const blend = nameOf(at(doc, s, "BM"));
  return (numOf(at(doc, s, "ca")) ?? 1) < 1 || (blend !== null && blend !== "Normal") || dictOf(at(doc, s, "SMask")) !== null;
}

/** Whether a look's operators fill a rectangle over most of its box, letting nothing through. */
export function fillsBox(ops: string, box: readonly number[], clear: (state: string) => boolean): boolean {
  const whole = areaOf(IDENTITY, [0, 0, (box[2] ?? 0) - (box[0] ?? 0), (box[3] ?? 0) - (box[1] ?? 0)]);
  const kept: { readonly m: Matrix; readonly thin: boolean }[] = [];
  let [m, thin, widest]: [Matrix, boolean, number] = [IDENTITY, false, 0];
  let nums: number[] = [];
  let name = "";
  for (const t of ops.split(/\s+/u)) {
    if (/^[-+.\d]/u.test(t)) {
      nums.push(Number(t));
      continue;
    }
    if (t.startsWith("/")) {
      name = t.slice(1);
      continue;
    }
    if (t === "q") kept.push({ m, thin });
    else if (t === "Q") ({ m, thin } = kept.pop() ?? { m: IDENTITY, thin: false });
    else if (t === "cm") m = times([nums[0] ?? 1, nums[1] ?? 0, nums[2] ?? 0, nums[3] ?? 1, nums[4] ?? 0, nums[5] ?? 0], m);
    else if (t === "gs") thin = clear(name);
    else if (t === "re") widest = Math.max(widest, areaOf(m, nums.slice(-4)));
    else if (/^(?:f\*?|F|B\*?|b\*?)$/u.test(t)) {
      if (!thin && whole > 0 && widest >= GROUND * whole) return true;
      widest = 0;
    } else if (/^(?:n|S|s)$/u.test(t)) widest = 0;
    nums = [];
  }
  return false;
}

export interface Look {
  readonly data: Uint8Array;
  readonly resources: PdfValue | null;
  readonly box: readonly number[];
  /** What turns its space into the page's; null for one that is turned or moved otherwise than onto its rectangle. */
  readonly onto: Matrix | null;
}

/** An annotation's normal look: one stream, or the one its state names; null for none. */
export function lookOf(doc: ObjectDoc, annot: ObjRef): Look | null {
  const n = dictOf(at(doc, pdfRef(annot), "AP"))?.get("N") ?? null;
  const ref = refOf(resolve(doc, n)?.t === "dict" ? (dictOf(resolve(doc, n))?.get(nameOf(at(doc, pdfRef(annot), "AS")) ?? "") ?? null) : n);
  const data = ref === null ? null : doc.decoded(ref);
  if (ref === null || !(data instanceof Uint8Array)) return null;
  const look = pdfRef(ref);
  const [box, rect] = [numbersOf(doc, at(doc, look, "BBox")), numbersOf(doc, at(doc, pdfRef(annot), "Rect"))];
  const [bx = 0, by = 0, bx1 = 0, by1 = 0] = box;
  const [x = 0, y = 0, x1 = 0, y1 = 0] = rect;
  const [sx, sy] = [Math.abs(x1 - x) / Math.abs(bx1 - bx), Math.abs(y1 - y) / Math.abs(by1 - by)];
  const turned = (arrayOf(at(doc, look, "Matrix")) ?? []).some((_, i, m) => i < 4 && numOf(resolve(doc, m[i])) !== IDENTITY[i]);
  const onto: Matrix | null = turned || !Number.isFinite(sx * sy) ? null : [sx, 0, 0, sy, Math.min(x, x1) - Math.min(bx, bx1) * sx, Math.min(y, y1) - Math.min(by, by1) * sy];
  return { data, resources: at(doc, look, "Resources") ?? at(doc, at(doc, catalogOf(doc), "AcroForm"), "DR"), box, onto };
}

/** How many times as wide as they are high, against their font, an annotation's look sets its letters: a look is fitted to its rectangle, and one drawn for a box of another shape is stretched. */
export function stretchOf(doc: ObjectDoc, annot: ObjRef): number {
  const onto = lookOf(doc, annot)?.onto ?? null;
  return onto === null ? 1 : onto[0] / onto[3];
}

export const hasLook = (doc: ObjectDoc, annot: ObjRef): boolean => lookOf(doc, annot) !== null;

/** Whether the look an annotation has paints a ground of its own. */
export function drawsGround(doc: ObjectDoc, annot: ObjRef): boolean {
  const look = lookOf(doc, annot);
  if (look === null) return false;
  const states = at(doc, look.resources, "ExtGState");
  return fillsBox(opsOf(look.data), look.box, (name) => lets(doc, states, name));
}

/** The share of its size a letter stands above its line. */
const STANDS = 0.7;

/** A run of words an annotation's look draws, on its page. */
export interface DrawnWords {
  /** The part of the run that shows: a look is cut at its own box. */
  readonly rect: Rect;
  /** The room its letters take, shown or not, and their size, in points of the page. */
  readonly wide: number;
  readonly size: number;
  /** How many letters' widths of it lie past the box's right side. */
  readonly past: number;
}

/** Where the words of an annotation's look stand on its page; none where it cannot be told. */
export function wordsDrawn(doc: ObjectDoc, annot: ObjRef, page: PageModel): DrawnWords[] {
  const look = lookOf(doc, annot);
  const box = boxOf(doc, at(doc, pdfRef(annot), "Rect"));
  if (look === null || look.onto === null || box === null || page.rotate !== 0) return [];
  const { onto } = look;
  const inside = toDisplay(page, box);
  const runs: DrawnWords[] = [];
  walkContent(doc, [look.data], look.resources, {
    show: ({ start, width, state, glyphs }) => {
      const m = times(start, onto);
      if (width <= 0 || state.mode === 3 || Math.abs(m[1]) > 0.01 || Math.abs(m[2]) > 0.01) return;
      const [a, b] = [point(m, 0, 0), point(m, width, STANDS * state.size)];
      const r = toDisplay(page, [Math.min(a.x, b.x), Math.min(a.y, b.y), Math.max(a.x, b.x), Math.max(a.y, b.y)]);
      const rect = { x0: Math.max(r.x0, inside.x0), top: Math.max(r.top, inside.top), x1: Math.min(r.x1, inside.x1), bottom: Math.min(r.bottom, inside.bottom) };
      if (rect.x1 > rect.x0 && rect.bottom > rect.top) runs.push({ rect, wide: r.x1 - r.x0, size: (r.bottom - r.top) / STANDS, past: ((r.x1 - inside.x1) * glyphs.length) / (r.x1 - r.x0) });
    },
    mark: () => {},
    paint: () => {},
    enters: () => true,
  });
  return runs;
}
