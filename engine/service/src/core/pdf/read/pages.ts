// The page tree: each page in tree order with its boxes, rotation and the attributes it inherits. A page that inherits
// /MediaBox, /CropBox, /Rotate or /Resources says so, because a writer must never copy them down. Display space is the
// crop box with /Rotate applied, origin top left, y down: what PDFium's boxes use.
import { PDF_OPEN_LIMITS } from "@agentic-office/contracts";
import type { ObjRef, PageKey, PdfBox, Rect } from "@agentic-office/types";
import { dictOf, refParts, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import type { Inherited, PageBoxes } from "./model.ts";
import { arrayAt, at, catalogOf, nameAt, numbers, resolve } from "./values.ts";

export interface PageNode {
  readonly ref: ObjRef;
  readonly key: PageKey;
  readonly dict: PdfDict;
  readonly boxes: PageBoxes;
  readonly inherited: readonly Inherited[];
  readonly rotate: 0 | 90 | 180 | 270;
  readonly userUnit: number;
  /** The /Resources the page draws with, its own or inherited. */
  readonly resources: PdfValue | null;
}

const LETTER: PdfBox = [0, 0, 612, 792];
const INHERITABLE: readonly Inherited[] = ["MediaBox", "CropBox", "Rotate", "Resources"];

/** A rectangle as [x0, y0, x1, y1] with x0 <= x1 and y0 <= y1, or null when it is not four numbers. */
export function boxOf(doc: ObjectDoc, value: PdfValue | null | undefined): PdfBox | null {
  const n = numbers(doc, value);
  if (n?.length !== 4) return null;
  const [a = 0, b = 0, c = 0, d = 0] = n;
  return [Math.min(a, c), Math.min(b, d), Math.max(a, c), Math.max(b, d)];
}

function clip(box: PdfBox, to: PdfBox): PdfBox {
  const out: PdfBox = [
    Math.max(box[0], to[0]),
    Math.max(box[1], to[1]),
    Math.min(box[2], to[2]),
    Math.min(box[3], to[3]),
  ];
  return out[0] < out[2] && out[1] < out[3] ? out : to;
}

function rotationOf(n: number | null): 0 | 90 | 180 | 270 {
  const r = (((Math.round((n ?? 0) / 90) * 90) % 360) + 360) % 360;
  return r as 0 | 90 | 180 | 270;
}

interface Inheritance {
  readonly values: ReadonlyMap<Inherited, PdfValue>;
}

function leaf(doc: ObjectDoc, ref: ObjRef, dict: PdfDict, from: Inheritance): PageNode {
  const own = (k: Inherited): PdfValue | null => resolve(doc, dict.get(k));
  const value = (k: Inherited): PdfValue | null => own(k) ?? from.values.get(k) ?? null;
  const inherited = INHERITABLE.filter((k) => own(k) === null && from.values.has(k));
  const media = boxOf(doc, value("MediaBox")) ?? LETTER;
  const cropped = boxOf(doc, value("CropBox"));
  const crop = cropped === null ? media : clip(cropped, media);
  const optional = (k: string): PdfBox | null => {
    const b = boxOf(doc, dict.get(k));
    return b === null ? null : clip(b, media);
  };
  const rotate = value("Rotate");
  const unit = resolve(doc, dict.get("UserUnit"));
  return {
    ref,
    key: `o${refParts(ref).num}` as PageKey,
    dict,
    boxes: {
      media,
      crop,
      trim: optional("TrimBox"),
      bleed: optional("BleedBox"),
      art: optional("ArtBox"),
    },
    inherited,
    rotate: rotationOf(rotate?.t === "num" ? rotate.v : 0),
    userUnit: unit?.t === "num" && unit.v > 0 ? unit.v : 1,
    resources: value("Resources"),
  };
}

/** The pages a file lists, in tree order. */
export interface PageListing {
  /** Each page once. */
  readonly nodes: PageNode[];
  /** Where each stands among the pages a viewer counts, from 0: a page the tree lists twice counts twice there. */
  readonly at: readonly number[];
  /** The pages listed again, by their place in `nodes`, one for each time. */
  readonly again: readonly number[];
}

/** Every page in tree order. A loop, or a kid that is no dictionary, is skipped. */
export function pageListing(doc: ObjectDoc): PageListing {
  const nodes: PageNode[] = [];
  const at: number[] = [];
  const again: number[] = [];
  const known = new Map<ObjRef, number>();
  const walk = (value: PdfValue | null, from: Inheritance, above: ReadonlySet<ObjRef>): void => {
    const ref = value?.t === "ref" ? value.v : null;
    if (ref === null || above.has(ref) || above.size > 64 || again.length > PDF_OPEN_LIMITS.pages) return;
    const seen = known.get(ref);
    if (seen !== undefined) {
      again.push(seen);
      return;
    }
    const dict = dictOf(resolve(doc, value));
    if (dict === null) return;
    const kids = arrayAt(doc, { t: "dict", v: dict }, "Kids");
    const type = resolve(doc, dict.get("Type"));
    const isPage = type?.t === "name" ? type.v === "Page" : kids.length === 0;
    if (isPage) {
      known.set(ref, nodes.length);
      at.push(nodes.length + again.length);
      nodes.push(leaf(doc, ref, dict, from));
      return;
    }
    const values = new Map(from.values);
    for (const k of INHERITABLE) {
      const v = resolve(doc, dict.get(k));
      if (v !== null) values.set(k, v);
    }
    const under = new Set([...above, ref]);
    for (const kid of kids) walk(kid, { values }, under);
  };
  const catalog = dictOf(catalogOf(doc));
  walk(catalog?.get("Pages") ?? null, { values: new Map() }, new Set());
  return { nodes, at, again };
}

/** Every page in tree order, each once. */
export const pageTree = (doc: ObjectDoc): PageNode[] => pageListing(doc).nodes;

/** The crop box's width and height as displayed, after /Rotate. */
export function displaySize(page: Pick<PageNode, "boxes" | "rotate">): { w: number; h: number } {
  const [x0, y0, x1, y1] = page.boxes.crop;
  const quarter = page.rotate === 90 || page.rotate === 270;
  return quarter ? { w: y1 - y0, h: x1 - x0 } : { w: x1 - x0, h: y1 - y0 };
}

/** A user-space point in display space. */
export function toDisplayPoint(
  page: Pick<PageNode, "boxes" | "rotate">,
  x: number,
  y: number,
): { x: number; y: number } {
  const [x0, y0, x1, y1] = page.boxes.crop;
  switch (page.rotate) {
    case 0:
      return { x: x - x0, y: y1 - y };
    case 90:
      return { x: y - y0, y: x - x0 };
    case 180:
      return { x: x1 - x, y: y - y0 };
    case 270:
      return { x: y1 - y, y: x1 - x };
  }
}

/**
 * Where a viewer draws an annotation that does not turn with its page, a sticky note or one flagged NoRotate
 * (ISO 32000-2 12.5.6.4, 12.5.3): upright, of its /Rect's width and height, from the display point of its user-space
 * top left corner. On a page not turned that is its /Rect.
 */
export function uprightDisplay(page: Pick<PageNode, "boxes" | "rotate">, box: PdfBox): Rect {
  const at = toDisplayPoint(page, box[0], box[3]);
  return { x0: at.x, top: at.y, x1: at.x + (box[2] - box[0]), bottom: at.y + (box[3] - box[1]) };
}

/** A user-space box in display space. */
export function toDisplay(page: Pick<PageNode, "boxes" | "rotate">, box: PdfBox): Rect {
  const a = toDisplayPoint(page, box[0], box[1]);
  const b = toDisplayPoint(page, box[2], box[3]);
  return {
    x0: Math.min(a.x, b.x),
    top: Math.min(a.y, b.y),
    x1: Math.max(a.x, b.x),
    bottom: Math.max(a.y, b.y),
  };
}

const SIZES: readonly { readonly name: string; readonly w: number; readonly h: number }[] = [
  { name: "Letter", w: 612, h: 792 },
  { name: "Legal", w: 612, h: 1008 },
  { name: "Tabloid", w: 792, h: 1224 },
  { name: "Executive", w: 522, h: 756 },
  { name: "A3", w: 841.89, h: 1190.55 },
  { name: "A4", w: 595.28, h: 841.89 },
  { name: "A5", w: 419.53, h: 595.28 },
];

const tenths = (pt: number): string => String(Math.round(pt * 10) / 10);

/** "Letter portrait", "A4 landscape", or "500 × 700 pt", from the displayed crop box. */
export function sizeName(page: Pick<PageNode, "boxes" | "rotate" | "userUnit">): string {
  const { w, h } = displaySize(page);
  const [sw, sh] = [w * page.userUnit, h * page.userUnit];
  const long = Math.max(sw, sh);
  const short = Math.min(sw, sh);
  const named = SIZES.find((s) => Math.abs(s.w - short) <= 2 && Math.abs(s.h - long) <= 2);
  if (named !== undefined) return `${named.name} ${sw > sh ? "landscape" : "portrait"}`;
  return `${tenths(sw)} × ${tenths(sh)} pt`;
}

/** The content streams a page draws, in order. */
export function contentStreams(doc: ObjectDoc, page: PageNode): ObjRef[] {
  const c = page.dict.get("Contents") ?? null;
  const v = c?.t === "ref" ? resolve(doc, c) : c;
  if (c?.t === "ref" && v?.t === "stream") return [c.v];
  return v?.t === "array" ? v.v.flatMap((s) => (s.t === "ref" ? [s.v] : [])) : [];
}

/** The form XObjects a page's resources name, nested ones included. */
export function formXObjects(doc: ObjectDoc, resources: PdfValue | null): Set<ObjRef> {
  const out = new Set<ObjRef>();
  const walk = (res: PdfValue | null, depth: number): void => {
    const xobjects = dictOf(at(doc, res, "XObject"));
    if (xobjects === null || depth > 8) return;
    for (const v of xobjects.values()) {
      if (v.t !== "ref" || out.has(v.v) || nameAt(doc, v, "Subtype") !== "Form") continue;
      out.add(v.v);
      walk(at(doc, v, "Resources"), depth + 1);
    }
  };
  walk(resources, 0);
  return out;
}
