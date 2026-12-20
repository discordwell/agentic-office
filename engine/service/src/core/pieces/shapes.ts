// Shape classes: free shapes, or groups of them, with equal preset geometry, fill and text look on at least K5
// slides form a class, named from their common name stem ("Callout"), else "shape 1", "shape 2". A shape class names
// a look for `like` and for labels; nothing departs from it.
import type { ClassLook, ColorRef, FontRef } from "@agentic-office/contracts";
import type { ClassId } from "@agentic-office/types";
import { drawColor } from "../pml/color.ts";
import {
  layoutOf,
  masterOf,
  type DeckModel,
  type MasterModel,
  type PieceModel,
  type SlideModel,
} from "../pml/index.ts";
import { shapeLabel } from "./labels.ts";
import { memberLook, type Look } from "./looks.ts";
import { hasText } from "./members.ts";
import { SHAPE_MIN_SLIDES } from "./thresholds.ts";

export interface ShapeClass {
  readonly id: ClassId;
  readonly look: ClassLook;
  readonly label: string;
  /** Slide indexes, from 0. */
  readonly slides: readonly number[];
  readonly pieces: readonly { readonly slideIndex: number; readonly path: readonly [number] }[];
}

interface Part {
  readonly geometry: string | null;
  readonly fill: { readonly ref: ColorRef | null; readonly rgb: string } | null;
  readonly text: Look | null;
}
interface Candidate {
  readonly slideIndex: number;
  readonly path: [number];
  readonly piece: PieceModel;
  readonly parts: readonly Part[];
}

function fillOf(deck: DeckModel, slide: SlideModel, p: PieceModel): Part["fill"] {
  const v =
    typeof p.fill === "object" ? p.fill : p.fill === "inherited" ? (p.style?.fill ?? null) : null;
  const master = masterOf(deck, slide);
  if (v === null || master === null) return null;
  const map = slide.clrMapOvr ?? layoutOf(deck, slide)?.clrMapOvr ?? master.clrMap;
  return drawColor(v, { theme: master.theme.colors, map });
}

function partsOf(
  deck: DeckModel,
  slide: SlideModel,
  p: PieceModel,
  path: readonly number[],
): Part[] {
  const i = p.text?.paragraphs.findIndex(hasText) ?? -1;
  const para = p.text?.paragraphs[i];
  const own: Part = {
    geometry: p.kind === "shape" ? p.geometry : null,
    fill: p.kind === "shape" ? fillOf(deck, slide, p) : null,
    text: para === undefined ? null : memberLook(deck, slide, { piece: path }, i, para),
  };
  return [own, ...p.children.flatMap((c, j) => partsOf(deck, slide, c, [...path, j]))];
}

const lookKey = (l: Look | null): string =>
  l === null
    ? "-"
    : [l.face?.toLowerCase(), l.sizePt, l.bold, l.italic, l.color?.ref ?? l.color?.rgb].join(",");

function signature(p: PieceModel, parts: readonly Part[]): string | null {
  if (p.placeholder !== null || (p.kind !== "shape" && p.kind !== "group")) return null;
  if (p.kind === "group" && p.children.some((c) => c.kind !== "shape" && c.kind !== "text"))
    return null;
  const each = parts.map(
    (x) => `${x.geometry ?? "-"}|${x.fill?.ref ?? x.fill?.rgb ?? "-"}|${lookKey(x.text)}`,
  );
  return `${p.kind}:${each.join(";")}`;
}

const stem = (name: string): string =>
  name
    .replace(/[\s\d]+$/u, "")
    .trim()
    .toLowerCase();

/** The theme font a shape's face is: the body font where heading and body are one face, as a shape's text takes. */
function faceRef(face: string, master: MasterModel): FontRef {
  const f = master.theme.fonts;
  if (f.minor.latin?.toLowerCase() === face.toLowerCase()) return { theme: "minor", script: "lt" };
  if (f.major.latin?.toLowerCase() === face.toLowerCase()) return { theme: "major", script: "lt" };
  return { name: face };
}

function lookOf(parts: readonly Part[], master: MasterModel): ClassLook {
  const shape = parts.find((x) => x.geometry !== null);
  const text = parts.find((x) => x.text !== null)?.text ?? null;
  const face = text?.face;
  return {
    ...(shape?.geometry == null ? {} : { geometry: shape.geometry }),
    ...(shape?.fill == null ? {} : { fill: shape.fill }),
    ...(face === undefined ? {} : { face: { ref: faceRef(face, master), name: face } }),
    ...(text?.sizePt === undefined ? {} : { sizePt: text.sizePt }),
    ...(text?.bold === undefined ? {} : { bold: text.bold }),
    ...(text?.italic === undefined ? {} : { italic: text.italic }),
    ...(text?.color === undefined ? {} : { color: text.color }),
  };
}

const groupCache = new WeakMap<DeckModel, readonly (readonly Candidate[])[]>();

/** The free pieces of equal look, each list on at least K5 slides. */
function shapeGroups(deck: DeckModel): readonly (readonly Candidate[])[] {
  const hit = groupCache.get(deck);
  if (hit !== undefined) return hit;
  const bySig = new Map<string, Candidate[]>();
  deck.slides.forEach((slide, slideIndex) =>
    slide.pieces.forEach((piece, i) => {
      const parts = partsOf(deck, slide, piece, [i]);
      const sig = signature(piece, parts);
      if (sig !== null)
        bySig.set(sig, [...(bySig.get(sig) ?? []), { slideIndex, path: [i], piece, parts }]);
    }),
  );
  const out = [...bySig.values()].filter(
    (list) => new Set(list.map((x) => x.slideIndex)).size >= SHAPE_MIN_SLIDES,
  );
  groupCache.set(deck, out);
  return out;
}

/** The top-level pieces in a shape class, as "slide index|spTree index": their text takes the shape's look. */
export function inShapeClass(deck: DeckModel): ReadonlySet<string> {
  return new Set(
    shapeGroups(deck).flatMap((list) => list.map((x) => `${x.slideIndex}|${x.path[0]}`)),
  );
}

const cache = new WeakMap<DeckModel, readonly ShapeClass[]>();

/** The deck's shape classes; `taken` holds the text classes' ids, which a shape class's name never repeats. */
export function shapeClasses(deck: DeckModel, taken: ReadonlySet<string>): readonly ShapeClass[] {
  const hit = cache.get(deck);
  if (hit !== undefined) return hit;
  const used = new Set(taken);
  let n = 0;
  const out: ShapeClass[] = [];
  for (const list of shapeGroups(deck)) {
    const slides = [...new Set(list.map((x) => x.slideIndex))].sort((a, b) => a - b);
    const first = list[0];
    const master = deck.masters.find(
      (m) => m.part === deck.slides[first?.slideIndex ?? -1]?.master,
    );
    if (first === undefined || master === undefined) continue;
    const stems = new Set(list.map((x) => stem(x.piece.name)));
    let id = stems.size === 1 ? ([...stems][0] ?? "") : "";
    while (id === "" || used.has(id)) id = `shape ${++n}`;
    used.add(id);
    const look = lookOf(first.parts, master);
    out.push({
      id: id as ClassId,
      look,
      label: shapeLabel(look),
      slides,
      pieces: list.map((x) => ({ slideIndex: x.slideIndex, path: x.path })),
    });
  }
  cache.set(deck, out);
  return out;
}
