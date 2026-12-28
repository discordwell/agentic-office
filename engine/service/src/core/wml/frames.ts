// The frame a drawn object of a Word document stands in: its size on the page in points, what sets it, and, of a
// picture, where its file is named. A DrawingML drawing has an extent and a graphic with a size of its own; an older VML
// shape has a style (ECMA-376 Part 1 20.4.2.7, Part 4 19.1.2.19).
import { attributesOf, decodeAttribute } from "../xml/index.ts";
import { attr, child, children, type Named } from "./names.ts";
import { descendant, vmlFrame } from "./objects.ts";

interface Sized {
  /** In points; 0 where the file states none. */
  readonly width: number;
  readonly height: number;
}
export interface DrawingFrame extends Sized {
  readonly k: "drawing";
  readonly kind: "picture" | "chart" | "drawing";
  readonly extent: number;
  /** The a:ext of the graphic's own size, or -1. */
  readonly ext: number;
  /** A picture's a:blip, and the crop beside it, or -1. */
  readonly blip: number;
  readonly crop: number;
  /** The c:chart or cx:chart that names a chart's part, or -1. */
  readonly chart: number;
  /** What the blip draws its picture with, as a fade or a duotone. */
  readonly effects: readonly number[];
  /** A size that is a share of the page's (wp14:sizeRelH and sizeRelV). */
  readonly relative: readonly number[];
}
export interface VmlFrame extends Sized {
  readonly k: "vml";
  readonly kind: "picture" | "drawing";
  /** The element whose style sizes it. */
  readonly shape: number;
  readonly style: string;
  /** Its v:imagedata, or -1. */
  readonly image: number;
}
export type Frame = DrawingFrame | VmlFrame;

const EMU = 12_700;
const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const RELATIVE = /\}:sizeRel[HV]$/u;
/** Points in each unit a VML style's lengths take. */
const UNITS: Readonly<Record<string, number>> = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, px: 0.75, "": 0.75, emu: 1 / EMU };
const LENGTH = /(^|;)(\s*)(width|height)(\s*:\s*)([\d.]+)\s*(pt|in|cm|mm|pc|px|emu|)(?=\s*(?:;|$))/giu;

function drawing(n: Named, el: number): DrawingFrame | null {
  const extent = descendant(n, el, "wp:extent");
  if (extent < 0) return null;
  const data = descendant(n, el, "a:graphicData");
  const uri = data < 0 ? "" : (attr(n, data, "", "uri") ?? "");
  const graphic = data < 0 ? undefined : children(n, data)[0];
  const picture = graphic !== undefined && n.name[graphic] === "pic:pic";
  const props = graphic === undefined ? -1 : (children(n, graphic).find((c) => /:(?:spPr|grpSpPr)$/u.test(n.name[c] ?? "")) ?? -1);
  const xfrm = props < 0 ? -1 : child(n, props, "a:xfrm");
  const fill = picture ? child(n, graphic, "pic:blipFill") : -1;
  const blip = fill < 0 ? -1 : child(n, fill, "a:blip");
  const size = (name: string): number => Math.max(0, Number(attr(n, extent, "", name) ?? 0) || 0) / EMU;
  const holder = n.t.parent[extent] ?? -1;
  const chart = uri === CHART || /\/chart(?:ex)?$/u.test(uri);
  return {
    k: "drawing",
    kind: picture ? "picture" : chart ? "chart" : "drawing",
    width: size("cx"),
    height: size("cy"),
    extent,
    ext: xfrm < 0 ? -1 : child(n, xfrm, "a:ext"),
    blip,
    chart: chart && graphic !== undefined ? graphic : -1,
    crop: fill < 0 ? -1 : child(n, fill, "a:srcRect"),
    effects: blip < 0 ? [] : children(n, blip).filter((c) => n.name[c] !== "a:extLst"),
    relative: children(n, holder).filter((c) => RELATIVE.test(n.name[c] ?? "")),
  };
}

function vml(n: Named, el: number): VmlFrame | null {
  const shape = vmlFrame(n, el);
  if (shape < 0) return null;
  const held = attributesOf(n.t, shape).find((a) => a.name === "style");
  const style = held === undefined ? "" : decodeAttribute(held.raw);
  const sizes = new Map([...style.matchAll(LENGTH)].map((m) => [(m[3] ?? "").toLowerCase(), Number(m[5]) * (UNITS[(m[6] ?? "").toLowerCase()] ?? 0.75)] as const));
  const image = child(n, shape, "v:imagedata");
  return { k: "vml", kind: image < 0 ? "drawing" : "picture", width: sizes.get("width") ?? 0, height: sizes.get("height") ?? 0, shape, style, image };
}

/** The frame of the w:drawing or w:pict `el`; null where it states no size. */
export const frameOf = (n: Named, el: number): Frame | null =>
  n.name[el] === "w:drawing" ? drawing(n, el) : n.name[el] === "w:pict" ? vml(n, el) : null;

/** A VML style with this width and height, in points. */
export const withStyleSize = (style: string, width: number, height: number): string =>
  style.replace(LENGTH, (_, start: string, space: string, name: string, colon: string) => {
    const points = name.toLowerCase() === "width" ? width : height;
    return `${start}${space}${name}${colon}${Math.round(points * 100) / 100}pt`;
  });

/** The relationship by which a picture's frame names its file; null for one that names none. */
export const imageIdOf = (n: Named, f: Frame): string | null =>
  f.k === "vml"
    ? f.image < 0 ? null : (attr(n, f.image, "r", "id") ?? null)
    : f.blip < 0 ? null : (attr(n, f.blip, "r", "embed") ?? null);

/** The relationship by which a chart's frame names its part; null for one that is no chart. */
export const chartIdOf = (n: Named, f: Frame): string | null =>
  f.k === "vml" || f.chart < 0 ? null : (attr(n, f.chart, "r", "id") ?? null);
