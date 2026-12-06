// A shape tree's pieces (ECMA-376 Part 1): p:sp, p:pic, p:graphicFrame, p:grpSp, p:cxnSp and p:contentPart, in spTree
// order, back to front. Inside mc:AlternateContent the first mc:Choice is read, as PowerPoint reads it, and the piece
// is marked `alternate`.
import type { PhType, PieceKind } from "@agentic-office/contracts";
import { elements } from "../../reference/xml.ts";
import { colorIn, fillIn, lineIn } from "./color.ts";
import type { PieceRead, ShapeStyle, XfrmRead } from "./model.ts";
import { readTable } from "./table.ts";
import { textBody } from "./text.ts";
import { at, flag, int, kid, NS, rid, type XElement } from "./xml.ts";

const P = NS.p;
const A = NS.a;
const ELEMENTS = new Set(["sp", "pic", "graphicFrame", "grpSp", "cxnSp", "contentPart"]);
const PH_TYPES = new Set<string>([
  "title",
  "ctrTitle",
  "subTitle",
  "body",
  "obj",
  "chart",
  "tbl",
  "clipArt",
  "dgm",
  "media",
  "pic",
  "dt",
  "ftr",
  "sldNum",
  "hdr",
  "sldImg",
]);
const GRAPHIC_KIND: ReadonlyMap<string, PieceKind> = new Map([
  ["http://schemas.openxmlformats.org/drawingml/2006/table", "table"],
  ["http://schemas.openxmlformats.org/drawingml/2006/chart", "chart"],
  ["http://schemas.microsoft.com/office/drawing/2014/chartex", "chart"],
  ["http://schemas.openxmlformats.org/drawingml/2006/diagram", "smartart"],
  ["http://schemas.openxmlformats.org/presentationml/2006/ole", "ole"],
]);

export function readXfrm(el: XElement | undefined): XfrmRead | null {
  if (el === undefined) return null;
  const off = kid(el, A, "off");
  const ext = kid(el, A, "ext");
  const chOff = kid(el, A, "chOff");
  const chExt = kid(el, A, "chExt");
  return {
    x: int(at(off, "x")) ?? 0,
    y: int(at(off, "y")) ?? 0,
    cx: int(at(ext, "cx")) ?? 0,
    cy: int(at(ext, "cy")) ?? 0,
    rot: (int(at(el, "rot")) ?? 0) / 60_000,
    flipH: flag(at(el, "flipH")) ?? false,
    flipV: flag(at(el, "flipV")) ?? false,
    child:
      chOff === undefined && chExt === undefined
        ? null
        : {
            x: int(at(chOff, "x")) ?? 0,
            y: int(at(chOff, "y")) ?? 0,
            cx: int(at(chExt, "cx")) ?? 0,
            cy: int(at(chExt, "cy")) ?? 0,
          },
  };
}

function style(el: XElement | undefined): ShapeStyle | null {
  if (el === undefined) return null;
  const font = kid(el, A, "fontRef");
  return {
    fontRef: font === undefined ? null : { idx: at(font, "idx") ?? "none", color: colorIn(font) },
    fillIdx: int(at(kid(el, A, "fillRef"), "idx")) ?? 0,
    lineIdx: int(at(kid(el, A, "lnRef"), "idx")) ?? 0,
  };
}

/** The non-visual properties: p:nvSpPr, p:nvPicPr and the others, whatever the element. */
function nonVisual(el: XElement): {
  cNvPr: XElement | undefined;
  nvPr: XElement | undefined;
  cNv: XElement | undefined;
} {
  const nv = elements(el).find((c) => c.uri === P && c.local.startsWith("nv"));
  if (nv === undefined) return { cNvPr: undefined, nvPr: undefined, cNv: undefined };
  const kids = elements(nv);
  return {
    cNvPr: kids.find((c) => c.local === "cNvPr"),
    nvPr: kids.find((c) => c.local === "nvPr"),
    cNv: kids.find((c) => c.local !== "cNvPr" && c.local !== "nvPr"),
  };
}

function placeholder(nvPr: XElement | undefined): PieceRead["placeholder"] {
  const ph = kid(nvPr, P, "ph");
  if (ph === undefined) return null;
  const type = at(ph, "type") ?? "obj";
  return { type: (PH_TYPES.has(type) ? type : "obj") as PhType, idx: int(at(ph, "idx")) ?? 0 };
}

function isMedia(nvPr: XElement | undefined): boolean {
  if (nvPr === undefined) return false;
  if (kid(nvPr, A, "videoFile") !== undefined || kid(nvPr, A, "audioFile") !== undefined)
    return true;
  return elements(kid(nvPr, P, "extLst") ?? nvPr).some((e) =>
    elements(e).some((m) => m.local === "media"),
  );
}

/** Every r: attribute value under `el`: the relationships a graphic frame's data names. */
function relIds(el: XElement): string[] {
  const out: string[] = [];
  const visit = (e: XElement): void => {
    for (const a of e.attrs) if (a.uri === NS.r) out.push(a.value);
    for (const c of elements(e)) visit(c);
  };
  visit(el);
  return out;
}

function kindOf(
  local: string,
  nv: ReturnType<typeof nonVisual>,
  uri: string | null,
  ph: PieceRead["placeholder"],
): PieceKind {
  if (local === "grpSp") return "group";
  if (local === "cxnSp") return "connector";
  if (local === "contentPart") return "ink";
  if (local === "pic") return isMedia(nv.nvPr) ? "media" : "picture";
  if (local === "graphicFrame") return GRAPHIC_KIND.get(uri ?? "") ?? "other";
  if (ph !== null || flag(at(nv.cNv, "txBox")) === true) return "text";
  return "shape";
}

function picture(el: XElement): PieceRead["picture"] {
  const blipFill = kid(el, P, "blipFill");
  const blip = kid(blipFill, A, "blip");
  if (blip === undefined) return null;
  const src = kid(blipFill, A, "srcRect");
  const edge = (n: string): number => int(at(src, n)) ?? 0;
  const embed = rid(blip, "embed");
  const linked = rid(blip, "link");
  return {
    rel: embed ?? linked ?? "",
    linked: embed === undefined && linked !== undefined,
    crop: { l: edge("l"), t: edge("t"), r: edge("r"), b: edge("b") },
  };
}

function connector(el: XElement, cNv: XElement | undefined): PieceRead["connector"] {
  if (el.local !== "cxnSp") return null;
  return {
    start: int(at(kid(cNv, A, "stCxn"), "id")) ?? null,
    end: int(at(kid(cNv, A, "endCxn"), "id")) ?? null,
  };
}

function graphic(el: XElement, data: XElement | undefined): PieceRead["graphic"] {
  if (data !== undefined) return { uri: at(data, "uri") ?? "", rels: relIds(data) };
  return el.local === "contentPart" ? { uri: "ink", rels: relIds(el) } : null;
}

function readPiece(el: XElement, alternate: boolean): PieceRead {
  const nv = nonVisual(el);
  const ph = placeholder(nv.nvPr);
  const spPr = kid(el, P, "spPr") ?? kid(el, P, "grpSpPr");
  const data = kid(kid(el, A, "graphic"), A, "graphicData");
  const kind = kindOf(el.local, nv, data === undefined ? null : (at(data, "uri") ?? ""), ph);
  const prst = at(kid(spPr, A, "prstGeom"), "prst");
  const link = kid(nv.cNvPr, A, "hlinkClick");
  return {
    element: el.local as PieceRead["element"],
    kind,
    id: int(at(nv.cNvPr, "id")) ?? 0,
    name: at(nv.cNvPr, "name") ?? "",
    alt: at(nv.cNvPr, "descr") ?? null,
    hidden: flag(at(nv.cNvPr, "hidden")) ?? false,
    placeholder: ph,
    xfrm: readXfrm(el.local === "graphicFrame" ? kid(el, P, "xfrm") : kid(spPr, A, "xfrm")),
    geometry: prst ?? (kid(spPr, A, "custGeom") === undefined ? null : "custom"),
    ...withDefined("fill", fillIn(spPr)),
    ...withDefined("line", lineIn(spPr)),
    style: style(kid(el, P, "style")),
    text: textBody(kid(el, P, "txBody")),
    children: el.local === "grpSp" ? readTree(el, alternate) : [],
    picture: picture(el),
    table: kind === "table" && data !== undefined ? readTable(data) : null,
    connector: connector(el, nv.cNv),
    graphic: graphic(el, data),
    link:
      link === undefined ? null : { rel: rid(link) ?? null, action: at(link, "action") ?? null },
    alternate,
  };
}

function withDefined<K extends string, V>(key: K, value: V | undefined): Partial<Record<K, V>> {
  return value === undefined ? {} : ({ [key]: value } as Record<K, V>);
}

/** The pieces of a p:spTree or a p:grpSp, each mc:AlternateContent read through its first choice. */
export function readTree(tree: XElement, alternate = false): PieceRead[] {
  const out: PieceRead[] = [];
  for (const c of elements(tree)) {
    if (c.uri === P && ELEMENTS.has(c.local)) out.push(readPiece(c, alternate));
    else if (c.uri === NS.mc && c.local === "AlternateContent") {
      const branch = kid(c, NS.mc, "Choice") ?? kid(c, NS.mc, "Fallback");
      for (const b of branch === undefined ? [] : elements(branch))
        if (b.uri === P && ELEMENTS.has(b.local)) out.push(readPiece(b, true));
    }
  }
  return out;
}

/** p:cSld's shape tree, or none. */
export function readShapes(root: XElement): PieceRead[] {
  const tree = kid(kid(root, P, "cSld"), P, "spTree");
  return tree === undefined ? [] : readTree(tree);
}
