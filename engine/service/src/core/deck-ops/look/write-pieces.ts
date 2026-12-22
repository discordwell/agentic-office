// A piece's edits written as splices on its slide part: its own a:off and a:ext in p:spPr's a:xfrm, a group's
// p:grpSpPr or a graphic frame's p:xfrm, an a:xfrm added to a placeholder that had none and removed to give it its
// layout's place again; its fill and line; its alt text, and a copy's id and name, in p:cNvPr; its picture's a:blip, crop and
// SVG extension; a connector's turn and flips, its preset and adjusts, and what its ends are glued to. Each element is
// rewritten from its source with every attribute and child it does not set kept.
import { A, kid, P, R } from "../../pml/xml.ts";
import { childElements, elementRange, localName, tagName, attribute } from "../../xml/access.ts";
import { cropXml } from "../../deck-write/picture-file.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { readEl, withAttr, withKid, writeEl, newEl, type El } from "../../deck-write/el.ts";
import { linkIn } from "../../deck-write/links.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { autofitSplice } from "../../deck-write/autofit.ts";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import { lineWith } from "./line-look.ts";
import { paintXml } from "./sets.ts";
import type { Outline } from "./look-props.ts";
import type { PieceEdit as SlidePieceEdit } from "./work.ts";

/** An edit of a piece of a slide or of a master: the part is the one `t` holds. */
type PieceEdit = Omit<SlidePieceEdit, "slide">;

const SPPR_KIDS = [
  "xfrm",
  "custGeom",
  "prstGeom",
  "noFill",
  "solidFill",
  "gradFill",
  "blipFill",
  "pattFill",
  "grpFill",
  "ln",
  "effectLst",
  "effectDag",
  "scene3d",
  "sp3d",
  "extLst",
];
const FILLS = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];
const LINE_FILLS = ["noFill", "solidFill", "gradFill", "pattFill"];
const LN_KIDS = [...LINE_FILLS, "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"];
const LN_ATTRS = ["w", "cap", "cmpd", "algn"];
const XFRM_ATTRS = ["rot", "flipH", "flipV"];
const XFRM_KIDS = ["off", "ext", "chOff", "chExt"];
const CNVPR_ATTRS = ["id", "name", "descr", "hidden", "title"];
const CNVPR_KIDS = ["hlinkClick", "hlinkHover", "extLst"];
const GLUE_KIDS = ["cxnSpLocks", "stCxn", "endCxn", "extLst"];
const BLIPFILL_KIDS = ["blip", "srcRect", "tile", "stretch"];
/** The extension of an a:blip that names the SVG a PNG stands in for (Office's a:ext list, inferred). */
const SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

const pfxOf = (t: XmlTokens): string => {
  const p = prefixFor(t, A);
  return p === null ? "" : `${p}:`;
};

const range = (t: XmlTokens, i: number, text: string): XmlSplice => ({
  ...elementRange(t, i),
  text,
});

type Turn = NonNullable<Exclude<PieceEdit["xfrm"], "remove" | undefined>["turn"]>;

/** An element's turn and flips, each left out where it is none, as PowerPoint writes them. */
const turnedEl = (el: El, { rot, flipH, flipV }: Turn): El =>
  Object.entries({
    rot: rot === 0 ? null : String(Math.round(rot * 60_000)),
    flipH: flipH ? "1" : null,
    flipV: flipV ? "1" : null,
  }).reduce((x, [name, value]) => withAttr(x, name, value, XFRM_ATTRS), el);

/** An a:xfrm or p:xfrm with a:off and a:ext set, its rotation, flips and child space kept where `v` gives none. */
function xfrmEl(
  t: XmlTokens,
  el: number | undefined,
  qname: string,
  v: Exclude<PieceEdit["xfrm"], "remove" | undefined>,
  pfx: string,
): El {
  const read = el === undefined ? newEl(qname) : readEl(t, el);
  const base = v.turn === undefined ? read : turnedEl(read, v.turn);
  const off = { local: "off", xml: `<${pfx}off x="${v.x}" y="${v.y}"/>` };
  const ext = { local: "ext", xml: `<${pfx}ext cx="${v.cx}" cy="${v.cy}"/>` };
  const placed = withKid(withKid(base, ["off"], A, off, XFRM_KIDS), ["ext"], A, ext, XFRM_KIDS);
  const c = v.child;
  if (c == null) return placed;
  const chOff = { local: "chOff", xml: `<${pfx}chOff x="${c.x}" y="${c.y}"/>` };
  const chExt = { local: "chExt", xml: `<${pfx}chExt cx="${c.cx}" cy="${c.cy}"/>` };
  return withKid(withKid(placed, ["chOff"], A, chOff, XFRM_KIDS), ["chExt"], A, chExt, XFRM_KIDS);
}

/** A connector's a:prstGeom; one whose turns are all half way writes no adjust, as PowerPoint writes it. */
export function runXml(pfx: string, { preset, adjusts }: NonNullable<PieceEdit["run"]>): string {
  const set = adjusts.every((v) => v === 50_000) ? [] : adjusts;
  const list = set.map((v, i) => `<${pfx}gd name="adj${i + 1}" fmla="val ${v}"/>`).join("");
  return `<${pfx}prstGeom prst="${preset}">${list === "" ? `<${pfx}avLst/>` : `<${pfx}avLst>${list}</${pfx}avLst>`}</${pfx}prstGeom>`;
}

/** p:spPr or p:grpSpPr with the edit's place, connector's run, fill and line. */
function shapeProps(t: XmlTokens, spPr: number, e: PieceEdit, pfx: string): string {
  let el = readEl(t, spPr);
  const x = kid(t, spPr, "xfrm", A);
  if (e.xfrm === "remove") el = withKid(el, ["xfrm"], A, null, SPPR_KIDS);
  else if (e.xfrm !== undefined) {
    const xml = writeEl(xfrmEl(t, x, `${pfx}xfrm`, e.xfrm, pfx));
    el = withKid(el, ["xfrm"], A, { local: "xfrm", xml }, SPPR_KIDS);
  }
  if (e.run !== undefined)
    el = withKid(el, ["prstGeom", "custGeom"], A, { local: "prstGeom", xml: runXml(pfx, e.run) }, SPPR_KIDS);
  if (e.line !== undefined) {
    const ln = kid(t, spPr, "ln", A);
    const xml = writeEl(lineWith(ln === undefined ? newEl(`${pfx}ln`) : readEl(t, ln), pfx, e.line));
    el = withKid(el, ["ln"], A, { local: "ln", xml }, SPPR_KIDS);
  }
  if (e.fill !== undefined) {
    const xml = e.fill === "none" ? `<${pfx}noFill/>` : paintXml(pfx, e.fill);
    el = withKid(
      el,
      FILLS,
      A,
      { local: e.fill === "none" ? "noFill" : "solidFill", xml },
      SPPR_KIDS,
    );
  }
  if (e.outline !== undefined) {
    const xml = outlineXml(t, kid(t, spPr, "ln", A), e.outline, pfx);
    el = withKid(el, ["ln"], A, { local: "ln", xml }, SPPR_KIDS);
  }
  return writeEl(el);
}

/** A shape's a:ln with its width and colour, its dashes, joins and arrowheads kept. */
function outlineXml(t: XmlTokens, ln: number | undefined, o: Outline | "none", pfx: string): string {
  const was = ln === undefined ? newEl(`${pfx}ln`) : readEl(t, ln);
  if (o === "none") return writeEl(withKid(was, LINE_FILLS, A, { local: "noFill", xml: `<${pfx}noFill/>` }, LN_KIDS));
  const wide = withAttr(was, "w", String(o.width), LN_ATTRS);
  return writeEl(withKid(wide, LINE_FILLS, A, { local: "solidFill", xml: paintXml(pfx, o.paint) }, LN_KIDS));
}

function nonVisual(t: XmlTokens, el: number): number | undefined {
  const nv = childElements(t, el).find((c) => localName(tagName(t, c)).startsWith("nv"));
  return nv === undefined
    ? undefined
    : childElements(t, nv).find((c) => localName(tagName(t, c)) === "cNvPr");
}

/** The a:hlinkClick of a piece's p:cNvPr as its XML; null for none. */
export function pieceLinkXml(t: XmlTokens, el: number): string | null {
  const cNvPr = nonVisual(t, el);
  return cNvPr === undefined ? null : linkIn(readEl(t, cNvPr));
}

/** p:cNvPr with the edit's id, name, alt text, its title and its link, or null when it sets none. */
function cNvPrSplice(t: XmlTokens, el: number, e: PieceEdit): XmlSplice | null {
  const cNvPr = nonVisual(t, el);
  if (cNvPr === undefined || [e.alt, e.altTitle, e.id, e.link, e.name].every((x) => x === undefined))
    return null;
  let nv = readEl(t, cNvPr);
  if (e.id !== undefined) nv = withAttr(nv, "id", String(e.id), CNVPR_ATTRS);
  if (e.name !== undefined) nv = withAttr(nv, "name", e.name, CNVPR_ATTRS);
  if (e.alt !== undefined) nv = withAttr(nv, "descr", e.alt === "" ? null : e.alt, CNVPR_ATTRS);
  if (e.altTitle !== undefined)
    nv = withAttr(nv, "title", e.altTitle === "" ? null : e.altTitle, CNVPR_ATTRS);
  if (e.link !== undefined)
    nv = withKid(
      nv,
      ["hlinkClick"],
      A,
      e.link === null ? null : { local: "hlinkClick", xml: e.link },
      CNVPR_KIDS,
    );
  return range(t, cNvPr, writeEl(nv));
}

/** The a:blip with its new relationship, and its SVG extension gone with the old image. */
function blipXml(t: XmlTokens, blip: number, embed: string, rPfx: string): string {
  let el = withAttr(readEl(t, blip), `${rPfx}:embed`, embed, [
    `${rPfx}:embed`,
    `${rPfx}:link`,
    "cstate",
  ]);
  const list = kid(t, blip, "extLst", A);
  if (list !== undefined) {
    const kept = childElements(t, list).filter((c) => attribute(t, c, "uri") !== SVG_EXT);
    const xml = kept
      .map((c) => t.source.slice(elementRange(t, c).from, elementRange(t, c).to))
      .join("");
    const open = tagName(t, list);
    el = withKid(
      el,
      ["extLst"],
      A,
      kept.length === 0 ? null : { local: "extLst", xml: `<${open}>${xml}</${open}>` },
      ["extLst"],
    );
  }
  return writeEl(el);
}

function blipFillXml(
  t: XmlTokens,
  fill: number,
  e: NonNullable<PieceEdit["blip"]>,
  pfx: string,
): string | null {
  const blip = kid(t, fill, "blip", A);
  const rPfx = prefixFor(t, R);
  if (blip === undefined || rPfx === null) return null;
  let el = readEl(t, fill);
  el = withKid(
    el,
    ["blip"],
    A,
    { local: "blip", xml: blipXml(t, blip, e.embed, rPfx) },
    BLIPFILL_KIDS,
  );
  const crop =
    e.crop === null || (e.crop.l === 0 && e.crop.t === 0 && e.crop.r === 0 && e.crop.b === 0)
      ? null
      : e.crop;
  el = withKid(
    el,
    ["srcRect"],
    A,
    crop === null ? null : { local: "srcRect", xml: cropXml(pfx, crop) },
    BLIPFILL_KIDS,
  );
  return writeEl(el);
}

/** A connector's p:cNvCxnSpPr with the ends its edit glues or takes off. */
function glueSplice(t: XmlTokens, el: number, glue: NonNullable<PieceEdit["glue"]>, pfx: string): XmlSplice | null {
  const nv = kid(t, el, "nvCxnSpPr", P);
  const at = nv === undefined ? undefined : kid(t, nv, "cNvCxnSpPr", P);
  if (at === undefined) return null;
  const ends = [["stCxn", glue.start], ["endCxn", glue.end]] as const;
  const made = ends.reduce((x, [local, to]) => {
    if (to === undefined) return x;
    const xml = to === null ? null : { local, xml: `<${pfx}${local} id="${to.id}" idx="${to.idx}"/>` };
    return withKid(x, [local], A, xml, GLUE_KIDS);
  }, readEl(t, at));
  return range(t, at, writeEl(made));
}

/** The splices one piece's edit makes in the part that holds it. */
export function pieceSplices(t: XmlTokens, e: PieceEdit): XmlSplice[] {
  const el = e.piece.src.token;
  const pfx = pfxOf(t);
  const out: XmlSplice[] = [];
  const name = localName(tagName(t, el));
  if (name === "graphicFrame" && e.xfrm !== undefined && e.xfrm !== "remove") {
    const x = kid(t, el, "xfrm", P);
    if (x !== undefined) out.push(range(t, x, writeEl(xfrmEl(t, x, tagName(t, x), e.xfrm, pfx))));
  } else if ([e.xfrm, e.run, e.line, e.fill, e.outline].some((x) => x !== undefined)) {
    const sp = kid(t, el, name === "grpSp" ? "grpSpPr" : "spPr", P);
    if (sp !== undefined) out.push(range(t, sp, shapeProps(t, sp, e, pfx)));
  }
  const nv = cNvPrSplice(t, el, e);
  if (nv !== null) out.push(nv);
  const glue = e.glue === undefined ? null : glueSplice(t, el, e.glue, pfx);
  if (glue !== null) out.push(glue);
  const fit = e.scale === undefined ? null : autofitSplice(t, el, e.scale);
  if (fit !== null) out.push(fit);
  const body = e.anchored === undefined ? undefined : kid(t, el, "txBody", P);
  const bodyPr = body === undefined ? undefined : kid(t, body, "bodyPr", A);
  const stood = bodyPr === undefined ? null : setAttribute(t, bodyPr, "anchor", e.anchored ?? "t");
  if (stood !== null) out.push(stood);
  const fill = e.blip === undefined ? undefined : kid(t, el, "blipFill", P);
  if (e.blip !== undefined && fill !== undefined) {
    const xml = blipFillXml(t, fill, e.blip, pfx);
    if (xml !== null) out.push(range(t, fill, xml));
  }
  return out;
}
