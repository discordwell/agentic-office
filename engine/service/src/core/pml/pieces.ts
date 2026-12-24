// A shape tree's pieces: p:sp, p:pic, p:graphicFrame, p:grpSp, p:cxnSp and p:contentPart, and mc:AlternateContent,
// whose first Choice that holds a piece is read and marked read only. Each piece gets its box on the slide: its
// own a:xfrm, else its placeholder's inherited box, then every enclosing group's transform.
import type { PhType, PieceKind } from "@agentic-office/contracts";
import type { Box, Emu, PartName } from "@agentic-office/types";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { adjustsOf, ownFormsOf } from "./adjusts.ts";
import { fillIn, firstColor } from "./color.ts";
import type { Crop, KeptPiece, PieceModel, TextBody, Xfrm } from "./model.ts";
import { readTable } from "./table.ts";
import { linkOf, textBody } from "./text.ts";
import { boxOf, readXfrm, slideBox } from "./transform.ts";
import {
  A,
  attr,
  bool,
  CHART,
  CHART_EX,
  descendants,
  DIAGRAM,
  int,
  isEl,
  kid,
  MC,
  OLE,
  P,
  P14,
  R,
  nsAttr,
  spanOf,
  TABLE,
} from "./xml.ts";
import type { Even } from "./image-even.ts";

export interface PieceReader {
  readonly t: XmlTokens;
  readonly part: PartName;
  /** The part a relationship of this part names, null for an external target. */
  readonly target: (id: string) => { readonly part: PartName | null } | undefined;
  /** A placeholder's box from its layout or master when it has no a:xfrm. */
  readonly inherited: (ph: {
    readonly type: PhType;
    readonly idx: number;
  }) => { readonly box: Box; readonly from: "layout" | "master" } | null;
  readonly pixels: (media: PartName) => { readonly w: number; readonly h: number } | null;
  readonly even: (media: PartName) => Even | null;
  /** The kept parts a chart, SmartArt, OLE object, ink or media piece reaches, and its summary. */
  readonly keep: (
    kind: PieceKind,
    parts: readonly PartName[],
  ) => KeptPiece | null;
}

const PIECES: ReadonlySet<string> = new Set([
  "sp",
  "pic",
  "graphicFrame",
  "grpSp",
  "cxnSp",
  "contentPart",
]);
const PH_TYPES: ReadonlySet<string> = new Set([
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
const NO_CROP: Crop = { l: 0, t: 0, r: 0, b: 0 };
const ZERO: Box = { x: 0 as Emu, y: 0 as Emu, w: 0 as Emu, h: 0 as Emu };

function isPiece(t: XmlTokens, el: number): boolean {
  const name = localName(tagName(t, el));
  return (
    PIECES.has(name) && (isEl(t, el, name, P) || (name === "contentPart" && isEl(t, el, name, P14)))
  );
}

/** The element under mc:AlternateContent to read: the first Choice that holds a piece, else the Fallback. */
function alternateBranch(t: XmlTokens, el: number): number | undefined {
  for (const c of childElements(t, el))
    if (isEl(t, c, "Choice", MC) && childElements(t, c).some((x) => isPiece(t, x))) return c;
  return kid(t, el, "Fallback", MC);
}

function nonVisual(t: XmlTokens, el: number): { cNvPr?: number; nvPr?: number; inner?: number } {
  const nv = childElements(t, el).find((c) => localName(tagName(t, c)).startsWith("nv"));
  if (nv === undefined) return {};
  const kids = childElements(t, nv);
  const cNvPr = kids.find((c) => localName(tagName(t, c)) === "cNvPr");
  const nvPr = kids.find((c) => isEl(t, c, "nvPr", P));
  const inner = kids.find((c) => /^cNv.+Pr$/u.test(localName(tagName(t, c))) && c !== cNvPr);
  return {
    ...(cNvPr === undefined ? {} : { cNvPr }),
    ...(nvPr === undefined ? {} : { nvPr }),
    ...(inner === undefined ? {} : { inner }),
  };
}

function placeholderOf(t: XmlTokens, nvPr: number | undefined): PieceModel["placeholder"] {
  const ph = nvPr === undefined ? undefined : kid(t, nvPr, "ph", P);
  if (ph === undefined) return null;
  const type = attr(t, ph, "type") ?? "obj";
  return { type: (PH_TYPES.has(type) ? type : "obj") as PhType, idx: int(attr(t, ph, "idx")) ?? 0 };
}

function styleOf(t: XmlTokens, el: number): PieceModel["style"] {
  const style = kid(t, el, "style", P);
  if (style === undefined) return null;
  const font = kid(t, style, "fontRef", A);
  const fill = kid(t, style, "fillRef", A);
  const idx = font === undefined ? undefined : attr(t, font, "idx");
  const fillIdx = fill === undefined ? 0 : (int(attr(t, fill, "idx")) ?? 0);
  return {
    font: idx === "major" || idx === "minor" ? idx : null,
    fontColor: font === undefined ? null : firstColor(t, font),
    fill: fill === undefined || fillIdx === 0 ? null : firstColor(t, fill),
  };
}

const LINE_FILLS = ["solidFill", "gradFill", "pattFill"] as const;

function outlineOf(t: XmlTokens, spPr: number | undefined, el: number): boolean {
  const ln = spPr === undefined ? undefined : kid(t, spPr, "ln", A);
  for (const c of ln === undefined ? [] : childElements(t, ln)) {
    if (isEl(t, c, "noFill", A)) return false;
    if (LINE_FILLS.some((f) => isEl(t, c, f, A))) return true;
  }
  const style = kid(t, el, "style", P);
  const ref = style === undefined ? undefined : kid(t, style, "lnRef", A);
  return ref !== undefined && (int(attr(t, ref, "idx")) ?? 0) > 0;
}

function geometryOf(t: XmlTokens, spPr: number | undefined): string | null {
  if (spPr === undefined) return null;
  const prst = kid(t, spPr, "prstGeom", A);
  if (prst !== undefined) return attr(t, prst, "prst") ?? null;
  return kid(t, spPr, "custGeom", A) === undefined ? null : "custom";
}

function cropOf(t: XmlTokens, blipFill: number | undefined): Crop {
  const rect = blipFill === undefined ? undefined : kid(t, blipFill, "srcRect", A);
  if (rect === undefined) return NO_CROP;
  const v = (n: string): number => int(attr(t, rect, n)) ?? 0;
  return { l: v("l"), t: v("t"), r: v("r"), b: v("b") };
}

function isMedia(t: XmlTokens, nvPr: number | undefined): boolean {
  if (nvPr === undefined) return false;
  const files = ["videoFile", "audioFile", "quickTimeFile", "audioCd", "wavAudioFile"];
  return (
    childElements(t, nvPr).some((c) => files.includes(localName(tagName(t, c)))) ||
    descendants(t, nvPr, "media", P14).length > 0
  );
}

interface Built {
  readonly kind: PieceKind;
  readonly xfrm: Xfrm | null;
  readonly text: TextBody | null;
  readonly picture: PieceModel["picture"];
  readonly table: PieceModel["table"];
  readonly connector: PieceModel["connector"];
  readonly kept: PieceModel["kept"];
  readonly spPr: number | undefined;
}

const NONE = { picture: null, table: null, connector: null, kept: null } as const;

function relParts(r: PieceReader, ids: readonly (string | undefined)[]): PartName[] {
  return ids.flatMap((id) => {
    const p = id === undefined ? null : (r.target(id)?.part ?? null);
    return p === null ? [] : [p];
  });
}

/** Widths nearer than this, a hundredth of an inch, are one. */
const ONE_WIDTH = 9_144;

/**
 * A table's place as it is drawn: PowerPoint sets it as wide as its columns are together, whatever width its frame
 * names. A script that gives the columns alone leaves the frame at a width of its own, as wide as the slide.
 */
function tablePlace(xfrm: Xfrm | null, table: PieceModel["table"]): Xfrm | null {
  const wide = (table?.cols ?? []).reduce((s, c) => s + c, 0);
  return xfrm === null || wide === 0 || Math.abs(wide - xfrm.cx) <= ONE_WIDTH ? xfrm : { ...xfrm, cx: wide as Emu };
}

function frame(r: PieceReader, el: number): Built {
  const t = r.t;
  const data = descendants(t, el, "graphicData", A)[0];
  const uri = data === undefined ? "" : (attr(t, data, "uri") ?? "");
  const xfrm = readXfrm(t, kid(t, el, "xfrm", P));
  const base = { ...NONE, xfrm, text: null, spPr: undefined };
  if (uri === TABLE) {
    const tbl = data === undefined ? undefined : kid(t, data, "tbl", A);
    const table = tbl === undefined ? null : readTable(t, r.part, tbl, xfrm?.cx ?? 0);
    return { ...base, xfrm: tablePlace(xfrm, table), kind: "table", table };
  }
  const ids = (
    local: string,
    uris: readonly string[],
    names: readonly string[],
  ): (string | undefined)[] =>
    uris
      .flatMap((u) => descendants(t, el, local, u))
      .flatMap((e) => names.map((n) => nsAttr(t, e, R, n)));
  const kinds: readonly [string, PieceKind, (string | undefined)[]][] = [
    [CHART, "chart", ids("chart", [CHART], ["id"])],
    [CHART_EX, "chart", ids("chart", [CHART_EX], ["id"])],
    [DIAGRAM, "smartart", ids("relIds", [DIAGRAM], ["dm", "lo", "qs", "cs"])],
    [OLE, "ole", ids("oleObj", [P], ["id"])],
  ];
  const hit = kinds.find(([u]) => u === uri);
  if (hit === undefined) return { ...base, kind: "other" };
  return { ...base, kind: hit[1], kept: r.keep(hit[1], relParts(r, hit[2])) };
}

function picture(r: PieceReader, el: number, nvPr: number | undefined): Built {
  const t = r.t;
  const blipFill = kid(t, el, "blipFill", P);
  const blip = blipFill === undefined ? undefined : kid(t, blipFill, "blip", A);
  const embed = blip === undefined ? undefined : nsAttr(t, blip, R, "embed");
  const linkId = blip === undefined ? undefined : nsAttr(t, blip, R, "link");
  const media = relParts(r, [embed])[0] ?? null;
  const spPr = kid(t, el, "spPr", P);
  const mediaKind = isMedia(t, nvPr);
  const ids =
    nvPr === undefined
      ? []
      : childElements(t, nvPr).flatMap((c) => [nsAttr(t, c, R, "link"), nsAttr(t, c, R, "embed")]);
  const extIds =
    nvPr === undefined
      ? []
      : descendants(t, nvPr, "media", P14).map((m) => nsAttr(t, m, R, "embed"));
  return {
    ...NONE,
    kind: mediaKind ? "media" : "picture",
    xfrm: readXfrm(t, spPr === undefined ? undefined : kid(t, spPr, "xfrm", A)),
    text: null,
    spPr,
    picture: {
      media,
      rel: embed ?? linkId ?? "",
      crop: cropOf(t, blipFill),
      linked: embed === undefined && linkId !== undefined,
      pixels: media === null ? null : r.pixels(media),
      even: media === null ? null : r.even(media),
    },
    kept: mediaKind ? r.keep("media", relParts(r, [...ids, ...extIds])) : null,
  };
}

/** Whether a line has an arrowhead at its start and at its end: a:ln's a:headEnd and a:tailEnd of a type but none. */
function headsOf(t: XmlTokens, spPr: number | undefined): { start: boolean; end: boolean } {
  const ln = spPr === undefined ? undefined : kid(t, spPr, "ln", A);
  const at = (name: string): boolean => {
    const end = ln === undefined ? undefined : kid(t, ln, name, A);
    return end !== undefined && (attr(t, end, "type") ?? "none") !== "none";
  };
  return { start: at("headEnd"), end: at("tailEnd") };
}

/** The preset dash of a connector's own a:ln; null for a solid or a custom one. */
function dashOf(t: XmlTokens, spPr: number | undefined): string | null {
  const ln = spPr === undefined ? undefined : kid(t, spPr, "ln", A);
  const dash = ln === undefined ? undefined : kid(t, ln, "prstDash", A);
  return dash === undefined ? null : (attr(t, dash, "val") ?? null);
}

function shape(
  r: PieceReader,
  el: number,
  kindOf: "sp" | "cxnSp",
  inner: number | undefined,
): Built {
  const t = r.t;
  const spPr = kid(t, el, "spPr", P);
  const body = kid(t, el, "txBody", P);
  const st = inner === undefined ? undefined : kid(t, inner, "stCxn", A);
  const en = inner === undefined ? undefined : kid(t, inner, "endCxn", A);
  const of = (e: number | undefined, name: "id" | "idx"): number | null =>
    e === undefined ? null : int(attr(t, e, name));
  return {
    ...NONE,
    kind: kindOf === "cxnSp" ? "connector" : "shape",
    xfrm: readXfrm(t, spPr === undefined ? undefined : kid(t, spPr, "xfrm", A)),
    text: body === undefined ? null : textBody(t, r.part, body),
    spPr,
    connector:
      kindOf === "cxnSp"
        ? {
            ...{ start: of(st, "id"), end: of(en, "id"), startSite: of(st, "idx"), endSite: of(en, "idx") },
            heads: headsOf(t, spPr),
            dash: dashOf(t, spPr),
          }
        : null,
  };
}

function built(r: PieceReader, el: number, name: string, nv: ReturnType<typeof nonVisual>): Built {
  const t = r.t;
  if (name === "graphicFrame") return frame(r, el);
  if (name === "pic") return picture(r, el, nv.nvPr);
  if (name === "contentPart")
    return {
      ...NONE,
      kind: "ink",
      xfrm: null,
      text: null,
      spPr: undefined,
      kept: r.keep("ink", relParts(r, [nsAttr(t, el, R, "id")])),
    };
  if (name === "grpSp") {
    const pr = kid(t, el, "grpSpPr", P);
    return {
      ...NONE,
      kind: "group",
      xfrm: readXfrm(t, pr === undefined ? undefined : kid(t, pr, "xfrm", A)),
      text: null,
      spPr: pr,
    };
  }
  return shape(r, el, name === "cxnSp" ? "cxnSp" : "sp", nv.inner);
}

/** Text placeholders and text boxes are "text"; any other p:sp is a shape, with or without words. */
function kindOf(
  b: Built,
  t: XmlTokens,
  inner: number | undefined,
  ph: PieceModel["placeholder"],
): PieceKind {
  if (b.kind !== "shape") return b.kind;
  return ph !== null || (inner !== undefined && bool(attr(t, inner, "txBox"), false))
    ? "text"
    : "shape";
}

function placed(
  r: PieceReader,
  b: Built,
  ph: PieceModel["placeholder"],
  groups: readonly Xfrm[],
): { box: Box; boxFrom: PieceModel["boxFrom"] } {
  const own = b.xfrm ?? null;
  if (own !== null)
    return { box: slideBox({ box: boxOf(own), rot: own.rot }, groups), boxFrom: "slide" };
  const up = ph === null ? null : r.inherited(ph);
  if (up === null) return { box: ZERO, boxFrom: "none" };
  return { box: slideBox({ box: up.box, rot: 0 }, groups), boxFrom: up.from };
}

/** p:cNvPr's id, name, descr, title, link and hidden. */
function identity(
  t: XmlTokens,
  cNvPr: number | undefined,
): Pick<PieceModel, "fileId" | "name" | "alt" | "altTitle" | "link" | "hidden"> {
  if (cNvPr === undefined) return { fileId: 0, name: "", alt: null, altTitle: null, hidden: false };
  const link = linkOf(t, cNvPr);
  return {
    fileId: int(attr(t, cNvPr, "id")) ?? 0,
    name: attr(t, cNvPr, "name") ?? "",
    alt: attr(t, cNvPr, "descr") ?? null,
    altTitle: attr(t, cNvPr, "title") ?? null,
    ...(link === undefined ? {} : { link }),
    hidden: bool(attr(t, cNvPr, "hidden"), false),
  };
}

function piece(
  r: PieceReader,
  el: number,
  groups: readonly Xfrm[],
  alternate: boolean,
): PieceModel {
  const t = r.t;
  const name = localName(tagName(t, el));
  const nv = nonVisual(t, el);
  const ph = placeholderOf(t, nv.nvPr);
  const b = built(r, el, name, nv);
  const inner = b.xfrm === null ? groups : [b.xfrm, ...groups];
  return {
    ...identity(t, nv.cNvPr),
    kind: kindOf(b, t, nv.inner, ph),
    placeholder: ph,
    xfrm: b.xfrm,
    ...placed(r, b, ph, groups),
    rotation: b.xfrm?.rot ?? 0,
    flipH: b.xfrm?.flipH ?? false,
    flipV: b.xfrm?.flipV ?? false,
    geometry: geometryOf(t, b.spPr),
    ...adjustsOf(t, b.spPr),
    ...ownFormsOf(t, b.spPr),
    fill: fillIn(t, b.spPr),
    style: styleOf(t, el),
    outline: outlineOf(t, b.spPr, el),
    text: b.text,
    children: b.kind === "group" ? readPieces(r, el, inner, alternate) : [],
    picture: b.picture,
    table: b.table,
    connector: b.connector,
    kept: b.kept,
    alternate,
    src: spanOf(t, r.part, el),
  };
}

/** The pieces of a p:spTree or p:grpSp, back to front. groups: the enclosing groups' transforms, innermost first. */
export function readPieces(
  r: PieceReader,
  tree: number,
  groups: readonly Xfrm[] = [],
  alternate = false,
): PieceModel[] {
  const t = r.t;
  const out: PieceModel[] = [];
  for (const c of childElements(t, tree)) {
    if (isPiece(t, c)) out.push(piece(r, c, groups, alternate));
    else if (isEl(t, c, "AlternateContent", MC)) {
      const branch = alternateBranch(t, c);
      const inner =
        branch === undefined ? [] : childElements(t, branch).filter((x) => isPiece(t, x));
      for (const x of inner) out.push(piece(r, x, groups, true));
    }
  }
  return out;
}
