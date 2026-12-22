// A new shape's markup (ECMA-376 Part 1), as PowerPoint writes an inserted shape: p:sp with its preset geometry,
// fill and line in theme colours, and its text centred in it or, for a card, from its top with its own insets; a
// text box; a line or arrow as p:cxnSp joined to nothing; a group whose child space is its own box, so its members
// keep their slide places. A composed piece may carry an icon's custom geometry, a line drawn with round caps,
// spaced capitals and a lighter theme colour.
import type { Box, MarkSpan, ShapeWords } from "@agentic-office/types";
import { escapeAttribute, escapeText } from "../../xml/escape.ts";
import { eastAsianXml } from "../east-asian-face.ts";
import { LIGHTER, type Drawn, type Paint } from "./paint.ts";

/** The slide's prefixes with their colons, and the language its text is in. */
export interface Px {
  readonly p: string;
  readonly a: string;
  readonly lang: string;
  /** The face of a run that names none, where the deck's slides show another than the theme's (shown-face.ts). */
  readonly face?: string;
  /** The face of a run's East Asian letters, where the deck's slides name one. */
  readonly eastAsia?: string;
}
/** A paragraph's words and look; what its words are marked is shown over the look: bold words stay bold. */
export interface Para extends ShapeWords {
  readonly sizePt: number | null;
  readonly bold: boolean;
  readonly color: Drawn;
  readonly align: "l" | "ctr" | "r";
  /** Space after, in hundredths of a point; absent: the paragraph's own. */
  readonly after?: number;
  /** Space before, in hundredths of a point; absent: the paragraph's own. */
  readonly before?: number;
  /**
   * How far its lines stand in from the left, in EMU, where something is drawn before its card's first line; 0 on the
   * lines after it, as LibreOffice carries an indent on to a paragraph that names none. A list's lines have their own.
   */
  readonly indent?: number;
  /**
   * Capitals, with this spacing in hundredths of a point: 0 for a badge, since added spacing breaks a page's text into
   * letters for a reader of its PDF.
   */
  readonly caps?: number;
  /** The run's face: "+mj-lt" for the theme's heading face; absent: the theme's body face. */
  readonly font?: string;
}
export interface Insets {
  readonly l: number;
  readonly t: number;
  readonly r: number;
  readonly b: number;
}

/** A box as an a:xfrm: turned clockwise by `turn` degrees, upside down, or a group's, its members' space its own. */
export const xfrmXml = (
  a: string,
  b: Box,
  o: { readonly turn?: number; readonly flipV?: boolean; readonly child?: boolean } = {},
): string =>
  `<${a}xfrm${o.turn ? ` rot="${Math.round(o.turn * 60_000)}"` : ""}${o.flipV === true ? ' flipV="1"' : ""}><${a}off x="${b.x}" y="${b.y}"/><${a}ext cx="${b.w}" cy="${b.h}"/>` +
  (o.child === true ? `<${a}chOff x="${b.x}" y="${b.y}"/><${a}chExt cx="${b.w}" cy="${b.h}"/>` : "") +
  `</${a}xfrm>`;

export function fillXml(a: string, p: Drawn): string {
  if (p === "none") return `<${a}noFill/>`;
  if ("rgb" in p) return `<${a}solidFill><${a}srgbClr val="${p.rgb}"/></${a}solidFill>`;
  const m = p.mod === undefined ? null : LIGHTER[p.mod];
  const mods = m === null ? "" : `<${a}lumMod val="${m[0]}"/><${a}lumOff val="${m[1]}"/>`;
  return mods === ""
    ? `<${a}solidFill><${a}schemeClr val="${p.ref}"/></${a}solidFill>`
    : `<${a}solidFill><${a}schemeClr val="${p.ref}">${mods}</${a}schemeClr></${a}solidFill>`;
}

function lineXml(a: string, p: Drawn | null, w: number, arrow: boolean, round = false): string {
  if (p === null) return "";
  if (p === "none") return `<${a}ln><${a}noFill/></${a}ln>`;
  const cap = round ? ' cap="rnd"' : "";
  const join = round ? `<${a}round/>` : "";
  return `<${a}ln w="${w}"${cap}>${fillXml(a, p)}${join}${arrow ? `<${a}tailEnd type="triangle"/>` : ""}</${a}ln>`;
}

/** A text's words, their marks and its bullet alone, of whatever else it holds. */
export const wordsAlone = ({ text, marks, bullet }: ShapeWords): ShapeWords => ({
  text,
  ...(marks === undefined ? {} : { marks }),
  ...(bullet === undefined ? {} : { bullet }),
});

/** A list's paragraph at a size: its p:pPr attributes and its bullet, the words hanging a little over an em from it. */
export function bulletXml(a: string, sizePt: number | null): { readonly attrs: string; readonly mark: string } {
  const room = Math.round((sizePt ?? 18) * 12_700 * 1.1);
  return { attrs: ` marL="${room}" indent="-${room}"`, mark: `<${a}buFont typeface="Arial"/><${a}buChar char="•"/>` };
}

/** The run attributes of a mark, but bold's, which a paragraph's own words may have too. */
const MARKED = { i: ' i="1"', u: ' u="sng"', s: ' strike="sngStrike"', sup: ' baseline="30000"', sub: ' baseline="-25000"' } as const;

/** The words cut where their marks change, each piece with its marks. */
function piecesOf(para: ShapeWords): { readonly text: string; readonly marks: MarkSpan["marks"] }[] {
  const out: { text: string; marks: MarkSpan["marks"] }[] = [];
  let at = 0;
  for (const s of para.marks ?? []) {
    out.push({ text: para.text.slice(at, s.from), marks: [] }, { text: para.text.slice(s.from, s.to), marks: s.marks });
    at = s.to;
  }
  return [...out, { text: para.text.slice(at), marks: [] }].filter((q) => q.text !== "");
}

function paraXml(x: Px, para: Para): string {
  const { a } = x;
  const sz = para.sizePt === null ? "" : ` sz="${Math.round(para.sizePt * 100)}"`;
  const caps = para.caps === undefined ? "" : ` cap="all" spc="${para.caps}"`;
  const propsOf = (marks: MarkSpan["marks"]): string => {
    const b = para.bold || marks.includes("b") ? ' b="1"' : "";
    const own = marks.map((m) => (m === "b" ? "" : MARKED[m])).join("");
    return `lang="${escapeAttribute(x.lang)}"${sz}${b}${own}${caps} dirty="0"`;
  };
  const font = para.font ?? x.face;
  const face = font === undefined ? "" : `<${a}latin typeface="${escapeAttribute(font)}"/>`;
  // A ↵ in the words is a line break, as the folder writes one.
  const runXml = (q: ReturnType<typeof piecesOf>[number]): string => {
    const rPr = `<${a}rPr ${propsOf(q.marks)}>${fillXml(a, para.color)}${face}${eastAsianXml(a, x.eastAsia, q.text)}</${a}rPr>`;
    return q.text
      .split("↵")
      .map((t) => (t === "" ? "" : `<${a}r>${rPr}<${a}t>${escapeText(t)}</${a}t></${a}r>`))
      .join(`<${a}br>${rPr}</${a}br>`);
  };
  const run = para.text === "" ? `<${a}endParaRPr ${propsOf([])}/>` : piecesOf(para).map(runXml).join("");
  const space = (el: string, v: number | undefined): string =>
    v === undefined ? "" : `<${a}${el}><${a}spcPts val="${v}"/></${a}${el}>`;
  const list = para.bullet === true ? bulletXml(a, para.sizePt) : { attrs: "", mark: "" };
  const inner = `${space("spcBef", para.before)}${space("spcAft", para.after)}${list.mark}`;
  const attrs = para.indent === undefined || para.bullet === true ? list.attrs : ` marL="${para.indent}" indent="0"`;
  const pPr =
    inner === ""
      ? `<${a}pPr${attrs} algn="${para.align}"/>`
      : `<${a}pPr${attrs} algn="${para.align}">${inner}</${a}pPr>`;
  return `<${a}p>${pPr}${run}</${a}p>`;
}

function bodyXml(x: Px, s: SpSpec): string {
  if (s.paras.length === 0) return "";
  const { p, a } = x;
  const i = s.insets;
  const ins = i === undefined ? "" : ` lIns="${i.l}" tIns="${i.t}" rIns="${i.r}" bIns="${i.b}"`;
  return (
    `<${p}txBody><${a}bodyPr wrap="square"${ins} rtlCol="0" anchor="${s.anchor}">${s.fitUnsaid === true ? "" : `<${a}noAutofit/>`}</${a}bodyPr><${a}lstStyle/>` +
    `${s.paras.map((q) => paraXml(x, q)).join("")}</${p}txBody>`
  );
}

export interface SpSpec {
  readonly id: number;
  readonly name: string;
  readonly prst: string;
  readonly box: Box;
  readonly fill: Drawn;
  readonly line: Drawn | null;
  readonly paras: readonly Para[];
  readonly anchor: "t" | "ctr" | "b";
  /** Its body says nothing of how it fits its words, as a shape PowerPoint inserts; absent: they never change it. */
  readonly fitUnsaid?: boolean;
  readonly textBox: boolean;
  /** In EMU; absent: PowerPoint's default insets. */
  readonly insets?: Insets;
  /** The preset's adjust value; absent: its default. */
  readonly adj?: number;
  /** An icon's a:custGeom in place of the preset, drawn by its line alone. */
  readonly geom?: string;
  /** The line's width in EMU; absent: 1 pt. Round caps and joins when `geom` is set. */
  readonly lineW?: number;
  /** p:cNvPr descr, a picture-like piece's description. */
  readonly descr?: string;
}

const avXml = (a: string, adj: number | undefined): string =>
  adj === undefined
    ? `<${a}avLst/>`
    : `<${a}avLst><${a}gd name="adj" fmla="val ${adj}"/></${a}avLst>`;

export function spXml(x: Px, s: SpSpec): string {
  const { p, a } = x;
  const descr = s.descr === undefined ? "" : ` descr="${escapeAttribute(s.descr)}"`;
  const geometry = s.geom ?? `<${a}prstGeom prst="${s.prst}">${avXml(a, s.adj)}</${a}prstGeom>`;
  const line = lineXml(a, s.line, s.lineW ?? 12_700, false, s.geom !== undefined);
  return (
    `<${p}sp><${p}nvSpPr><${p}cNvPr id="${s.id}" name="${escapeAttribute(s.name)}"${descr}/><${p}cNvSpPr${s.textBox ? ' txBox="1"' : ""}/><${p}nvPr/></${p}nvSpPr>` +
    `<${p}spPr>${xfrmXml(a, s.box)}${geometry}${fillXml(a, s.fill)}${line}</${p}spPr>` +
    `${bodyXml(x, s)}</${p}sp>`
  );
}

/** A line or arrow from the box's top left to its bottom right, joined to no piece; 2 pt unless `w` says. */
export function cxnXml(
  x: Px,
  s: { id: number; name: string; box: Box; line: Drawn; arrow: boolean; w?: number },
): string {
  const { p, a } = x;
  return (
    `<${p}cxnSp><${p}nvCxnSpPr><${p}cNvPr id="${s.id}" name="${escapeAttribute(s.name)}"/><${p}cNvCxnSpPr/><${p}nvPr/></${p}nvCxnSpPr>` +
    `<${p}spPr>${xfrmXml(a, s.box)}<${a}prstGeom prst="${s.arrow ? "straightConnector1" : "line"}"><${a}avLst/></${a}prstGeom>${lineXml(a, s.line, s.w ?? 25_400, s.arrow)}</${p}spPr></${p}cxnSp>`
  );
}

export function groupXml(
  x: Px,
  g: { id: number; name: string; box: Box; members: string; descr?: string },
): string {
  const { p, a } = x;
  const descr = g.descr === undefined ? "" : ` descr="${escapeAttribute(g.descr)}"`;
  return (
    `<${p}grpSp><${p}nvGrpSpPr><${p}cNvPr id="${g.id}" name="${escapeAttribute(g.name)}"${descr}/><${p}cNvGrpSpPr/><${p}nvPr/></${p}nvGrpSpPr>` +
    `<${p}grpSpPr>${xfrmXml(a, g.box, { child: true })}</${p}grpSpPr>${g.members}</${p}grpSp>`
  );
}
