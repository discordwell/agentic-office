// A drawing's shapes as PowerPoint writes an inserted one (ECMA-376 Part 1): p:sp with a preset, or a custom geometry
// in its own box's units for a freeform; p:cxnSp for a line, its arrowheads at its ends; a text box whose words never
// wrap, as one made with a click. A theme colour stays the theme's, and a colour the theme holds is written as it.
import type { Box } from "@agentic-office/types";
import type { DrawnText, Geometry, Ink, Run, Stroke, WordLine } from "../../drawing/index.ts";
import { escapeAttribute, escapeText } from "../../xml/escape.ts";
import { eastAsianXml } from "../east-asian-face.ts";
import { xfrmXml, type Px } from "../shapes/xml.ts";

/** What the shapes share: the slide's prefixes and language, its colours, its words' face and where a unit falls. */
export interface Brush {
  readonly x: Px;
  /** EMU in one of the drawing's units. */
  readonly k: number;
  readonly dx: number;
  readonly dy: number;
  /** The theme's name for a colour it holds; null for one it does not. */
  readonly slotOf: (rgb: string) => string | null;
  /** The colour that reads on a fill; on the slide, for null. */
  readonly over: (fill: Ink | null) => Ink;
  /** The words' typeface; null: the theme's body face. */
  readonly face: string | null;
  /** How far over a line its words stand at size 1. */
  readonly ascent: number;
}

const EMU_PER_PT = 12_700;
/** The thinnest line a drawing leaves on a slide, a quarter point. */
const HAIR = 3_175;

const colorXml = (b: Brush, ink: Ink): string => {
  const { a } = b.x;
  const slot = "ref" in ink.color ? ink.color.ref : b.slotOf(ink.color.rgb);
  const [el, val] = slot === null && "rgb" in ink.color ? ["srgbClr", ink.color.rgb] : ["schemeClr", slot ?? "tx1"];
  const alpha = ink.alpha >= 0.995 ? "" : `<${a}alpha val="${Math.round(ink.alpha * 100_000)}"/>`;
  return alpha === "" ? `<${a}${el} val="${val}"/>` : `<${a}${el} val="${val}">${alpha}</${a}${el}>`;
};
const fillXml = (b: Brush, ink: Ink | null): string =>
  ink === null || ink.alpha <= 0 ? `<${b.x.a}noFill/>` : `<${b.x.a}solidFill>${colorXml(b, ink)}</${b.x.a}solidFill>`;

/** The dash PowerPoint names that looks most like the one typed, by its first stretch over the line's width. */
function dashXml(b: Brush, s: Stroke): string {
  const [on = 0] = s.dash;
  if (on <= 0) return "";
  const n = on / s.width;
  const name = n <= 1.5 ? "sysDot" : n <= 3.5 ? "sysDash" : n <= 6 ? "dash" : "lgDash";
  return `<${b.x.a}prstDash val="${name}"/>`;
}

function strokeXml(b: Brush, s: Stroke | null): string {
  const { a } = b.x;
  if (s === null) return `<${a}ln><${a}noFill/></${a}ln>`;
  const w = Math.max(HAIR, Math.round(s.width * b.k));
  const head = (el: string, on: boolean): string => (on ? `<${a}${el} type="triangle"/>` : "");
  const join = s.round ? `<${a}round/>` : `<${a}miter lim="800000"/>`;
  return `<${a}ln w="${w}"${s.round ? ' cap="rnd"' : ""}>${fillXml(b, s.ink)}${dashXml(b, s)}${join}${head("headEnd", s.heads.start)}${head("tailEnd", s.heads.end)}</${a}ln>`;
}

function pathXml(b: Brush, g: Extract<Geometry, { kind: "path" }>, box: Box, filled: boolean): string {
  const { a } = b.x;
  const pt = (x: number, y: number): string =>
    `<${a}pt x="${Math.round(b.dx + b.k * x) - box.x}" y="${Math.round(b.dy + b.k * y) - box.y}"/>`;
  const drawn = g.segments
    .map((s) => {
      if (s[0] === "Z") return `<${a}close/>`;
      if (s[0] === "C") return `<${a}cubicBezTo>${pt(s[1], s[2])}${pt(s[3], s[4])}${pt(s[5], s[6])}</${a}cubicBezTo>`;
      const el = s[0] === "M" ? "moveTo" : "lnTo";
      return `<${a}${el}>${pt(s[1], s[2])}</${a}${el}>`;
    })
    .join("");
  return (
    `<${a}custGeom><${a}avLst/><${a}gdLst/><${a}ahLst/><${a}cxnLst/><${a}rect l="0" t="0" r="r" b="b"/>` +
    `<${a}pathLst><${a}path w="${box.w}" h="${box.h}"${filled ? "" : ' fill="none"'}>${drawn}</${a}path></${a}pathLst></${a}custGeom>`
  );
}

function presetXml(a: string, prst: string, adj: readonly number[]): string {
  if (adj.length === 0) return `<${a}prstGeom prst="${prst}"><${a}avLst/></${a}prstGeom>`;
  const guides = adj.map((v, i) => `<${a}gd name="adj${adj.length === 1 ? "" : i + 1}" fmla="val ${Math.round(v * 100_000)}"/>`);
  return `<${a}prstGeom prst="${prst}"><${a}avLst>${guides.join("")}</${a}avLst></${a}prstGeom>`;
}

function geometryXml(b: Brush, g: Exclude<Geometry, { kind: "line" }>, box: Box, filled: boolean): string {
  const { a } = b.x;
  if (g.kind === "path") return pathXml(b, g, box, filled);
  if (g.kind === "preset") return presetXml(a, g.prst, g.adj ?? []);
  if (g.kind === "arc") {
    const end = (n: 1 | 2, deg: number): string => `<${a}gd name="adj${n}" fmla="val ${Math.round(deg * 60_000) % 21_600_000}"/>`;
    return `<${a}prstGeom prst="arc"><${a}avLst>${end(1, g.from)}${end(2, g.to)}</${a}avLst></${a}prstGeom>`;
  }
  const adj = Math.min(50_000, Math.round((g.radius * b.k * 100_000) / Math.max(1, Math.min(box.w, box.h))));
  return `<${a}prstGeom prst="roundRect"><${a}avLst><${a}gd name="adj" fmla="val ${adj}"/></${a}avLst></${a}prstGeom>`;
}

function runXml(b: Brush, r: Run, on: Ink | null): string {
  const { a, lang } = b.x;
  const sz = Math.max(100, Math.round((r.size * b.k * 100) / EMU_PER_PT / 50) * 50);
  const props = `lang="${escapeAttribute(lang)}" sz="${sz}"${r.bold ? ' b="1"' : ""}${r.italic ? ' i="1"' : ""} dirty="0"`;
  const face = b.face === null ? "" : `<${a}latin typeface="${escapeAttribute(b.face)}"/>`;
  return `<${a}r><${a}rPr ${props}>${fillXml(b, r.ink ?? b.over(on))}${face}${eastAsianXml(a, b.x.eastAsia, r.text)}</${a}rPr><${a}t>${escapeText(r.text)}</${a}t></${a}r>`;
}

const ALIGN = { start: "l", middle: "ctr", end: "r" } as const;

/** A line's distance from the one over it, in points past a single line's: space before it, or lines set closer. */
function leadXml(b: Brush, l: WordLine, pitch: number): string {
  const { a } = b.x;
  const pt = (l.lead * b.k) / EMU_PER_PT;
  if (Math.abs(pt) < 0.5) return "";
  const points = (el: string, v: number): string => `<${a}${el}><${a}spcPts val="${Math.round(v * 100)}"/></${a}${el}>`;
  return pt > 0 ? points("spcBef", pt) : points("lnSpc", (pitch * b.k) / EMU_PER_PT + pt);
}

function wordsXml(b: Brush, words: readonly WordLine[], align: DrawnText["align"], on: Ink | null): string {
  const { a } = b.x;
  return words
    .map((l) => {
      const lead = leadXml(b, l, 1.2 * Math.max(...l.runs.map((r) => r.size)));
      const pPr = lead === "" ? `<${a}pPr algn="${ALIGN[align]}"/>` : `<${a}pPr algn="${ALIGN[align]}">${lead}</${a}pPr>`;
      return `<${a}p>${pPr}${l.runs.map((r) => runXml(b, r, on)).join("")}</${a}p>`;
    })
    .join("");
}

export interface Placed {
  readonly id: number;
  readonly name: string;
  /** Before its turn. */
  readonly box: Box;
  readonly turn: number;
}

export function shapeXml(
  b: Brush,
  p: Placed,
  s: { readonly geometry: Exclude<Geometry, { kind: "line" }>; readonly fill: Ink | null; readonly stroke: Stroke | null; readonly words: readonly WordLine[]; readonly wraps: boolean },
): string {
  const { p: pp, a } = b.x;
  const body =
    s.words.length === 0
      ? ""
      : `<${pp}txBody><${a}bodyPr wrap="${s.wraps ? "square" : "none"}" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"/><${a}lstStyle/>` +
        `${wordsXml(b, s.words, "middle", s.fill)}</${pp}txBody>`;
  return (
    `<${pp}sp><${pp}nvSpPr><${pp}cNvPr id="${p.id}" name="${escapeAttribute(p.name)}"/><${pp}cNvSpPr/><${pp}nvPr/></${pp}nvSpPr>` +
    `<${pp}spPr>${xfrmXml(a, p.box, { turn: p.turn })}${geometryXml(b, s.geometry, p.box, s.fill !== null)}${fillXml(b, s.fill)}${strokeXml(b, s.stroke)}</${pp}spPr>` +
    `${body}</${pp}sp>`
  );
}

export function lineXml(b: Brush, p: Placed, rising: boolean, stroke: Stroke): string {
  const { p: pp, a } = b.x;
  const headed = stroke.heads.start || stroke.heads.end;
  return (
    `<${pp}cxnSp><${pp}nvCxnSpPr><${pp}cNvPr id="${p.id}" name="${escapeAttribute(p.name)}"/><${pp}cNvCxnSpPr/><${pp}nvPr/></${pp}nvCxnSpPr>` +
    `<${pp}spPr>${xfrmXml(a, p.box, { flipV: rising })}<${a}prstGeom prst="${headed ? "straightConnector1" : "line"}"><${a}avLst/></${a}prstGeom>${strokeXml(b, stroke)}</${pp}spPr></${pp}cxnSp>`
  );
}

export function textXml(b: Brush, p: Placed, t: DrawnText): string {
  const { p: pp, a } = b.x;
  return (
    `<${pp}sp><${pp}nvSpPr><${pp}cNvPr id="${p.id}" name="${escapeAttribute(p.name)}"/><${pp}cNvSpPr txBox="1"/><${pp}nvPr/></${pp}nvSpPr>` +
    `<${pp}spPr>${xfrmXml(a, p.box, { turn: p.turn })}<${a}prstGeom prst="rect"><${a}avLst/></${a}prstGeom><${a}noFill/></${pp}spPr>` +
    `<${pp}txBody><${a}bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="t"><${a}spAutoFit/></${a}bodyPr><${a}lstStyle/>` +
    `${wordsXml(b, t.words, t.align, t.on)}</${pp}txBody></${pp}sp>`
  );
}
