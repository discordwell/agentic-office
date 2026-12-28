// Properties of a run, a paragraph, a table, a row or a cell as elements, and what one file changed of them put onto
// another's: element by element, those of spacing, indent and fonts value by value, so that a new space before keeps
// the space after that the other side set.
import type { Turn } from "../compare/look.ts";
import { PPR_ORDER } from "../revisions/write/para.ts";
import { RPR_ORDER } from "../revisions/write/format.ts";

export type Kind = "rPr" | "pPr" | "tblPr" | "trPr" | "tcPr";

/** The elements that give each value of a look (compare/look.ts), by its name. */
const RUN: Readonly<Record<string, readonly string[]>> = {
  size: ["sz", "szCs"],
  bold: ["b", "bCs"],
  italic: ["i", "iCs"],
  underlined: ["u"],
  struck: ["strike"],
  "double struck": ["dstrike"],
  place: ["vertAlign"],
  hidden: ["vanish"],
  colour: ["color"],
  highlight: ["highlight"],
  language: ["lang"],
  "character style": ["rStyle"],
  "~all capitals": ["caps"],
  "~small capitals": ["smallCaps"],
  "~letter spacing": ["spacing"],
  "~kerning": ["kern"],
  "~raised or lowered words": ["position"],
  "~letter width": ["w"],
  "~shading of words": ["shd"],
  "~border of words": ["bdr"],
};
const PARA: Readonly<Record<string, readonly string[]>> = {
  style: ["pStyle"],
  "list level": ["numPr"],
  numbers: ["numPr"],
  "outline level": ["outlineLvl"],
  alignment: ["jc"],
  indent: ["ind"],
  "right indent": ["ind"],
  "first line": ["ind"],
  "space before": ["spacing"],
  "space after": ["spacing"],
  "line spacing": ["spacing"],
  "keep with next": ["keepNext"],
  "keep lines together": ["keepLines"],
  "page break before": ["pageBreakBefore"],
  "right to left": ["bidi"],
  border: ["pBdr"],
  "~border": ["pBdr"],
  shading: ["shd"],
  "tab stops": ["tabs"],
  "~leaders of the tab stops": ["tabs"],
  "~frame": ["framePr"],
  "~space between paragraphs of one style": ["contextualSpacing"],
  "~text direction": ["textDirection"],
};
const TABLE: Readonly<Record<string, readonly string[]>> = {
  "table style": ["tblStyle", "tblLook"],
  "column widths": ["tblW"],
  alignment: ["jc"],
  "indent of the table": ["tblInd"],
  "fixed columns": ["tblLayout"],
  floating: ["tblpPr", "tblOverlap"],
  "~width of the table": ["tblW"],
  "~margins of the cells": ["tblCellMar"],
  "~shading of the table": ["shd"],
};
const ROW: Readonly<Record<string, readonly string[]>> = {
  height: ["trHeight"],
  "header row": ["tblHeader"],
  "kept on one page": ["cantSplit"],
};
const CELL: Readonly<Record<string, readonly string[]>> = {
  shading: ["shd"],
  "columns covered": ["gridSpan", "tcW"],
  "joined downwards": ["vMerge"],
  lines: ["tcBorders"],
  "vertical alignment": ["vAlign"],
  "text direction": ["textDirection"],
  "~margins of the cell": ["tcMar"],
};
const NAMES: Readonly<Record<Kind, Readonly<Record<string, readonly string[]>>>> = { rPr: RUN, pPr: PARA, tblPr: TABLE, trPr: ROW, tcPr: CELL };
const FONTS: ReadonlySet<string> = new Set(["font"]);

const order = (names: string): readonly string[] => names.split(" ").map((x) => `w:${x}`);
const ORDER: Readonly<Record<Kind, readonly string[]>> = {
  rPr: RPR_ORDER,
  pPr: PPR_ORDER,
  tblPr: order("tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange"),
  trPr: order("cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange"),
  tcPr: order("cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange"),
};

/** The elements that no value of a look names, told together as other formatting. */
const OTHER = "other";
const PLAIN = "noProof webHidden specVanish cs rtl ins del moveFrom moveTo rPrChange rPr sectPr pPrChange cnfStyle suppressAutoHyphens autoSpaceDE autoSpaceDN adjustRightInd snapToGrid overflowPunct topLinePunct kinsoku wordWrap textAlignment widowControl suppressLineNumbers".split(" ").map((x) => `w:${x}`);
const named = (kind: Kind): Set<string> => new Set([...Object.values(NAMES[kind]).flat().map((x) => `w:${x}`), "w:rFonts", ...PLAIN]);

/** The names of the elements that hold the values of `turns`, as "w:jc". */
export function elementsOf(kind: Kind, turns: readonly Turn[]): Set<string> {
  const out = new Set<string>();
  if (turns.some((t) => t.name === "~other formatting")) out.add(OTHER);
  for (const { name } of turns) {
    const own = NAMES[kind][name];
    for (const e of own ?? (kind === "rPr" && (FONTS.has(name) || / font$|^font /u.test(name)) ? ["rFonts"] : [])) out.add(`w:${e}`);
  }
  if (kind === "tblPr" && turns.some((t) => t.name === "lines")) out.add("w:tblBorders");
  // Which of a run's fonts, sizes and languages its words show follows from these.
  if (kind === "rPr" && out.size > 0) for (const e of ["w:rtl", "w:cs", ...(out.has("w:lang") ? ["w:rFonts"] : [])]) out.add(e);
  return out;
}

export interface Prop {
  readonly name: string;
  readonly xml: string;
}
/** The children of a properties element, given as markup; none for "". */
export function propsIn(xml: string): Prop[] {
  const out: Prop[] = [];
  const TAG = /<(\/?)([^\s/>]+)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/gu;
  let depth = 0;
  let start = 0;
  let name = "";
  for (const m of xml.matchAll(TAG)) {
    const close = m[1] === "/";
    const empty = m[4] === "/";
    if (close) depth--;
    if (!close && depth === 1) [start, name] = [m.index, m[2] ?? ""];
    if ((close && depth === 1) || (empty && depth === 1)) out.push({ name, xml: xml.slice(start, m.index + m[0].length) });
    if (!close && !empty) depth++;
  }
  return out;
}

const attrsOf = (xml: string): Map<string, string> =>
  new Map([...(/^<[^>]*>/u.exec(xml)?.[0] ?? "").matchAll(/\s([^\s=]+)=(?:"([^"]*)"|'([^']*)')/gu)].map((m) => [m[1] ?? "", m[2] ?? m[3] ?? ""] as const));
const said = (xml: string | undefined): string =>
  xml === undefined ? "none" : `${[...attrsOf(xml)].filter(([k]) => !/rsid/u.test(k) && !(k === "w:id" && STATE.test(xml))).sort().join()}${xml.replace(/^<[^>]*>/u, "")}`;

/** The tracked changes that stand among properties, of a look or of a row or cell put in or struck, whose ids each saving counts anew. */
const STATE = /^<w:(?:(?:rPr|pPr|tblPr|trPr|tcPr|sectPr)Change|ins|del|cellIns|cellDel|cellMerge)\b/u;
/** The names of the tracked changes among properties that one of `base` and `theirs` has and the other not. `only`: their ids; null for all. */
export function decidedIn(base: string, theirs: string, only: ReadonlySet<string> | null = null): Set<string> {
  const [b, t] = [base, theirs].map((x) => new Map(propsIn(x).flatMap((p) => (STATE.test(p.xml) ? [[p.name, p.xml] as const] : [])))) as [Map<string, string>, Map<string, string>];
  const by = (xml: string | undefined): string => (xml === undefined ? "" : ["w:author", "w:date"].map((k) => attrsOf(xml).get(k) ?? "").join("\u0000"));
  const asked = (xml: string | undefined): boolean => only === null || only.has(attrsOf(xml ?? "").get("w:id") ?? "");
  return new Set([...b.keys(), ...t.keys()].filter((name) => by(b.get(name)) !== by(t.get(name)) && (asked(b.get(name)) || asked(t.get(name)))));
}

/** Properties whose attributes are each a value of its own. */
const BY_VALUE: ReadonlySet<string> = new Set(["w:spacing", "w:ind", "w:rFonts", "w:lang"]);
/** Attributes that say one thing between them. */
const TOGETHER: readonly (readonly string[])[] = [
  ["w:line", "w:lineRule"],
  ["w:firstLine", "w:hanging", "w:firstLineChars", "w:hangingChars"],
  ["w:left", "w:start", "w:leftChars", "w:startChars"],
  ["w:right", "w:end", "w:rightChars", "w:endChars"],
  ["w:before", "w:beforeLines", "w:beforeAutospacing"],
  ["w:after", "w:afterLines", "w:afterAutospacing"],
  ["w:ascii", "w:asciiTheme"],
  ["w:hAnsi", "w:hAnsiTheme"],
  ["w:cs", "w:cstheme"],
  ["w:eastAsia", "w:eastAsiaTheme"],
];
const groupOf = (attr: string): readonly string[] => TOGETHER.find((g) => g.includes(attr)) ?? [attr];

function byValue(name: string, base: string | undefined, theirs: string | undefined, now: string | undefined, prefer: "now" | "theirs"): { xml: string | undefined; clash: boolean } {
  const [b, t, n] = [base, theirs, now].map((x) => (x === undefined ? new Map<string, string>() : attrsOf(x))) as [Map<string, string>, Map<string, string>, Map<string, string>];
  const out = new Map(n);
  let clash = false;
  for (const group of new Set([...b.keys(), ...t.keys()].map((k) => groupOf(k)))) {
    const [vb, vt, vn] = [b, t, n].map((m) => group.map((k) => m.get(k) ?? "").join("|"));
    if (vb === vt || vt === vn) continue;
    if (vn !== vb) clash = true;
    if (vn !== vb && prefer === "now") continue;
    for (const k of group) {
      out.delete(k);
      const v = t.get(k);
      if (v !== undefined) out.set(k, v);
    }
  }
  return { xml: out.size === 0 ? undefined : `<${name}${[...out].map(([k, v]) => ` ${k}="${v}"`).join("")}/>`, clash };
}

const on = (name: string) => (v: string | null): string => (v === null ? `<w:${name} w:val="0"/>` : `<w:${name}/>`);
const twips = (v: string | null): string => String(Math.round(Number(/-?[\d.]+/u.exec(v ?? "0")?.[0] ?? 0) * 20));
/** The element that says a value of a look outright, for words or a paragraph whose styles there say another. */
const OUTRIGHT: Readonly<Record<string, readonly [string, (value: string | null) => string]>> = {
  size: ["w:sz", (v) => `<w:sz w:val="${String(Math.round(Number(/[\d.]+/u.exec(v ?? "10")?.[0] ?? 10) * 2))}"/>`],
  bold: ["w:b", on("b")],
  italic: ["w:i", on("i")],
  struck: ["w:strike", on("strike")],
  underlined: ["w:u", (v) => `<w:u w:val="${v === null ? "none" : "single"}"/>`],
  colour: ["w:color", (v) => `<w:color w:val="${v ?? "auto"}"/>`],
  highlight: ["w:highlight", (v) => `<w:highlight w:val="${v ?? "none"}"/>`],
  font: ["w:rFonts", (v) => (v === null ? "" : `<w:rFonts w:ascii="${v.replace(/"/gu, "&quot;")}" w:hAnsi="${v.replace(/"/gu, "&quot;")}"/>`)],
  alignment: ["w:jc", (v) => `<w:jc w:val="${{ centered: "center", justified: "both" }[v ?? "left"] ?? v ?? "left"}"/>`],
  "space before": ["w:spacing", (v) => `<w:spacing w:before="${twips(v)}"/>`],
  "space after": ["w:spacing", (v) => `<w:spacing w:after="${twips(v)}"/>`],
  "keep with next": ["w:keepNext", on("keepNext")],
  "keep lines together": ["w:keepLines", on("keepLines")],
};

/**
 * Properties of `now` with each value of `turns` said outright where neither side's own properties say it and the styles
 * of `now`, whose look with none is `plain`, give another.
 */
export function outright(kind: Kind, xml: string, turns: readonly Turn[], plain: ReadonlyMap<string, string>): string {
  let out = xml;
  for (const t of turns) {
    const [name, make] = OUTRIGHT[t.name] ?? [];
    if (name === undefined || make === undefined || !elementsOf(kind, [t]).has(name) || (plain.get(t.name) ?? null) === t.now) continue;
    const had = propsIn(out).find((p) => p.name === name)?.xml;
    const said = make(t.now);
    if (said === "") continue;
    if (had === undefined) out = withProp(kind, out, { name, xml: said });
    else if (BY_VALUE.has(name)) {
      const [own, more] = [attrsOf(had), attrsOf(said)];
      if ([...more.keys()].some((k) => own.has(k))) continue;
      out = withProp(kind, out, { name, xml: `<${name}${[...own, ...more].map(([k, v]) => ` ${k}="${v}"`).join("")}/>` });
    }
  }
  return out;
}

export interface Patched {
  readonly xml: string;
  /** Both sides changed one property, each its own way. */
  readonly clash: boolean;
  readonly changed: boolean;
}

/**
 * The properties element `now` ("" for none) with what `theirs` has otherwise than `base` of `elements`. `mapped`: an
 * element of `theirs` as `now`'s file writes it, a style or a list by the id it has there.
 */
export function patched(
  kind: Kind,
  { base, theirs, now }: { readonly base: string; readonly theirs: string; readonly now: string },
  elements: ReadonlySet<string>,
  prefer: "now" | "theirs",
  mapped: (p: Prop) => string = (p) => p.xml,
): Patched {
  const [b, t] = [base, theirs].map((x) => new Map(propsIn(x).map((p) => [p.name, p] as const))) as [Map<string, Prop>, Map<string, Prop>];
  const props = propsIn(now);
  let clash = false;
  let changed = false;
  const known = named(kind);
  const others = elements.has(OTHER) ? [...b.keys(), ...t.keys()].filter((name) => !known.has(name)) : [];
  for (const name of new Set([...elements, ...others])) {
    if (name === OTHER) continue;
    const [pb, pt] = [b.get(name), t.get(name)];
    if (said(pb?.xml) === said(pt?.xml)) continue;
    const k = props.findIndex((p) => p.name === name);
    const have = props[k]?.xml;
    const theirsHere = pt === undefined ? undefined : mapped(pt);
    let xml = theirsHere;
    if (BY_VALUE.has(name)) {
      const v = byValue(name, pb?.xml, theirsHere, have, prefer);
      if (v.clash) clash = true;
      xml = v.xml;
    } else if (said(have) !== said(pb?.xml) && said(have) !== said(theirsHere)) {
      clash = true;
      if (prefer === "now") continue;
    }
    if (said(have) === said(xml)) continue;
    changed = true;
    if (k >= 0) props.splice(k, 1);
    if (xml !== undefined) insert(props, { name, xml }, ORDER[kind]);
  }
  return { xml: changed ? wrapped(kind, props, now) : now, clash, changed };
}

/** Properties of a kind as one element, "" for none. `was`: the element they come from, whose tag is kept. */
export function wrapped(kind: Kind, props: readonly Prop[], was = ""): string {
  if (props.length === 0) return "";
  const open = /^<[^>]*>/u.exec(was)?.[0].replace(/\s*\/>$/u, ">") ?? `<w:${kind}>`;
  return `${open}${props.map((p) => p.xml).join("")}</w:${kind}>`;
}
export function insert(props: Prop[], p: Prop, by: readonly string[]): void {
  const rank = by.indexOf(p.name);
  const at = props.findIndex((x) => by.indexOf(x.name) > rank && rank >= 0);
  if (at < 0) props.push(p);
  else props.splice(at, 0, p);
}
export const withProp = (kind: Kind, xml: string, p: Prop): string => {
  const props = propsIn(xml).filter((x) => x.name !== p.name);
  insert(props, p, ORDER[kind]);
  return wrapped(kind, props, xml);
};
