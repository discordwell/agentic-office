// A small element the writer rewrites whole: a:pPr, a:rPr, a:endParaRPr, a:bodyPr. Its attributes as written and in
// their order, and its child elements as their source text, so every attribute and child the writer does not model is
// kept. A new attribute or child goes where the schema's order puts it.
import { escapeAttribute } from "../xml/escape.ts";
import {
  attributesOf,
  childElements,
  elementRange,
  localName,
  namespaceOf,
  tagName,
} from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

export interface ElKid {
  readonly local: string;
  readonly ns: string;
  readonly xml: string;
}
export interface El {
  readonly qname: string;
  /** Name and raw value, as written. */
  readonly attrs: readonly (readonly [string, string])[];
  readonly kids: readonly ElKid[];
}

export function readEl(t: XmlTokens, i: number): El {
  return {
    qname: tagName(t, i),
    attrs: attributesOf(t, i).map((a) => [a.name, a.raw] as const),
    kids: childElements(t, i).map((c) => {
      const r = elementRange(t, c);
      return {
        local: localName(tagName(t, c)),
        ns: namespaceOf(t, c),
        xml: t.source.slice(r.from, r.to),
      };
    }),
  };
}

export function newEl(qname: string): El {
  return { qname, attrs: [], kids: [] };
}

export function writeEl(el: El): string {
  const attrs = el.attrs.map(([n, v]) => ` ${n}="${v}"`).join("");
  if (el.kids.length === 0) return `<${el.qname}${attrs}/>`;
  return `<${el.qname}${attrs}>${el.kids.map((k) => k.xml).join("")}</${el.qname}>`;
}

/** The prefix of the element's own name, "" when unprefixed. */
export function prefixOfEl(el: El): string {
  const c = el.qname.indexOf(":");
  return c === -1 ? "" : el.qname.slice(0, c);
}

export function attrOf(el: El, name: string): string | undefined {
  return el.attrs.find(([n]) => n === name)?.[1];
}

/** The element with attribute `name` set to `value` (raw text is escaped), or removed for null, in `order`. */
export function withAttr(el: El, name: string, value: string | null, order: readonly string[]): El {
  const rest = el.attrs.filter(([n]) => n !== name);
  if (value === null) return rest.length === el.attrs.length ? el : { ...el, attrs: rest };
  const raw = escapeAttribute(value, '"');
  const at = el.attrs.findIndex(([n]) => n === name);
  if (at >= 0) return { ...el, attrs: el.attrs.map((a, k) => (k === at ? [name, raw] : a)) };
  const rank = order.indexOf(name);
  let k = rest.length;
  if (rank >= 0)
    for (let j = 0; j < rest.length; j++) {
      const r = order.indexOf(rest[j]?.[0] ?? "");
      if (r > rank) {
        k = j;
        break;
      }
    }
  return { ...el, attrs: [...rest.slice(0, k), [name, raw], ...rest.slice(k)] };
}

/**
 * The element with the children named in `replaces` (one schema choice, such as the fills) removed and `xml`, whose
 * own local name is `local`, put in their place or where `order` puts `local`. xml null only removes them.
 */
export function withKid(
  el: El,
  replaces: readonly string[],
  ns: string,
  next: { readonly local: string; readonly xml: string } | null,
  order: readonly string[],
): El {
  const first = el.kids.findIndex((c) => c.ns === ns && replaces.includes(c.local));
  const kept = el.kids.filter((c) => !(c.ns === ns && replaces.includes(c.local)));
  if (next === null) return kept.length === el.kids.length ? el : { ...el, kids: kept };
  const kid: ElKid = { local: next.local, ns, xml: next.xml };
  if (first >= 0) {
    const before = el.kids
      .slice(0, first)
      .filter((c) => !(c.ns === ns && replaces.includes(c.local)));
    return { ...el, kids: [...before, kid, ...kept.slice(before.length)] };
  }
  const rank = order.indexOf(next.local);
  let k = kept.length;
  for (let j = 0; j < kept.length; j++) {
    const c = kept[j];
    const r = c === undefined || c.ns !== ns ? -1 : order.indexOf(c.local);
    if (r > rank || (c !== undefined && c.local === "extLst")) {
      k = j;
      break;
    }
  }
  return { ...el, kids: [...kept.slice(0, k), kid, ...kept.slice(k)] };
}

/** CT_TextCharacterProperties' attributes in the schema's order, which PowerPoint writes. */
export const RPR_ATTRS: readonly string[] = [
  "kumimoji",
  "lang",
  "altLang",
  "sz",
  "b",
  "i",
  "u",
  "strike",
  "kern",
  "cap",
  "spc",
  "normalizeH",
  "baseline",
  "noProof",
  "dirty",
  "err",
  "smtClean",
  "smtId",
  "bmk",
];
/** CT_TextCharacterProperties' children in the schema's order. */
export const RPR_KIDS: readonly string[] = [
  "ln",
  "noFill",
  "solidFill",
  "gradFill",
  "blipFill",
  "pattFill",
  "grpFill",
  "effectLst",
  "effectDag",
  "highlight",
  "uLnTx",
  "uLn",
  "uFillTx",
  "uFill",
  "latin",
  "ea",
  "cs",
  "sym",
  "hlinkClick",
  "hlinkMouseOver",
  "rtl",
  "extLst",
];
export const FILLS: readonly string[] = [
  "noFill",
  "solidFill",
  "gradFill",
  "blipFill",
  "pattFill",
  "grpFill",
];
/** CT_TableCellProperties' children in the schema's order. */
export const TCPR_KIDS: readonly string[] = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D"]
  .concat(FILLS)
  .concat(["headers", "extLst"]);
/** CT_TextParagraphProperties' attributes and children in the schema's order. */
export const PPR_ATTRS: readonly string[] = [
  "marL",
  "marR",
  "lvl",
  "indent",
  "algn",
  "defTabSz",
  "rtl",
  "eaLnBrk",
  "fontAlgn",
  "latinLnBrk",
  "hangingPunct",
];
export const PPR_KIDS: readonly string[] = [
  "lnSpc",
  "spcBef",
  "spcAft",
  "buClrTx",
  "buClr",
  "buSzTx",
  "buSzPct",
  "buSzPts",
  "buFontTx",
  "buFont",
  "buNone",
  "buAutoNum",
  "buChar",
  "buBlip",
  "tabLst",
  "defRPr",
  "extLst",
];
export const BULLETS: readonly string[] = ["buNone", "buAutoNum", "buChar", "buBlip"];
