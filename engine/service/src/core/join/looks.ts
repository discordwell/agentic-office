// A style's look as single properties, so that two files' styles of one name can be told alike or not, and the
// document defaults of one file written as a style of another: each property by its key ("p/spacing@after",
// "r/sz", "firstRow/r/b"), its value as its own markup in the usual prefixes, or an attribute's value where the
// attributes of an element are inherited each by itself. Fonts and colours are what the file's theme makes of them.
import { child, children, toggleOn, type Named } from "../wml/names.ts";
import { attributesOf, decodeAttribute, escapeAttribute, localName } from "../xml/index.ts";
import { colourAt, shaded, type Rethemed } from "./theme.ts";

export type Look = ReadonlyMap<string, string>;

/** Elements whose attributes are inherited one by one (17.7.2 states each property by itself; these hold several). */
const SPLIT = new Set(["w:spacing", "w:ind", "w:rFonts", "w:lang"]);
/** Elements whose children are: a paragraph's border by its side, its tab stops by their place. */
const SIDES = new Set(["w:pBdr", "w:tblBorders", "w:tcBorders", "w:tblCellMar", "w:tcMar"]);
/** What says nothing of the look, or is said apart (join/styles.ts): a numbering is compared by its levels. */
const SILENT = new Set(["w:rPrChange", "w:pPrChange", "w:pStyle", "w:rStyle", "w:sectPr", "w:rPr", "w:numPr", "w:cnfStyle"]);
/** The logical names of the sides, as the physical ones a transitional file has. */
const PHYSICAL: Readonly<Record<string, string>> = { start: "left", end: "right" };
const FACE_OF: Readonly<Record<string, string>> = {
  asciiTheme: "ascii",
  hAnsiTheme: "hAnsi",
  eastAsiaTheme: "eastAsia",
  cstheme: "cs",
};

/** The properties of CT_OnOff, whose element alone says yes: off where nothing states them, and on (17.3.1, 17.3.2). */
const OFF_UNSTATED =
  "keepNext keepLines pageBreakBefore suppressLineNumbers suppressAutoHyphens topLinePunct bidi contextualSpacing mirrorIndents suppressOverlap b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof vanish webHidden rtl cs specVanish oMath";
const ON_UNSTATED = "widowControl kinsoku wordWrap overflowPunct autoSpaceDE autoSpaceDN adjustRightInd snapToGrid";
const toggle = (local: string, on: boolean): string => (on ? `<w:${local}/>` : `<w:${local} w:val="0"/>`);
const TOGGLES: ReadonlyMap<string, string> = new Map([
  ...OFF_UNSTATED.split(" ").map((x) => [x, toggle(x, false)] as const),
  ...ON_UNSTATED.split(" ").map((x) => [x, toggle(x, true)] as const),
]);

interface Attr {
  readonly ns: string;
  readonly local: string;
  readonly value: string;
}

/** An element's attributes with the theme's fonts and colours in them as the file shows them. */
function shownAttrs(n: Named, i: number, theme: Rethemed): Attr[] {
  const all = attributesOf(n.t, i).flatMap((a): Attr[] => {
    const colon = a.name.indexOf(":");
    const ns = colon < 0 ? "" : (n.scope[i]?.get(a.name.slice(0, colon)) ?? "?");
    const local = localName(a.name);
    return ns === "?" || a.name.startsWith("xmlns") || /^rsid/u.test(local) || local === "tplc"
      ? []
      : [{ ns, local, value: decodeAttribute(a.raw) }];
  });
  const has = (local: string): string | undefined => all.find((a) => a.local === local)?.value;
  const now = new Map(all.map((a) => [a.local, a] as const));
  for (const a of all) {
    const slot = FACE_OF[a.local];
    const face = slot === undefined ? null : theme.resolved("face", a.value);
    if (slot !== undefined && face !== null) now.set(slot, { ...a, local: slot, value: face });
    if (slot !== undefined && face !== null) now.delete(a.local);
    if (a.local !== "themeColor" && a.local !== "themeFill") continue;
    const own = colourAt(n.name[i] ?? "", a.local);
    const hex = theme.resolved("colour", a.value);
    if (hex !== null && !/^[0-9A-Fa-f]{6}$/u.test(has(own) ?? ""))
      now.set(own, { ...a, local: own, value: shaded(hex, has(`${a.local.replace("Color", "")}Tint`), has(`${a.local.replace("Color", "")}Shade`)) });
    for (const x of [...now.keys()]) if (x.startsWith("theme")) now.delete(x);
  }
  return [...now.values()].sort((a, b) => (`${a.ns}:${a.local}` < `${b.ns}:${b.local}` ? -1 : 1));
}

/** An element as markup in the usual prefixes, "" for one in a namespace that has none here. */
export function plainXml(n: Named, i: number, theme: Rethemed, skip: ReadonlySet<string> = SILENT): string {
  const name = n.name[i] ?? "";
  if (name.startsWith("{") || name.startsWith("?") || skip.has(name)) return "";
  const attrs = shownAttrs(n, i, theme)
    .filter((a) => !a.ns.startsWith("{"))
    .map((a) => ` ${a.ns === "" ? "" : `${a.ns}:`}${a.local}="${escapeAttribute(a.value, '"')}"`)
    .join("");
  const kids = children(n, i).map((c) => plainXml(n, c, theme, skip)).join("");
  return kids === "" ? `<${name}${attrs}/>` : `<${name}${attrs}>${kids}</${name}>`;
}

/** One property element's entries under `at`. */
function entry(n: Named, c: number, at: string, theme: Rethemed, out: Map<string, string>): void {
  const name = n.name[c] ?? "";
  const key = `${at}/${localName(name)}`;
  if (SILENT.has(name) || name.startsWith("{") || name.startsWith("?")) return;
  if (SPLIT.has(name)) {
    for (const a of shownAttrs(n, c, theme)) {
      const local = name === "w:ind" ? (PHYSICAL[a.local] ?? a.local) : a.local;
      if (local === "hanging") out.delete(`${key}@firstLine`);
      if (local === "firstLine") out.delete(`${key}@hanging`);
      out.set(`${key}@${local}`, a.value);
    }
  } else if (SIDES.has(name))
    for (const side of children(n, c)) out.set(`${key}.${localName(n.name[side] ?? "")}`, plainXml(n, side, theme));
  else if (name === "w:tabs")
    for (const tab of children(n, c)) {
      const attrs = new Map(shownAttrs(n, tab, theme).map((a) => [a.local, a.value] as const));
      out.set(`${key}.${attrs.get("pos") ?? ""}`, `${attrs.get("val") ?? ""} ${attrs.get("leader") ?? "none"}`);
    }
  else if (name.startsWith("w:") && TOGGLES.has(localName(name))) out.set(key, toggle(localName(name), toggleOn(n, c)));
  else out.set(key, plainXml(n, c, theme));
}

/** The properties the children of `el` state (-1: none), under the key `at`. */
export function propsOf(n: Named, el: number, at: string, theme: Rethemed): Map<string, string> {
  const out = new Map<string, string>();
  for (const c of el < 0 ? [] : children(n, el)) entry(n, c, at, theme, out);
  return out;
}

/** What a style states itself: its paragraph, run and table properties, and those of each part of a table. */
export function styleLook(n: Named, style: number, theme: Rethemed): Look {
  const out = new Map<string, string>();
  const read = (el: number, under: string): void => {
    for (const [local, at] of [["pPr", "p"], ["rPr", "r"], ["tblPr", "t"], ["trPr", "row"], ["tcPr", "c"]] as const)
      for (const [k, v] of propsOf(n, child(n, el, `w:${local}`), `${under}${at}`, theme)) out.set(k, v);
  };
  read(style, "");
  for (const c of children(n, style))
    if (n.name[c] === "w:tblStylePr")
      read(c, `${attributesOf(n.t, c).find((a) => localName(a.name) === "type")?.raw ?? ""}/`);
  return out;
}

/** `over` on `base`, property by property; a hanging first line takes the place of an indented one. */
export function over(base: Look, ...more: readonly Look[]): Look {
  const out = new Map(base);
  for (const m of more)
    for (const [k, v] of m) {
      if (k.endsWith("ind@hanging")) out.delete(k.replace("hanging", "firstLine"));
      if (k.endsWith("ind@firstLine")) out.delete(k.replace("firstLine", "hanging"));
      out.set(k, v);
    }
  return out;
}

const w = (local: string, val: string): string => `<w:${local} w:val="${val}"/>`;
/** What Word shows where neither a style nor the document defaults state a property that is no toggle (17.3, 17.7.5). */
const UNSTATED: Look = new Map([
  ["p/spacing@before", "0"],
  ["p/spacing@after", "0"],
  ["p/spacing@line", "240"],
  ["p/spacing@lineRule", "auto"],
  ["p/spacing@beforeAutospacing", "0"],
  ["p/spacing@afterAutospacing", "0"],
  ["p/ind@left", "0"],
  ["p/ind@right", "0"],
  ["p/ind@firstLine", "0"],
  ["p/ind@hanging", "0"],
  ["p/jc", w("jc", "left")],
  ["p/outlineLvl", w("outlineLvl", "9")],
  ["r/rFonts@ascii", "Times New Roman"],
  ["r/rFonts@hAnsi", "Times New Roman"],
  ["r/rFonts@eastAsia", "Times New Roman"],
  ["r/rFonts@cs", "Times New Roman"],
  ["r/sz", w("sz", "20")],
  ["r/szCs", w("szCs", "20")],
  ["r/color", w("color", "auto")],
  ["r/u", w("u", "none")],
  ["r/spacing@val", "0"],
  ["r/w", w("w", "100")],
  ["r/kern", w("kern", "0")],
  ["r/position", w("position", "0")],
  ["r/vertAlign", w("vertAlign", "baseline")],
  ["r/highlight", w("highlight", "none")],
  ["r/ligatures", '<w14:ligatures w14:val="none"/>'],
]);

/** What a property shows as when nothing states it; null when that is not known. */
export const unstated = (key: string): string | null =>
  UNSTATED.get(key) ?? TOGGLES.get(/^(?:p|r)\/(\w+)$/u.exec(key)?.[1] ?? "") ?? null;

/** The languages of a look: they say how words are checked, not how they look. */
const LANG = /^r\/lang@/u;

/** Whether two looks show the same, where nothing under either states a property. */
export function alike(a: Look, b: Look): boolean {
  const differs = (x: Look, y: Look): boolean =>
    [...x].some(([k, v]) => !LANG.test(k) && v !== (y.get(k) ?? unstated(k)));
  return !differs(a, b) && !differs(b, a);
}

/** Whether two looks state the same: what they leave to the levels under them too. */
export const statedAlike = (a: Look, b: Look): boolean => {
  const own = (x: Look): [string, string][] => [...x].filter(([k]) => !LANG.test(k));
  return own(a).length === own(b).length && own(a).every(([k, v]) => b.get(k) === v);
};
