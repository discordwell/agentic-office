// A sheet's page settings written in its worksheet part: the attributes of <printOptions>, <pageMargins> and
// <pageSetup> and the texts of <headerFooter> (ECMA-376 Part 1, 18.3.1.46, 18.3.1.62, 18.3.1.63, 18.3.1.70). Only what
// differs from what the sheet has is written; every other attribute and character stays, and an element is made only to
// hold a setting that changes.
import { xstring } from "../calc/cells.ts";
import { childNamed, removal, textOf } from "../refs/sheet-xml.ts";
import { NORMAL_EDGE, NORMAL_MARGINS } from "../sml/page-settings.ts";
import { fitsPages, type PrintFacts } from "../sml/index.ts";
import {
  attributesOf,
  elementRange,
  escapeAttribute,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

/** CT_Worksheet's children from <printOptions> on: a new one goes before the first the part has after its name. */
const ORDER = [
  "printOptions",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
];
/** Those children: a sheet's links go before the first of them. */
export const PRINTING_ON: readonly string[] = ORDER;
const TEXTS = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"];

/** An attribute and its value; null: the part is to have none; undefined: whatever the part has is out of effect. */
type Attr = readonly [name: string, value: string | null | undefined];

const flag = (on: boolean): string | null => (on ? "1" : null);
const text = (n: number | null): string | null => (n === null ? null : String(n));

function setupAttrs(p: PrintFacts): Attr[] {
  const g = p.page;
  const fit = fitsPages(p);
  return [
    ["paperSize", text(g.paper)],
    ["orientation", p.landscape ? "landscape" : "portrait"],
    ["scale", fit ? undefined : text(g.scale)],
    ["fitToWidth", fit ? String(p.fitWidth ? 1 : (g.wide ?? 0)) : undefined],
    ["fitToHeight", fit ? String(g.tall ?? 0) : undefined],
    ["pageOrder", g.acrossFirst === true ? "overThenDown" : null],
    ["blackAndWhite", flag(g.blackWhite === true)],
    ["draft", flag(g.draft === true)],
    ["cellComments", g.notes],
    ["errors", g.errors],
    ["firstPageNumber", text(g.numberFrom)],
    ["useFirstPageNumber", flag(g.numberFrom !== null)],
  ];
}

const marginAttrs = (p: PrintFacts): Attr[] =>
  Object.entries({ ...(p.page.margins ?? NORMAL_MARGINS), ...(p.page.edge ?? NORMAL_EDGE) }).map(
    ([side, inches]) => [side, String(inches)],
  );

const optionAttrs = ({ page: g }: PrintFacts): Attr[] => [
  ["headings", flag(g.headings === true)],
  ["gridLines", flag(g.gridlines === true)],
  ["horizontalCentered", flag(g.centred === "across" || g.centred === "both")],
  ["verticalCentered", flag(g.centred === "down" || g.centred === "both")],
];

const ELEMENTS = [
  ["printOptions", optionAttrs],
  ["pageMargins", marginAttrs],
  ["pageSetup", setupAttrs],
] as const;

/** An attribute set on an element's start tag: its value replaced, or the attribute added after the name. */
export function setAttr(t: XmlTokens, el: number, name: string, value: string): XmlSplice {
  const a = attributesOf(t, el).find((x) => x.name === name);
  const v = escapeAttribute(value, '"');
  if (a !== undefined) return { from: a.valueStart, to: a.valueEnd, text: v };
  const at = t.nameEnd[el] ?? 0;
  return { from: at, to: at, text: ` ${name}="${v}"` };
}

/** The attribute taken off the element's start tag, with the space before it. */
function dropAttr(t: XmlTokens, el: number, name: string): XmlSplice[] {
  const a = attributesOf(t, el).find((x) => x.name === name);
  if (a === undefined) return [];
  const before = t.source.slice(t.nameEnd[el] ?? 0, a.valueStart);
  const from = a.valueStart - (/\s+[^\s=]+\s*=\s*["']$/u.exec(before)?.[0].length ?? 0);
  return [{ from, to: a.valueEnd + 1, text: "" }];
}

/** Where a new child goes: before the first of `after` the parent holds, else before its end tag. */
export function slot(t: XmlTokens, parent: number, after: readonly string[]): number {
  const next = after.map((n) => childNamed(t, parent, n)).find((el) => el !== undefined);
  return next === undefined ? (t.start[t.pair[parent] ?? parent] ?? 0) : elementRange(t, next).from;
}
const later = (order: readonly string[], name: string): readonly string[] =>
  order.slice(order.indexOf(name) + 1);

const written = (attrs: readonly Attr[]): string =>
  attrs.flatMap(([n, v]) => (v == null ? [] : [` ${n}="${escapeAttribute(v, '"')}"`])).join("");

function attrSplices(t: XmlTokens, el: number, was: readonly Attr[], now: readonly Attr[]): XmlSplice[] {
  return now.flatMap(([name, value], i) => {
    if (value === undefined || value === was[i]?.[1]) return [];
    return value === null ? dropAttr(t, el, name) : [setAttr(t, el, name, value)];
  });
}

/** An element whose attributes hold settings, with those that change written. */
function elementSplices(
  t: XmlTokens,
  p: string,
  name: string,
  was: readonly Attr[],
  now: readonly Attr[],
): XmlSplice[] {
  if (now.every(([, v], i) => v === undefined || v === was[i]?.[1])) return [];
  const el = childNamed(t, t.root, name);
  if (el !== undefined) return attrSplices(t, el, was, now);
  const at = slot(t, t.root, later(ORDER, name));
  return [{ from: at, to: at, text: `<${p}${name}${written(now)}/>` }];
}

const textsOf = ({ page: g }: PrintFacts): (string | null)[] => [
  g.header,
  g.footer,
  g.evenHeader,
  g.evenFooter,
  g.firstHeader,
  g.firstFooter,
];
const textFlags = ({ page: g }: PrintFacts): Attr[] => [
  ["differentOddEven", flag(g.evenHeader !== null || g.evenFooter !== null)],
  ["differentFirst", flag(g.firstHeader !== null || g.firstFooter !== null)],
];

function headerSplices(t: XmlTokens, p: string, was: PrintFacts, now: PrintFacts): XmlSplice[] {
  const [before, after] = [textsOf(was), textsOf(now)];
  if (after.every((x, i) => x === before[i])) return [];
  const child = (name: string, x: string): string =>
    `<${p}${name}${x.trim() === x ? "" : ' xml:space="preserve"'}>${xstring(x)}</${p}${name}>`;
  const el = childNamed(t, t.root, "headerFooter");
  if (el === undefined || t.kind[el] === TOKEN.empty) {
    const at = el === undefined ? slot(t, t.root, later(ORDER, "headerFooter")) : 0;
    const range = el === undefined ? { from: at, to: at } : elementRange(t, el);
    const kept = el === undefined ? [] : attributesOf(t, el).filter((a) => !/^different/u.test(a.name));
    const attrs = `${kept.map((a) => ` ${a.name}="${a.raw}"`).join("")}${written(textFlags(now))}`;
    const texts = TEXTS.flatMap((n, i) => (after[i] ? [child(n, after[i])] : [])).join("");
    return [{ ...range, text: `<${p}headerFooter${attrs}>${texts}</${p}headerFooter>` }];
  }
  const texts = TEXTS.flatMap((name, i): XmlSplice[] => {
    const x = after[i] ?? "";
    if (after[i] === before[i]) return [];
    const old = childNamed(t, el, name);
    if (old !== undefined && x === "") return [removal(t, old)];
    const held = old === undefined ? null : textOf(t, old);
    if (held !== null) return [{ from: held.from, to: held.to, text: xstring(x) }];
    if (x === "") return [];
    const at = slot(t, el, later(TEXTS, name));
    return [old === undefined ? { from: at, to: at, text: child(name, x) } : { ...elementRange(t, old), text: child(name, x) }];
  });
  return [...attrSplices(t, el, textFlags(was), textFlags(now)), ...texts];
}

/** The splices that take a sheet's part from the settings it has to `now`. */
export function pageSplices(t: XmlTokens, p: string, was: PrintFacts, now: PrintFacts): XmlSplice[] {
  return [
    ...ELEMENTS.flatMap(([name, attrs]) => elementSplices(t, p, name, attrs(was), attrs(now))),
    ...headerSplices(t, p, was, now),
  ];
}
