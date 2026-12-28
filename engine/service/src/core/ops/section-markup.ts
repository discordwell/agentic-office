// A section's properties with a new page setup, as markup in schema order (CT_SectPr, ECMA-376 17.6.17). Turning the
// pages swaps the page's width and height and turns the margins with the paper, as Word's orientation change does: a
// portrait page's left margin is the landscape page's top, so a binding edge stays where it was. A restart of its page
// numbers is w:pgNumType's start (17.6.12), the element's other attributes, such as its number format, kept.
import type { PageSetup, SectionStart } from "@agentic-office/types";
import type { W } from "../revisions/write/xml.ts";
import {
  attr,
  children,
  setupOf,
  type Margins,
  type Named,
  type SectionSetup,
} from "../wml/index.ts";
import { elementRange, escapeAttribute } from "../xml/index.ts";

const ORDER = [
  "w:headerReference",
  "w:footerReference",
  "w:footnotePr",
  "w:endnotePr",
  "w:type",
  "w:pgSz",
  "w:pgMar",
  "w:paperSrc",
  "w:pgBorders",
  "w:lnNumType",
  "w:pgNumType",
  "w:cols",
  "w:formProt",
  "w:vAlign",
  "w:noEndnote",
  "w:titlePg",
  "w:textDirection",
  "w:bidi",
  "w:rtlGutter",
  "w:docGrid",
  "w:printerSettings",
];
/** What a section's properties hold besides its page setup: its references and a pending change of them. */
const NOT_SETUP: ReadonlySet<string> = new Set([
  "w:headerReference",
  "w:footerReference",
  "w:sectPrChange",
]);

/** The page as a setup leaves it, in twips. */
export interface Page {
  readonly width: number;
  readonly height: number;
  readonly margins: Margins;
  readonly columns: number;
  /** The number its first page shows, or null where its page numbers go on (w:pgNumType w:start). */
  readonly numbersFrom: number | null;
}

const twips = (pt: number): number => Math.round(pt * 20);
const landscape = (p: { readonly width: number; readonly height: number }): boolean =>
  p.width > p.height;

/** The margins of a page turned to `wide` (landscape) or back, as the paper turns under them. */
function turned(m: Margins, wide: boolean): Margins {
  return wide
    ? { top: m.left, right: m.top, bottom: m.right, left: m.bottom }
    : { top: m.right, right: m.bottom, bottom: m.left, left: m.top };
}

/** A section's page once `s` is applied: the turn first, then the paper, then the margins written. */
export function pageOf(was: SectionSetup, s: PageSetup): Page {
  let { width, height, margins } = was;
  const wide = s.orientation === undefined ? landscape(was) : s.orientation === "landscape";
  if (wide !== landscape(was)) [width, height, margins] = [height, width, turned(margins, wide)];
  if (s.paper !== undefined) {
    const [a, b] = s.paper.map(twips) as [number, number];
    [width, height] = wide ? [Math.max(a, b), Math.min(a, b)] : [Math.min(a, b), Math.max(a, b)];
  }
  const m = s.margins ?? {};
  margins = {
    top: m.top === undefined ? margins.top : twips(m.top),
    right: m.right === undefined ? margins.right : twips(m.right),
    bottom: m.bottom === undefined ? margins.bottom : twips(m.bottom),
    left: m.left === undefined ? margins.left : twips(m.left),
  };
  const numbersFrom = s.pageNumbersFrom === undefined ? was.numbersFrom : s.pageNumbersFrom;
  return { width, height, margins, columns: s.columns ?? was.columns, numbersFrom };
}

/**
 * Why a page leaves no room for text, or null: Word wants a text area of an inch each way, here half an inch, and half an
 * inch of each column. `columns`: how many the section has so far, which may stay.
 */
export function roomProblem(p: Page, columns: number): string | null {
  if (p.width - p.margins.left - p.margins.right < 720)
    return "its left and right margins leave less than half an inch of text across the page";
  if (p.height - p.margins.top - p.margins.bottom < 720)
    return "its top and bottom margins leave less than half an inch of text down the page";
  if (p.columns !== columns && (across(p) - (p.columns - 1) * 720) / p.columns < 720)
    return `${p.columns} columns have less than half an inch of text each, with half an inch between them`;
  return null;
}

const RESTART = /\s[\w:]*start="[^"]*"/u;

/**
 * The page numbering among a section's property children restarted at `from`, or going on (null): its w:pgNumType's
 * start attribute set or taken out, its other attributes kept, and the element gone where it holds nothing else.
 */
function restarted(items: Map<string, string>, from: number | null, w: W): void {
  const numbers = items.get("w:pgNumType")?.replace(RESTART, "");
  if (from !== null) {
    const bare = numbers ?? `<${w.el("pgNumType")}/>`;
    items.set("w:pgNumType", bare.replace(/\s*(\/?)>/u, ` ${w.el("start")}="${from}"$1>`));
  } else if (numbers === undefined || /^<[\w:]+\s*\/>$/u.test(numbers))
    items.delete("w:pgNumType");
  else items.set("w:pgNumType", numbers);
}

/**
 * A section's earlier properties `recorded`, the children a pending change of it holds, with the page numbering of
 * `next`, the properties as written: its w:pgNumType in place of theirs, where the schema has it.
 */
export function withNumbering(recorded: string, next: string, w: W): string {
  const name = w.el("pgNumType");
  const numbers = new RegExp(`<${name}(?:\\s[^>]*)?(?:/>|>\\s*</${name}>)`, "u");
  const rest = recorded.replace(numbers, "");
  const later = ORDER.slice(ORDER.indexOf("w:pgNumType") + 1).map((x) => w.el(x.slice(2)));
  const at = new RegExp(`<(?:${later.join("|")})[\\s/>]`, "u").exec(rest)?.index ?? rest.length;
  return `${rest.slice(0, at)}${numbers.exec(next)?.[0] ?? ""}${rest.slice(at)}`;
}

/** A later part's properties: no different first page, and page numbering that goes on (setupChildren). */
function laterPart(items: Map<string, string>, w: W): void {
  items.delete("w:titlePg");
  restarted(items, null, w);
}

/** Whether section properties hold what a later part drops: a different first page or a restart of numbering. */
export function startsOwnPages(n: Named, sect: number): boolean {
  const own = children(n, sect).map((c) => n.name[c]);
  const numbers = children(n, sect).find((c) => n.name[c] === "w:pgNumType");
  return (
    own.includes("w:titlePg") ||
    (numbers !== undefined && attr(n, numbers, "w", "start") !== undefined)
  );
}

/** The width of a page's text, its margins off, in twips. */
const across = (p: Pick<Page, "width" | "margins">): number =>
  p.width - p.margins.left - p.margins.right;

/**
 * A section's w:cols as it is, where the count of its columns stays: the line between them, their space, and widths of
 * their own (w:col, 17.6.3), each with its space keeping its share of a text `by` times as wide.
 */
function colsFor(n: Named, cols: number, by: number): string {
  const { from, to } = elementRange(n.t, cols);
  const own = children(n, cols).filter((c) => n.name[c] === "w:col");
  if (by === 1 || !(by > 0)) return n.t.source.slice(from, to);
  let out = "";
  let at = from;
  for (const c of own) {
    const r = elementRange(n.t, c);
    const col = n.t.source
      .slice(r.from, r.to)
      .replace(
        /(\s[\w:]*?(?:w|space)=["'])(\d+)(["'])/gu,
        (_, name: string, width: string, end: string) =>
          `${name}${Math.round(Number(width) * by)}${end}`,
      );
    out += `${n.t.source.slice(at, r.from)}${col}`;
    at = r.to;
  }
  return `${out}${n.t.source.slice(at, to)}`;
}

const START_VALUES: Readonly<Record<SectionStart | "nextColumn", string>> = {
  nextPage: "nextPage",
  continuous: "continuous",
  evenPage: "evenPage",
  oddPage: "oddPage",
  nextColumn: "nextColumn",
};

/**
 * The section's property children but its references and pending change, with `page` and `start` written in: a
 * paper code stays only while the paper's size does, and the margins' header, footer and gutter distances and the
 * columns' line, space and widths (colsFor) stay. An
 * upright page says so (w:orient, 17.6.13) where it was turned from landscape or its size named an orientation: Word
 * reads a turned page's orientation from the attribute, and without it shows the page as landscape still. A
 * `later` part of a section a break splits has no different first page and starts no new page numbering: those stay
 * with the part where the section began, so a cover's blank footer and a restart are not repeated mid-document.
 * `firstPage`, where not null, sets Different First Page (w:titlePg) on or off.
 */
export function setupChildren(
  n: Named,
  sect: number,
  page: Page,
  start: SectionSetup["start"],
  w: W,
  later = false,
  firstPage: boolean | null = null,
): string {
  const was = setupOf(n, sect);
  const items = new Map<string, string>();
  for (const c of children(n, sect)) {
    const name = n.name[c] ?? "";
    if (NOT_SETUP.has(name) || items.has(name)) continue;
    const r = elementRange(n.t, c);
    items.set(name, n.t.source.slice(r.from, r.to));
  }
  if (firstPage === true) items.set("w:titlePg", `<${w.el("titlePg")}/>`);
  if (firstPage === false) items.delete("w:titlePg");
  const a = (local: string, value: string | number): string =>
    ` ${w.el(local)}="${escapeAttribute(String(value), '"')}"`;
  const of = (name: string, local: string): string | undefined => {
    const el = children(n, sect).find((c) => n.name[c] === name);
    return el === undefined ? undefined : attr(n, el, "w", local);
  };
  const sameSize =
    Math.min(page.width, page.height) === Math.min(was.width, was.height) &&
    Math.max(page.width, page.height) === Math.max(was.width, was.height);
  const code = of("w:pgSz", "code");
  const upright = landscape(was) || of("w:pgSz", "orient") !== undefined ? a("orient", "portrait") : "";
  items.set(
    "w:pgSz",
    `<${w.el("pgSz")}${a("w", page.width)}${a("h", page.height)}${landscape(page) ? a("orient", "landscape") : upright}${sameSize && code !== undefined ? a("code", code) : ""}/>`,
  );
  const m = page.margins;
  const keep = (local: string, fallback: number): string =>
    a(local, of("w:pgMar", local) ?? fallback);
  // A top or bottom margin below zero is one the text keeps to however high the header is: it stays so.
  const side = (local: keyof Margins): string => (m[local] === was.margins[local] ? keep(local, m[local]) : a(local, m[local]));
  items.set(
    "w:pgMar",
    `<${w.el("pgMar")}${side("top")}${side("right")}${side("bottom")}${side("left")}${keep("header", 720)}${keep("footer", 720)}${keep("gutter", 0)}/>`,
  );
  const cols = children(n, sect).find((c) => n.name[c] === "w:cols");
  if (page.columns !== was.columns) {
    const between = page.columns > 1 ? of("w:cols", "sep") : undefined;
    const [num, sep] = [
      page.columns > 1 ? a("num", page.columns) : "",
      between === undefined ? "" : a("sep", between),
    ];
    const space = of("w:cols", "space") ?? "720";
    items.set("w:cols", `<${w.el("cols")}${num}${sep}${a("space", space)}/>`);
  } else if (cols !== undefined) items.set("w:cols", colsFor(n, cols, across(page) / across(was)));
  if (page.numbersFrom !== was.numbersFrom) restarted(items, page.numbersFrom, w);
  // How the section starts stays as the file writes it, a next page's own w:type too, unless a new break changes it.
  if (start !== was.start && start === "nextPage") items.delete("w:type");
  else if (start !== was.start) items.set("w:type", `<${w.el("type")}${a("val", START_VALUES[start])}/>`);
  if (later) laterPart(items, w);
  const rank = (name: string): number => {
    const at = ORDER.indexOf(name);
    return at < 0 ? ORDER.length : at;
  };
  return [...items]
    .map(([name, xml], k) => ({ name, xml, k }))
    .sort((x, y) => rank(x.name) - rank(y.name) || x.k - y.k)
    .map((x) => x.xml)
    .join("");
}
