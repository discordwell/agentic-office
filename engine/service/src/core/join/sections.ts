// The sections of a file joined to others: its first starts on a new page, counts its pages from 1 unless it says
// otherwise, and shows the headers and footers its file shows, none where that has none, not those of the file before.
import { markupAt } from "../constructs/xml.ts";
import { evenAndOddPages, sectionProps, type Named } from "../wml/index.ts";
import { attr, child, children, intAttr, toggleOn } from "../wml/names.ts";
import { attributesOf, localName, TOKEN, type XmlSplice } from "../xml/index.ts";
import type { GoesOn } from "./goes-on.ts";
import type { GivenHeads } from "./joining.ts";
import { first, opened, placed, type Item } from "./source.ts";

/** CT_SectPr's elements in schema order (17.6.17). */
export const SECT_ORDER: readonly string[] = [
  "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders",
  "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter",
  "docGrid", "printerSettings", "sectPrChange",
].map((x) => `w:${x}`);

const KINDS = ["default", "first", "even"] as const;
export type HeaderKind = (typeof KINDS)[number];
type Which = "header" | "footer";
/** A header or footer of a kind: "header even". */
type Key = `${Which} ${HeaderKind}`;
const KEYS: readonly Key[] = (["header", "footer"] as const).flatMap((w) => KINDS.map((k): Key => `${w} ${k}`));

/** What one file's sections need of the joined file and leave to the next. */
export interface SectionAsk {
  readonly n: Named;
  readonly settings: Named | null;
  /** The first of the joined file's files: its first section stays as it is. */
  readonly leads: boolean;
  /** Some file shows other headers on even pages, so the joined file does (w:evenAndOddHeaders is the whole file's). */
  readonly evens: boolean;
  /** What the file goes on with of the one before it: nothing of its own takes that one's place. */
  readonly on: GoesOn;
  readonly given: GivenHeads;
  /** The headers and footers the sections before leave to one that names none. */
  readonly before: ReadonlySet<string>;
  /** A new empty header or footer; its relationship's id. `low`: a line that takes no room. */
  readonly blank: (which: Which, low: boolean) => string;
  /** What else each section says in the joined file, by its token. */
  readonly items: (sect: number) => readonly Item[];
  /** The id a reference of the file has in the joined one. */
  readonly rel: (id: string) => string;
}

const keyAt = (n: Named, c: number): Key | null => {
  const which = /^w:(header|footer)Reference$/u.exec(n.name[c] ?? "")?.[1];
  return which === undefined ? null : (`${which} ${attr(n, c, "w", "type") ?? "default"}` as Key);
};

/** What a line of a blank header takes, in twentieths of a point, with room to spare. */
const LINE = 400;
const margin = (n: Named, sect: number, which: Which): number =>
  Math.abs(intAttr(n, child(n, sect, "w:pgMar"), "w", which === "header" ? "top" : "bottom") ?? 1440);

/** The references a section lacks and would take from another file, or that its even pages now need. */
function referencesFor(ask: SectionAsk, sect: number, opens: boolean): { xml: string; named: Key[] } {
  const { n } = ask;
  const own = new Map(children(n, sect).flatMap((c) => (keyAt(n, c) === null ? [] : [[keyAt(n, c) as Key, c] as const])));
  const m = markupAt(n, sect);
  const reference = (key: Key, id: string): string => {
    const [which, kind] = key.split(" ") as [Which, HeaderKind];
    return m.tag(`${which}Reference`, [["w:type", kind], ["r:id", id]], true);
  };
  const xml: string[] = opens ? [ask.given.xml] : [];
  const named: Key[] = [...own.keys()];
  // Its first page shows none of its own: Word leaves it blank there, LibreOffice shows the one of the section before.
  const title = child(n, sect, "w:titlePg");
  const firstApart = title >= 0 && toggleOn(n, title);
  const both = ask.evens && !evenAndOddPages(ask.settings);
  for (const key of KEYS) {
    const [which, kind] = key.split(" ") as [Which, HeaderKind];
    const shown = own.get(`${which} default`);
    if (own.has(key)) continue;
    // A file that shows one header on every page shows it on its even pages in the joined file too.
    if (kind === "even" && both && shown !== undefined) xml.push(reference(key, ask.rel(attr(n, shown, "r", "id") ?? "")));
    else if (opens && !ask.leads && !ask.on.heads && (ask.before.has(key) || (kind === "first" && firstApart && ask.before.has(`${which} default`)))) xml.push(reference(key, ask.blank(which, margin(n, sect, which) < LINE)));
    else continue;
    named.push(key);
  }
  return { xml: xml.join(""), named };
}

/** The first section's own start on a new page, and its count of pages. */
function starts(n: Named, sect: number, on: GoesOn): { splices: XmlSplice[]; items: Item[] } {
  const m = markupAt(n, sect);
  const splices: XmlSplice[] = [];
  const type = child(n, sect, "w:type");
  const a = type < 0 ? undefined : attributesOf(n.t, type).find((x) => localName(x.name) === "val");
  if (!on.page && a !== undefined && ["continuous", "nextColumn"].includes(a.raw)) splices.push({ from: a.valueStart, to: a.valueEnd, text: "nextPage" });
  if (on.numbers) return { splices, items: [] };
  const numbers = child(n, sect, "w:pgNumType");
  if (numbers < 0) return { splices, items: [{ name: "w:pgNumType", xml: m.tag("pgNumType", [["w:start", "1"]], true) }] };
  if (attr(n, numbers, "w", "start") !== undefined) return { splices, items: [] };
  const at = n.t.nameEnd[numbers] ?? 0;
  const start = m.tag("x", [["w:start", "1"]], true).replace(/^<\S+/u, "").replace(/\/>$/u, "");
  return { splices: [...splices, { from: at, to: at, text: start }], items: [] };
}


/**
 * A blank header or footer in a file that had none would push the text down where the margin leaves it no room: it
 * stands nearer the paper's edge there. `blanks`: which of the two are blank in the section.
 */
function room(n: Named, sect: number, blanks: readonly Which[]): XmlSplice[] {
  const mar = child(n, sect, "w:pgMar");
  return (mar < 0 ? [] : blanks).flatMap((which) => {
    const a = attributesOf(n.t, mar).find((x) => localName(x.name) === which);
    const most = Math.max(0, margin(n, sect, which) - LINE);
    return a === undefined || Number(a.raw) <= most ? [] : [{ from: a.valueStart, to: a.valueEnd, text: String(most) }];
  });
}

/** The splices of a file's section properties, and the headers and footers they leave to a section after them. */
export function sectionSplices(ask: SectionAsk): { readonly splices: XmlSplice[]; readonly leaves: Set<string> } {
  const { n } = ask;
  const leaves = new Set(ask.before);
  const shown = new Set<string>();
  const splices = sectionProps(n).flatMap((sect, k) => {
    const { xml, named } = referencesFor({ ...ask, before: leaves }, sect, k === 0);
    for (const key of named) leaves.add(key);
    for (const c of children(n, sect)) shown.add(keyAt(n, c)?.split(" ")[0] ?? "");
    const blanks = (["header", "footer"] as const).filter((w) => !ask.leads && !ask.on.heads && !shown.has(w) && [...leaves].some((key) => key.startsWith(w)));
    const start = k === 0 && !ask.leads ? starts(n, sect, ask.on) : { splices: [], items: [] };
    const own = { items: start.items, splices: [...start.splices, ...room(n, sect, blanks)] };
    const apart = k === 0 && ask.given.firstApart ? [{ name: "w:titlePg", xml: markupAt(n, sect).tag("titlePg", [], true) }] : [];
    const items = [...own.items, ...apart, ...ask.items(sect)].sort((a, b) => SECT_ORDER.indexOf(a.name) - SECT_ORDER.indexOf(b.name));
    if (n.t.kind[sect] === TOKEN.empty) {
      const inner = xml + items.map((x) => x.xml).join("");
      return inner === "" ? [] : [opened(n, sect, inner)];
    }
    return [...(xml === "" ? [] : [first(n, sect, xml)]), ...own.splices, ...placed(n, sect, children(n, sect), items, SECT_ORDER)];
  });
  return { splices, leaves };
}

/**
 * The field code that counts a file's own pages: its section's, or the number on its last page where its sections
 * count on from 1; null where one of them starts the numbers again. `end`: a bookmark on its last page.
 */
export function pagesCode(n: Named, end: () => string): string | null {
  const from = sectionProps(n).map((s) => intAttr(n, child(n, s, "w:pgNumType"), "w", "start"));
  if (from.length <= 1) return "SECTIONPAGES";
  const goesOn = from.every((x, k) => x === null || (k === 0 && x === 1));
  return goesOn ? `PAGEREF ${end()}` : null;
}

/** A Letter page with Word's own margins, for a file that says nothing of its page (17.6.13, 17.6.11). */
export function plainSection(n: Named, body: number): string {
  const m = markupAt(n, body);
  const el = m.w.el("sectPr");
  const size = m.tag("pgSz", [["w:w", "12240"], ["w:h", "15840"]], true);
  const sides = (["top", "right", "bottom", "left"] as const).map((x) => [`w:${x}`, "1440"] as const);
  const margins = m.tag("pgMar", [...sides, ["w:header", "720"], ["w:footer", "720"], ["w:gutter", "0"]], true);
  return `<${el}>${size}${margins}</${el}>`;
}

/** A paragraph that ends a section after a table, as low as a paragraph can be so that it takes no page of its own. */
export function sectionOnly(n: Named, body: number, sect: string): string {
  const m = markupAt(n, body);
  const [p, pPr, rPr] = [m.w.el("p"), m.w.el("pPr"), m.w.el("rPr")];
  const low = m.tag("spacing", [["w:before", "0"], ["w:after", "0"], ["w:line", "20"], ["w:lineRule", "exact"]], true);
  return `<${p}><${pPr}>${low}<${rPr}>${m.tag("sz", [["w:val", "2"]], true)}</${rPr}>${sect}</${pPr}></${p}>`;
}
