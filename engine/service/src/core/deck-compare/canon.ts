// An element said in one way however a program spelled it: attributes in the order of their names, no blanks between
// elements, a relationship by what it leads to, and without what no reader of a slide can see. Every part of a deck is
// read under Office's own prefixes (opc/package.ts), so a name says its namespace.
import type { PartName } from "@agentic-office/types";
import { attributesOf, childElements, localName, prefixOf, tagName, textContent } from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

export interface Spelling {
  readonly t: XmlTokens;
  readonly part: PartName;
  /** Where the relationship of this id leads, in words that are the same in both decks. */
  readonly target: (id: string) => string;
  /** What a shape's id is called in both decks, where an attribute names a shape of the slide by it. */
  readonly shape?: (id: number) => string;
  /** Elements left out, with all they hold. */
  readonly without?: ReadonlySet<number>;
}

/** What a program notes for itself in a run or a list: spelling, language, what it drew last. */
const UNSEEN_ATTRS: ReadonlySet<string> = new Set([
  "dirty",
  "err",
  "smtClean",
  "smtId",
  "noProof",
  "lang",
  "altLang",
  "kumimoji",
  "normalizeH",
  "bmk",
  "bwMode",
  "compatLnSpc",
  "forceAA",
  "fromWordArt",
  "rotWithShape",
  "dpi",
  "cstate",
]);

/** Extensions that name or date a thing and draw nothing: ids for its makers, guides, a picture's saved size. */
const UNSEEN_EXT: ReadonlySet<string> = new Set([
  "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}",
  "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}",
  "{D42A27DB-BD31-4B8C-83A1-F6EECF244321}",
  "{28A0092B-C50C-407E-A947-70E740481C1C}",
  "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}",
  "{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}",
  "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}",
  "{E180D4A7-C9FB-4DFB-919C-405C955672EB}",
]);

const isUnseen = (t: XmlTokens, el: number): boolean => {
  const name = localName(tagName(t, el));
  if (name === "ext") {
    const uri = attributesOf(t, el).find((a) => a.name === "uri")?.raw ?? "";
    return UNSEEN_EXT.has(uri.toUpperCase());
  }
  return name === "extLst" && childElements(t, el).every((c) => isUnseen(t, c));
};

/** Elements whose own words are what they say. */
const HOLDS_WORDS: ReadonlySet<string> = new Set(["t", "v", "f", "text", "tableStyleId", "formatCode"]);

/** The element's attributes, in the order of their names, each a relationship said by where it leads. */
function attrsSaid(s: Spelling, el: number): string {
  const out: string[] = [];
  for (const a of attributesOf(s.t, el)) {
    const prefix = prefixOf(a.name);
    if (prefix === "xmlns" || a.name === "xmlns" || UNSEEN_ATTRS.has(a.name)) continue;
    const value = decodeAttribute(a.raw);
    const said = prefix === "r" ? s.target(value) : a.name === "spid" && s.shape !== undefined ? s.shape(Number(value)) : truth(value);
    out.push(`${a.name}=${said}`);
  }
  return out.sort().join("|");
}
const truth = (v: string): string => (v === "true" ? "1" : v === "false" ? "0" : v);

/** The element and all it holds. */
export function canon(s: Spelling, el: number): string {
  const name = tagName(s.t, el);
  const attrs = attrsSaid(s, el);
  const words = HOLDS_WORDS.has(localName(name)) ? textContent(s.t, el) : "";
  const kids = childElements(s.t, el)
    .filter((c) => !isUnseen(s.t, c) && s.without?.has(c) !== true)
    .map((c) => canon(s, c));
  return `<${name}${attrs === "" ? "" : ` ${attrs}`}>${words}${kids.join("")}</>`;
}

/** The element's children that a reader can see something of. */
export const seenKids = (t: XmlTokens, el: number): number[] => childElements(t, el).filter((c) => !isUnseen(t, c));
