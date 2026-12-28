// Edits to one part of the deck that is written, kept as splices of its text until all are made, so that an element
// can be edited and then moved: what is cut takes the edits inside it along.
import type { PartName } from "@agentic-office/types";
import { attributesOf, childElements, elementRange, localName, prefixOf, tagName } from "../xml/access.ts";
import { lastChild, spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { newEl, readEl, writeEl, type El, type ElKid } from "../deck-write/el.ts";
import { holding, keyIn, type Bag } from "../deck-compare/stated.ts";

export class PartEdit {
  readonly part: PartName;
  readonly t: XmlTokens;
  #splices: XmlSplice[] = [];

  constructor(part: PartName, t: XmlTokens) {
    this.part = part;
    this.t = t;
  }

  get splices(): readonly XmlSplice[] {
    return this.#splices;
  }

  /** Kept, but for what is inside something that is replaced or gone already. */
  #push(s: XmlSplice): void {
    const isInside = this.#splices.some((o) => o.from < o.to && o.from <= s.from && s.to <= o.to && !(s.from === s.to && (s.from === o.from || s.from === o.to)));
    if (!isInside) this.#splices.push(s);
  }

  /** The element as the edits inside it leave it. */
  text(el: number): string {
    const { from, to } = elementRange(this.t, el);
    const inside = this.#splices.filter((s) => s.from >= from && s.to <= to && !(s.from === s.to && (s.from === from || s.from === to)));
    return spliceXml(this.t.source.slice(from, to), inside.map((s) => ({ from: s.from - from, to: s.to - from, text: s.text })));
  }

  replace(el: number, text: string): void {
    const { from, to } = elementRange(this.t, el);
    this.#splices = this.#splices.filter((s) => s.from < from || s.to > to || (s.from === s.to && (s.from === from || s.from === to)));
    this.#push({ from, to, text });
  }

  /** The element as it stands now, gone from its place. */
  cut(el: number): string {
    const text = this.text(el);
    this.replace(el, "");
    return text;
  }

  before(el: number, text: string): void {
    const { from } = elementRange(this.t, el);
    this.#push({ from, to: from, text });
  }

  after(el: number, text: string): void {
    const { to } = elementRange(this.t, el);
    this.#push({ from: to, to, text });
  }

  /** As the last child of an element, opened for it where it was closed in one tag. */
  append(el: number, text: string): void {
    const s = lastChild(this.t, el, text);
    // An element opened once holds what comes after it too.
    const opened = s.from === s.to ? -1 : this.#splices.findIndex((o) => o.from === s.from && o.to === s.to);
    if (opened < 0) this.#push(s);
    else {
      const had = this.#splices[opened] as XmlSplice;
      const at = had.text.lastIndexOf("</");
      this.#splices[opened] = { ...had, text: `${had.text.slice(0, at)}${text}${had.text.slice(at)}` };
    }
  }

  /** An attribute of an element's start tag set, or with null taken out. */
  attribute(el: number, name: string, value: string | null): void {
    const { t } = this;
    const had = attributesOf(t, el).find((a) => a.name === name);
    if (had !== undefined) {
      if (value !== null) this.#push({ from: had.valueStart, to: had.valueEnd, text: value });
      else {
        const start = t.source.lastIndexOf(name, had.valueStart);
        this.#push({ from: start - 1, to: had.valueEnd + 1, text: "" });
      }
    } else if (value !== null) {
      const at = t.nameEnd[el] ?? 0;
      this.#push({ from: at, to: at, text: ` ${name}="${value}"` });
    }
  }
}

/** The element with `keys` of its properties as `from`'s element has them: its attributes and children, in their order. */
export function withKeys(own: El, bag: Bag, keys: ReadonlySet<string>, from: { readonly t: XmlTokens; readonly el: number | undefined }, carried: (xml: string) => string): El {
  const { t, el } = from;
  const isKey = (name: string): boolean => {
    const key = keyIn(bag, name);
    return key !== null && keys.has(key);
  };
  const attrs = own.attrs.filter(([n]) => prefixOf(n) !== "" || !isKey(n));
  const kids = own.kids.filter((k) => !isKey(k.local));
  if (el === undefined) return { ...own, attrs, kids };
  const newAttrs = attributesOf(t, el).filter((a) => prefixOf(a.name) === "" && a.name !== "xmlns" && isKey(a.name));
  const newKids = [...keys].flatMap((key) => holding(t, el, bag, key)).map((c): ElKid => {
    const { from: f, to } = elementRange(t, c);
    return { local: localName(tagName(t, c)), ns: "", xml: carried(t.source.slice(f, to)) };
  });
  const order = <T>(list: readonly T[], added: readonly T[], nameOf: (x: T) => string, names: readonly string[]): T[] => {
    const rank = (x: T): number => (names.includes(nameOf(x)) ? names.indexOf(nameOf(x)) : names.length);
    const out = [...list];
    for (const x of added) {
      const at = out.findIndex((o) => rank(o) > rank(x));
      out.splice(at < 0 ? out.length : at, 0, x);
    }
    return out;
  };
  return {
    ...own,
    attrs: order(attrs, newAttrs.map((a): readonly [string, string] => [a.name, a.raw]), (a) => a[0], bag.attrs),
    kids: order(kids, newKids, (k) => k.local, bag.kids),
  };
}

export const elAt = (t: XmlTokens, el: number | undefined, qname: string): El => (el === undefined ? newEl(qname) : readEl(t, el));
export const isBare = (el: El): boolean => el.attrs.length + el.kids.length === 0;
export { writeEl, type El };
export const childNamed = (t: XmlTokens, el: number, name: string): number | undefined => childElements(t, el).find((c) => localName(tagName(t, c)) === name);
