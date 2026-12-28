// The addresses of links that hold typed marks, "mailto:[Mail]": each link of a part gets the address that its own place
// asks for. A row that a list repeats copies its link, and the copies name one relationship: each gets one of its own.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, relationshipsPartOf, type PartEdit } from "../opc/index.ts";
import { attr, placesOf, type Named } from "../wml/index.ts";
import { attribute, attributesOf, childElements, decodeAttribute, elementRange, escapeAttribute, localName, spliceXml, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import { marksIn, type Mark } from "./marks.ts";

interface Marked {
  readonly el: number;
  readonly address: string;
  readonly marks: readonly Mark[];
}

const decoded = (address: string): string => {
  try {
    return decodeURI(address);
  } catch {
    return address;
  }
};

/** An address with what `shows` has for its marks; null where it has nothing for any. */
function addressed({ address, marks }: Marked, shows: (name: string) => string | undefined): string | null {
  const cuts = marks.flatMap((m): XmlSplice[] => ((text) => (text === undefined ? [] : [{ from: m.from, to: m.to, text }]))(shows(m.name)));
  return cuts.length === 0 ? null : spliceXml(address, cuts);
}

export class Links {
  readonly #n: Named;
  readonly #part: PartName;
  readonly #rels: XmlTokens | null;
  readonly #marked = new Map<string, Marked>();
  readonly #links: readonly { readonly el: number; readonly id: string }[];
  /** The relationship of each address that was written, by the one that its link had. */
  readonly #ids = new Map<string, string>();
  readonly #taken: Set<string>;
  readonly #made: { readonly of: Marked; readonly id: string; readonly address: string }[] = [];

  constructor(doc: OpenDocument, part: PartName, n: Named) {
    this.#n = n;
    this.#part = relationshipsPartOf(part);
    const read = partXml(doc, this.#part);
    const t = read?.ok === true ? read.xml.tokens : null;
    this.#rels = t;
    this.#taken = new Set();
    for (const el of t === null ? [] : childElements(t, t.root)) {
      if (t === null) continue;
      const id = attribute(t, el, "Id") ?? "";
      this.#taken.add(id);
      const target = attributesOf(t, el).find((x) => x.name === "Target");
      if (target === undefined || attribute(t, el, "TargetMode") !== "External") continue;
      const address = decoded(decodeAttribute(target.raw));
      const marks = marksIn(address);
      if (marks.length > 0) this.#marked.set(id, { el, address, marks });
    }
    this.#links = this.#marked.size === 0 ? [] : placesOf(n, "w:hyperlink").flatMap((el) => ((id) => (this.#marked.has(id) ? [{ el, id }] : []))(attr(n, el, "r", "id") ?? ""));
  }

  /** The splices that give the links that `isHere` their addresses; `shows`: what a mark's name comes to at a link, undefined where it stays open. */
  write(isHere: (el: number) => boolean, shows: (name: string, el: number) => string | undefined): XmlSplice[] {
    return this.#links.flatMap(({ el, id }) => {
      const of = this.#marked.get(id);
      const own = attributesOf(this.#n.t, el).find((x) => localName(x.name) === "id");
      if (of === undefined || own === undefined || !isHere(el)) return [];
      const address = addressed(of, (name) => shows(name, el));
      if (address === null) return [];
      const key = `${id} ${address}`;
      const now = this.#ids.get(key) ?? this.#new();
      if (!this.#ids.has(key)) this.#made.push({ of, id: now, address });
      this.#ids.set(key, now);
      return [{ from: own.valueStart, to: own.valueEnd, text: now }];
    });
  }

  #new(): string {
    let k = this.#taken.size + 1;
    while (this.#taken.has(`rId${k}`)) k += 1;
    this.#taken.add(`rId${k}`);
    return `rId${k}`;
  }

  /**
   * The relationships with those addresses, without the ones that the part, which now has this text, names no more.
   * `shows`: what a name comes to in the address of a picture or a shape, which has no words of its own.
   */
  edit(text: string, shows: (name: string) => string | undefined): PartEdit[] {
    const t = this.#rels;
    if (t === null) return [];
    const left = new Set([...text.matchAll(/[\w.-]+:id="([^"]*)"/gu)].map((m) => m[1]));
    const splices = [...this.#marked].flatMap(([id, of]): XmlSplice[] => {
      const { el } = of;
      const { from, to } = elementRange(t, el);
      const alone = this.#links.some((l) => l.id === id) ? null : addressed(of, shows);
      if (alone !== null) this.#made.push({ of, id, address: alone });
      const own = t.source.slice(from, to);
      const copies = this.#made.filter((m) => m.of.el === el).map((m) => {
        const cuts = attributesOf(t, el).flatMap((a): XmlSplice[] => (a.name === "Id" ? [{ from: a.valueStart - from, to: a.valueEnd - from, text: m.id }] : a.name === "Target" ? [{ from: a.valueStart - from, to: a.valueEnd - from, text: escapeAttribute(encodeURI(m.address)) }] : []));
        return spliceXml(own, cuts);
      });
      return copies.length === 0 ? [] : [{ from, to, text: `${left.has(id) && alone === null ? own : ""}${copies.join("")}` }];
    });
    return splices.length === 0 ? [] : [{ part: this.#part, text: spliceXml(t.source, splices) }];
  }
}
