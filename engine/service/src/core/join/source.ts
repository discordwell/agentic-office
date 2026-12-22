// A part of a file on its way into another: its markup as it stands, and the splices made on it so far, so that any
// stretch of it can be written out with them.
import type { Named } from "../wml/index.ts";
import { elementRange, spliceXml, tagName, TOKEN, type XmlSplice } from "../xml/index.ts";

/** Property elements to add, by name, as markup. */
export interface Item {
  readonly name: string;
  readonly xml: string;
}

/** Where a new child of `parent` named `name` goes in `order`: the first child that comes after it, or -1. */
function nextAfter(n: Named, kids: readonly number[], name: string, order: readonly string[]): number {
  const rank = order.indexOf(name);
  return kids.find((c) => order.indexOf(n.name[c] ?? "") > rank) ?? -1;
}

/** The splices that put `items` among the children of `parent`, each where the schema's `order` has it. */
export function placed(
  n: Named,
  parent: number,
  kids: readonly number[],
  items: readonly Item[],
  order: readonly string[],
): XmlSplice[] {
  const sorted = [...items].sort((a, b) => order.indexOf(a.name) - order.indexOf(b.name));
  if (sorted.length === 0) return [];
  if (n.t.kind[parent] === TOKEN.empty) return [opened(n, parent, sorted.map((x) => x.xml).join(""))];
  const end = n.t.start[n.t.pair[parent] ?? parent] ?? 0;
  return sorted.map(({ name, xml }) => {
    const next = nextAfter(n, kids, name, order);
    const at = next < 0 ? end : (n.t.start[next] ?? 0);
    return { from: at, to: at, text: xml };
  });
}

/** An empty tag's splice that gives it `inner`. */
export function opened(n: Named, el: number, inner: string): XmlSplice {
  const to = n.t.start[el + 1] ?? n.t.source.length;
  return { from: to - 2, to, text: `>${inner}</${tagName(n.t, el)}>` };
}

/** The splice that puts `xml` first inside an element. */
export function first(n: Named, el: number, xml: string): XmlSplice {
  if (n.t.kind[el] === TOKEN.empty) return opened(n, el, xml);
  const at = n.t.start[el + 1] ?? 0;
  return { from: at, to: at, text: xml };
}

export class Source {
  readonly n: Named;
  private readonly splices: XmlSplice[] = [];

  constructor(n: Named) {
    this.n = n;
  }

  add(splices: readonly XmlSplice[]): void {
    for (const s of splices) this.splices.push(s);
  }

  /** The source from one offset to another with its splices made. */
  between(from: number, to: number): string {
    const inside = this.splices
      .filter((s) => s.from >= from && s.to <= to)
      .map((s) => ({ from: s.from - from, to: s.to - from, text: s.text }));
    return spliceXml(this.n.t.source.slice(from, to), inside);
  }

  /** One element with its splices made, `also` those that only this writing of it takes. */
  element(el: number, also: readonly XmlSplice[] = []): string {
    const { from, to } = elementRange(this.n.t, el);
    if (also.length === 0) return this.between(from, to);
    const own = new Source(this.n);
    own.add(this.splices.filter((s) => s.from >= from && s.to <= to));
    own.add(also);
    return own.between(from, to);
  }

  text(): string {
    return this.between(0, this.n.t.source.length);
  }
}
