// The lists of the styles part, its fonts, fills, borders, cellXfs and dxfs, each read whole and grown at its end.
import {
  attributesOf,
  childElements,
  elementRange,
  localName,
  tagName,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { keyOf, readEl, writeEl, type El } from "./elements.ts";

export interface List {
  readonly container: number | null;
  readonly items: El[];
  readonly base: number;
  /** Each entry's key to its first index. */
  readonly keys: Map<string, number>;
}

export function listOf(t: XmlTokens, container: string, item: string): List {
  const c = childElements(t, t.root).find((k) => localName(tagName(t, k)) === container);
  const items =
    c === undefined
      ? []
      : childElements(t, c)
          .filter((k) => localName(tagName(t, k)) === item)
          .map((k) => readEl(t, k));
  const keys = new Map<string, number>();
  for (const [i, e] of items.entries()) if (!keys.has(keyOf(e))) keys.set(keyOf(e), i);
  return { container: c ?? null, items, base: items.length, keys };
}

/** Where the first of the part's children of these names starts, or its end tag where it has none of them. */
export function startOf(t: XmlTokens, names: readonly string[]): number {
  const next = childElements(t, t.root).find((k) => names.includes(localName(tagName(t, k))));
  return t.start[next ?? t.pair[t.root] ?? t.root] ?? 0;
}

/** The entries a list gained, before its end tag, and its count moved. */
export function appended(t: XmlTokens, l: List, p: string): XmlSplice[] {
  if (l.container === null || l.items.length === l.base) return [];
  const text = l.items
    .slice(l.base)
    .map((e) => writeEl(e, p))
    .join("");
  const out: XmlSplice[] = [];
  const count = attributesOf(t, l.container).find((a) => a.name === "count");
  if (t.kind[l.container] === TOKEN.empty) {
    const r = elementRange(t, l.container);
    const head = t.source.slice(r.from, r.to).replace(/\s*\/>$/u, "");
    const counted =
      count === undefined
        ? head
        : head.slice(0, count.valueStart - r.from) +
          String(l.items.length) +
          head.slice(count.valueEnd - r.from);
    return [{ from: r.from, to: r.to, text: `${counted}>${text}</${tagName(t, l.container)}>` }];
  }
  if (count !== undefined)
    out.push({ from: count.valueStart, to: count.valueEnd, text: String(l.items.length) });
  const end = t.start[t.pair[l.container] ?? l.container] ?? 0;
  out.push({ from: end, to: end, text });
  return out;
}
