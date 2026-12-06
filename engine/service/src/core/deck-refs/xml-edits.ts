// Splices the slide-level holders and the slide ops write into list parts: a new list entry in the list's own prefix,
// an entry put first in a list that may be an empty element, an element's text set, and an attribute taken off.
import { attributesOf, elementRange, prefixOf, tagName, textContent } from "../xml/access.ts";
import { escapeAttribute, escapeText } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import { TOKEN, type XmlTokens } from "../xml/tokenize.ts";

/** The qualified name an element of this local name takes beside or inside element el: el's own prefix. */
export function prefixed(t: XmlTokens, el: number, local: string): string {
  const pfx = prefixOf(tagName(t, el));
  return pfx === "" ? local : `${pfx}:${local}`;
}

/** An empty element's start tag, opened: `<a b="1"/>` as `<a b="1">`. */
function opened(t: XmlTokens, el: number): string {
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to).replace(/\s*\/>$/u, ">");
}

/** A splice that puts `xml` first inside element el, an empty element opened to hold it. */
export function insertFirst(t: XmlTokens, el: number, xml: string): XmlSplice {
  const r = elementRange(t, el);
  if (t.kind[el] === TOKEN.empty)
    return { from: r.from, to: r.to, text: `${opened(t, el)}${xml}</${tagName(t, el)}>` };
  const at = t.start[el + 1] ?? r.to;
  return { from: at, to: at, text: xml };
}

/** A splice that puts `xml` last inside element el, an empty element opened to hold it. */
export function insertLast(t: XmlTokens, el: number, xml: string): XmlSplice {
  if (t.kind[el] === TOKEN.empty) return insertFirst(t, el, xml);
  const at = t.start[t.pair[el] ?? el] ?? elementRange(t, el).to;
  return { from: at, to: at, text: xml };
}

/** A splice that sets element el's text, or null when it holds that text already. */
export function setText(t: XmlTokens, el: number | undefined, text: string): XmlSplice | null {
  if (el === undefined || textContent(t, el) === text) return null;
  const r = elementRange(t, el);
  if (t.kind[el] === TOKEN.empty)
    return {
      from: r.from,
      to: r.to,
      text: `${opened(t, el)}${escapeText(text)}</${tagName(t, el)}>`,
    };
  return {
    from: t.start[el + 1] ?? r.to,
    to: t.start[t.pair[el] ?? el] ?? r.to,
    text: escapeText(text),
  };
}

/** A splice that takes attribute `name` off element el with the space before it, or null when it has none. */
export function dropAttribute(t: XmlTokens, el: number, name: string): XmlSplice | null {
  const a = attributesOf(t, el).find((x) => x.name === name);
  if (a === undefined) return null;
  const s = t.source;
  let from = s.lastIndexOf(name, a.valueStart);
  while (from > 0 && /\s/u.test(s.charAt(from - 1))) from--;
  return { from, to: a.valueEnd + 1, text: "" };
}

/** A splice that sets attribute `name` of element el where it is written, or adds it after the element's name. */
export function setAttribute(t: XmlTokens, el: number, name: string, value: string): XmlSplice {
  const a = attributesOf(t, el).find((x) => x.name === name);
  if (a !== undefined) {
    const quote = t.source.charAt(a.valueStart - 1) === "'" ? "'" : '"';
    return { from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, quote) };
  }
  const end = t.nameEnd[el] ?? 0;
  return { from: end, to: end, text: ` ${name}="${escapeAttribute(value, '"')}"` };
}
