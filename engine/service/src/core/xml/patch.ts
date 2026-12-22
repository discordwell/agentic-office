// The patch writer inside a part: new text replaces source ranges, and every other character is copied from
// the source as it was, so a save changes only the elements an edit changed.
import { tagName, tokenText } from "./access.ts";
import type { WorkMeter } from "./meter.ts";
import { TOKEN, type XmlTokens } from "./tokenize.ts";

/** Replace source.slice(from, to) with text. from === to inserts. */
export interface XmlSplice {
  readonly from: number;
  readonly to: number;
  readonly text: string;
}

/** Applies splices that do not overlap. Two inserts at one offset keep their given order. */
export function spliceXml(
  source: string,
  splices: readonly XmlSplice[],
  meter?: WorkMeter,
): string {
  const sorted = splices
    .map((s, order) => ({ s, order }))
    .sort((a, b) => a.s.from - b.s.from || a.s.to - b.s.to || a.order - b.order)
    .map((x) => x.s);
  const out: string[] = [];
  let at = 0;
  for (const s of sorted) {
    if (s.from < at || s.to < s.from || s.to > source.length)
      throw new RangeError(`splice ${s.from}..${s.to} overlaps another or leaves the source`);
    out.push(source.slice(at, s.from), s.text);
    at = s.to;
  }
  out.push(source.slice(at));
  const text = out.join("");
  if (meter !== undefined) meter.units += text.length + sorted.length;
  return text;
}

/** A splice that replaces tokens from through to - 1 with text. from === to inserts before token from. */
export function replaceTokens(t: XmlTokens, from: number, to: number, text: string): XmlSplice {
  return { from: t.start[from] ?? t.source.length, to: t.start[to] ?? t.source.length, text };
}

/**
 * `xml` as the last of an element's children. An element closed in one tag, as openpyxl writes a list with nothing in
 * it, is opened for it: it has no end tag to go before. An attribute of the element can be written beside it.
 */
export function lastChild(t: XmlTokens, el: number, xml: string): XmlSplice {
  const close = t.pair[el] ?? el;
  if (t.kind[el] !== TOKEN.empty) {
    const at = t.start[close] ?? t.source.length;
    return { from: at, to: at, text: xml };
  }
  const tag = tokenText(t, el);
  const from = t.start[el] ?? 0;
  return {
    from: from + tag.replace(/\s*\/>$/u, "").length,
    to: from + tag.length,
    text: `>${xml}</${tagName(t, el)}>`,
  };
}
