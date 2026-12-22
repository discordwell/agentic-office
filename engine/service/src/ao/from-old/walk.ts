// A walk over an XML part's tags and words, in the order they stand, for the readers that count what a file holds.
import { attribute, decodeText, TOKEN, tagName, tokenizeXml, tokenText, type XmlTokens } from "../../core/xml/index.ts";

export interface Visitor {
  /** A start or empty tag by its name as written, `text:p`; false passes over all it holds, and its close. */
  open(name: string, attr: (name: string) => string | undefined): boolean | void;
  close(name: string): void;
  text(s: string): void;
}

function visit(t: XmlTokens, v: Visitor): void {
  for (let i = 0; i < t.count; i++) {
    const kind = t.kind[i];
    if (kind === TOKEN.start || kind === TOKEN.empty) {
      const name = tagName(t, i);
      const inside = v.open(name, (a) => attribute(t, i, a)) !== false;
      if (kind === TOKEN.empty && inside) v.close(name);
      if (kind === TOKEN.start && !inside) i = t.pair[i] ?? i;
    } else if (kind === TOKEN.end) v.close(tagName(t, i));
    else if (kind === TOKEN.text) v.text(decodeText(tokenText(t, i)));
    else if (kind === TOKEN.cdata) v.text(tokenText(t, i).slice(9, -3));
  }
}

/** Walks the part; false for XML that is not well formed. */
export function walkXml(xml: string, v: Visitor): boolean {
  const t = tokenizeXml(xml);
  if (t.ok) visit(t.tokens, v);
  return t.ok;
}
