// Reading a tokenized part: tag names, attributes with their source ranges, namespaces, children and text.
// Every function trusts tokens that tokenizeXml produced.
import { apart } from "@agentic-office/contracts/marks";
import { isSpace } from "./chars.ts";
import { decodeAttribute, decodeText } from "./escape.ts";
import { TOKEN, XML_NAMESPACE, type XmlTokens } from "./tokenize.ts";

export interface XmlAttribute {
  readonly name: string;
  /** The value as written, references unexpanded. */
  readonly raw: string;
  /** Source offsets of the value between its quotes. */
  readonly valueStart: number;
  readonly valueEnd: number;
}

/** The source text of token i. */
export function tokenText(t: XmlTokens, i: number): string {
  return t.source.slice(t.start[i], t.start[i + 1]);
}

export function isElement(t: XmlTokens, i: number): boolean {
  return t.kind[i] === TOKEN.start || t.kind[i] === TOKEN.empty;
}

/** The qualified name of a start, empty or end tag. */
export function tagName(t: XmlTokens, i: number): string {
  const at = (t.start[i] ?? 0) + (t.kind[i] === TOKEN.end ? 2 : 1);
  return t.source.slice(at, t.nameEnd[i]);
}

export function localName(qname: string): string {
  return qname.slice(qname.indexOf(":") + 1);
}

export function prefixOf(qname: string): string {
  const colon = qname.indexOf(":");
  return colon === -1 ? "" : qname.slice(0, colon);
}

/** The attributes of a start or empty tag, in source order; none of a text, whatever it says. */
export function attributesOf(t: XmlTokens, i: number): readonly XmlAttribute[] {
  const s = t.source;
  const end = t.start[i + 1] ?? s.length;
  const out: XmlAttribute[] = [];
  let p = t.nameEnd[i] ?? end;
  for (;;) {
    while (p < end && isSpace(s.charCodeAt(p))) p++;
    const c = s.charCodeAt(p);
    if (p >= end || c === 0x3e || c === 0x2f) return out;
    const nameStart = p;
    while (p < end && !isSpace(s.charCodeAt(p)) && s.charCodeAt(p) !== 0x3d) p++;
    const name = s.slice(nameStart, p);
    const equals = s.indexOf("=", p);
    // A text has no attributes: read on from here, it would be the rest of the file, and from its end again the beginning.
    if (equals < 0 || equals >= end) return out;
    p = equals + 1;
    while (isSpace(s.charCodeAt(p))) p++;
    const quote = s.charAt(p);
    const valueStart = p + 1;
    const valueEnd = s.indexOf(quote, valueStart);
    out.push({ name, raw: s.slice(valueStart, valueEnd), valueStart, valueEnd });
    p = valueEnd + 1;
  }
}

/** The value of the attribute with this qualified name, as a reader sees it. */
export function attribute(t: XmlTokens, i: number, qname: string): string | undefined {
  const a = attributesOf(t, i).find((x) => x.name === qname);
  return a === undefined ? undefined : decodeAttribute(a.raw);
}

/** The namespace a prefix has at element i ("" is the default namespace), or undefined when it is unbound. */
export function resolvePrefix(t: XmlTokens, i: number, prefix: string): string | undefined {
  if (prefix === "xml") return XML_NAMESPACE;
  const decl = prefix === "" ? "xmlns" : `xmlns:${prefix}`;
  for (let e = i; e !== -1; e = t.parent[e] ?? -1) {
    const value = attribute(t, e, decl);
    if (value !== undefined) return value;
  }
  return prefix === "" ? "" : undefined;
}

/** The prefix `wish` for a new element to declare on itself, or another where its own name's, `own` ("a:"), is that one. */
export const prefixBeside = (own: string, wish: string): string => (own === `${wish}:` ? `${wish}1` : wish);

/** The namespace of element i's name. */
export function namespaceOf(t: XmlTokens, i: number): string {
  return resolvePrefix(t, i, prefixOf(tagName(t, i))) ?? "";
}

/** The child elements of element i: their start or empty tags, in order. */
export const childElements = (t: XmlTokens, i: number): number[] => (t.kind[i] === TOKEN.start ? elementsIn(t, i + 1, t.pair[i] ?? i) : []);

/** The elements among the tokens from one up to another that stand in none of the others. */
export function elementsIn(t: XmlTokens, from: number, to: number): number[] {
  const out: number[] = [];
  for (let j = from; j < to;) {
    if (t.kind[j] === TOKEN.start) {
      out.push(j);
      j = (t.pair[j] ?? j) + 1;
    } else {
      if (t.kind[j] === TOKEN.empty) out.push(j);
      j++;
    }
  }
  return out;
}

/** The character data inside element i, CDATA included, as a reader sees it. */
export function textContent(t: XmlTokens, i: number): string {
  const parts: string[] = [];
  const end = t.kind[i] === TOKEN.start ? (t.pair[i] ?? i) : i;
  for (let j = i + 1; j < end; j++) {
    if (t.kind[j] === TOKEN.text) parts.push(decodeText(tokenText(t, j)));
    else if (t.kind[j] === TOKEN.cdata)
      parts.push(t.source.slice((t.start[j] ?? 0) + 9, (t.start[j + 1] ?? 0) - 3));
  }
  return apart(parts.join(""));
}

/** Source offsets of element i from its start tag through its end tag. */
export function elementRange(
  t: XmlTokens,
  i: number,
): { readonly from: number; readonly to: number } {
  const last = t.kind[i] === TOKEN.start ? (t.pair[i] ?? i) : i;
  return { from: t.start[i] ?? 0, to: t.start[last + 1] ?? t.source.length };
}

/** The token the source's character `at` stands in. */
export function tokenAt(t: XmlTokens, at: number): number {
  let [low, high] = [0, t.count - 1];
  while (low < high) {
    const mid = (low + high + 1) >> 1;
    if ((t.start[mid] ?? 0) <= at) low = mid;
    else high = mid - 1;
  }
  return low;
}

/** Every value that an attribute of this local name has in a text, as a reader sees it, and maybe some that only look so. */
export function attributeValues(source: string, local: string): string[] {
  const out: string[] = [];
  for (let at = source.indexOf(local); at >= 0; at = source.indexOf(local, at + local.length)) {
    const quote = /^\s*=\s*(["'])/u.exec(source.slice(at + local.length, at + local.length + 40));
    if (quote === null) continue;
    const from = at + local.length + quote[0].length;
    out.push(decodeAttribute(source.slice(from, source.indexOf(quote[1] ?? "", from))));
  }
  return out;
}
