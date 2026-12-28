// An element of one part written for another: under the prefix that part has for its own elements, every other namespace
// declared on it, and each attribute and text as the file made has it.
import { attributesOf, childElements, decodeAttribute, escapeAttribute, escapeText, localName, namespaceOf, prefixOf, resolvePrefix, tagName, textContent, TOKEN, tokenizeXml, type XmlTokens } from "../xml/index.ts";

/** What each side of a graft's names and texts are there; null takes an attribute off. */
export interface Grafting {
  /** The prefix of the other part's own elements, "" or "x:"; null: every name stays as it is written. */
  readonly prefix: string | null;
  /** By the element and the attribute's name as it is written. */
  readonly attr?: (el: number, name: string, value: string) => string | null;
  readonly text?: (el: number, text: string) => string;
  /** Whether an element goes along; all do without it. */
  readonly keeps?: (el: number) => boolean;
}

/** Attributes that only mean something in the part they stand in: a revision's id. */
const OWN = /^(?:xr\d*|x14ac|mc):/u;

export function grafted(t: XmlTokens, root: number, g: Grafting): string {
  const main = namespaceOf(t, t.root);
  const declared = new Map<string, string>();
  const need = (el: number, prefix: string): void => {
    const uri = prefix === "" || prefix === "xml" ? undefined : resolvePrefix(t, el, prefix);
    if (uri !== undefined) declared.set(prefix, uri);
  };
  // An element written with no prefix is of the namespace that stands round it there.
  const own = attributesOf(t, root).some((a) => a.name === "xmlns") ? "" : (resolvePrefix(t, root, "") ?? "");
  const plain = g.prefix === null && own !== "" ? ` xmlns="${escapeAttribute(own, '"')}"` : "";
  if (g.prefix === null)
    for (let e = t.parent[root] ?? -1; e !== -1; e = t.parent[e] ?? -1)
      for (const a of attributesOf(t, e)) if (a.name.startsWith("xmlns:") && !declared.has(a.name.slice(6))) declared.set(a.name.slice(6), decodeAttribute(a.raw));
  const nameOf = (el: number): string => {
    const name = tagName(t, el);
    if (g.prefix !== null && namespaceOf(t, el) === main) return `${g.prefix}${localName(name)}`;
    need(el, prefixOf(name));
    return name;
  };
  const written = (el: number): string => {
    const name = nameOf(el);
    let attrs = "";
    for (const a of attributesOf(t, el)) {
      // The main namespace has the other part's prefix now.
      if (g.prefix !== null && a.name === "xmlns" && namespaceOf(t, el) === main) continue;
      if (g.prefix !== null && OWN.test(a.name)) continue;
      const value = g.attr === undefined ? decodeAttribute(a.raw) : g.attr(el, a.name, decodeAttribute(a.raw));
      if (value === null) continue;
      if (!a.name.startsWith("xmlns")) need(el, prefixOf(a.name));
      attrs += ` ${a.name}="${escapeAttribute(value, '"')}"`;
    }
    const kids = childElements(t, el).filter((k) => g.keeps?.(k) ?? true);
    const text = kids.length > 0 || t.kind[el] === TOKEN.empty ? "" : textContent(t, el);
    const inside = kids.length > 0 ? kids.map(written).join("") : escapeText(g.text === undefined || text === "" ? text : g.text(el, text));
    // The names that the whole needs are known once all of it is written.
    return `<${name}${el === root ? ROOT : ""}${attrs}${inside === "" ? "/>" : `>${inside}</${name}>`}`;
  };
  const all = written(root);
  const bound = new Set(attributesOf(t, root).flatMap((a) => (a.name.startsWith("xmlns:") ? [a.name.slice(6)] : [])));
  return all.replace(ROOT, () => plain + [...declared].flatMap(([p, uri]) => (bound.has(p) ? [] : [` xmlns:${p}="${escapeAttribute(uri, '"')}"`])).join(""));
}
const ROOT = "\u0000";

/** What an element of a part says of itself and in what it holds, without the cells it is on and the formulas it has. */
export function settingsSaid(t: XmlTokens, el: number, past: (local: string) => boolean = () => false): string {
  const attrs = attributesOf(t, el)
    .filter((a) => !a.name.startsWith("xmlns") && !OWN.test(a.name) && !/^(?:sqref|ref|priority|dxfId)$/u.test(a.name))
    .map((a) => `${a.name}=${decodeAttribute(a.raw)}`)
    .sort();
  const kids = childElements(t, el).filter((k) => !PLACED.test(localName(tagName(t, k))) && !past(localName(tagName(t, k))));
  return `${localName(tagName(t, el))}[${attrs.join()}](${kids.map((k) => settingsSaid(t, k, past)).join("")})`;
}
const PLACED = /^(?:f|formula\d?|sqref|cfvo|numCache|strCache|multiLvlStrCache|ptCount)$/u;

/** What an element says, whichever prefix, order of attributes and ids of its own it is written with. */
export function sayingOf(xml: string): string {
  const read = tokenizeXml(xml);
  if (!read.ok) return xml;
  const t = read.tokens;
  const said = (el: number): string => {
    const attrs = attributesOf(t, el)
      .filter((a) => !a.name.startsWith("xmlns") && !OWN.test(a.name) && a.name !== "priority")
      .map((a) => `${a.name}=${decodeAttribute(a.raw)}`)
      .sort();
    const kids = childElements(t, el);
    return `${localName(tagName(t, el))}[${attrs.join(",")}](${kids.length > 0 ? kids.map(said).join("") : textContent(t, el)})`;
  };
  return said(t.root);
}
