// Element names by namespace, not by prefix: a part may bind WordprocessingML to any prefix, or use the Strict
// namespace, and the reader must see "w:p" either way. One pass per part names every element.
import {
  attributesOf,
  childElements,
  decodeAttribute,
  earlier,
  OFFICE_PREFIXES,
  tagName,
  textContent,
  TOKEN,
  XML_NAMESPACE,
  type XmlTokens,
} from "../xml/index.ts";

const CANONICAL = new Map([...OFFICE_PREFIXES, [XML_NAMESPACE, "xml"]]);

function canonical(uri: string): string {
  return uri === "" ? "" : (CANONICAL.get(uri) ?? `{${uri}}`);
}

/** A tokenized XML part with every element named "w:p", "wp:anchor", "mc:Choice", or "{uri}local" for others. */
export interface Named {
  readonly t: XmlTokens;
  /** By token index; "" for a token that is not a start or empty tag. */
  readonly name: readonly string[];
  /** By token index of an element: its prefixes, each mapped to a canonical one. */
  readonly scope: readonly (ReadonlyMap<string, string> | undefined)[];
}

const XML_SCOPE: ReadonlyMap<string, string> = new Map([["xml", "xml"]]);

/** True when the tag's attributes, from its name's end to the next token, hold "xmlns". */
function declares(t: XmlTokens, i: number): boolean {
  const s = t.source;
  const end = (t.start[i + 1] ?? s.length) - 5;
  // Within the tag only: a search to the part's end makes naming a part quadratic in its length.
  for (let k = t.nameEnd[i] ?? 0; k <= end; k++)
    if (s.charCodeAt(k) === 120 && s.startsWith("xmlns", k)) return true;
  return false;
}

function declaredScope(
  t: XmlTokens,
  i: number,
  outer: ReadonlyMap<string, string>,
): ReadonlyMap<string, string> {
  if (!declares(t, i)) return outer;
  const scope = new Map(outer);
  for (const a of attributesOf(t, i)) {
    if (a.name === "xmlns") scope.set("", canonical(decodeAttribute(a.raw)));
    else if (a.name.startsWith("xmlns:"))
      scope.set(a.name.slice(6), canonical(decodeAttribute(a.raw)));
  }
  return scope;
}

// A part is named once per tokens: every reader and every review pass of an unchanged part shares the result.
const NAMED = new WeakMap<XmlTokens, Named>();

export function nameElements(t: XmlTokens): Named {
  const had = NAMED.get(t);
  if (had !== undefined) return had;
  const from = earlier(t, (was) => NAMED.get(was));
  const name: string[] = [];
  const scope: (ReadonlyMap<string, string> | undefined)[] = [];
  const named = { t, name, scope };
  const seen: Seen = new Map();
  let at = 0;
  for (const c of from?.copied ?? []) {
    nameNew(named, at, c.at, seen);
    append(name, from?.was.name ?? [], c.from, c.to);
    append(scope, from?.was.scope ?? [], c.from, c.to);
    at = c.at + c.to - c.from;
  }
  nameNew(named, at, t.count, seen);
  NAMED.set(t, named);
  return named;
}

function append<T>(into: T[], from: readonly T[], a: number, b: number): void {
  for (let i = a; i < b; i++) into.push(from[i] as T);
}

/** By scope, each tag's qualified name's canonical name, so a part's thousand w:r tags make one string. */
type Seen = Map<ReadonlyMap<string, string>, Map<string, string>>;

/** Names the tokens [from, to), which every token before them has been. */
function nameNew(n: { readonly t: XmlTokens; readonly name: string[]; readonly scope: (ReadonlyMap<string, string> | undefined)[] }, from: number, to: number, seen: Seen): void {
  const { t } = n;
  for (let i = from; i < to; i++) {
    const kind = t.kind[i];
    if (kind !== TOKEN.start && kind !== TOKEN.empty) {
      n.name.push("");
      n.scope.push(undefined);
      continue;
    }
    const scope = declaredScope(t, i, n.scope[t.parent[i] ?? -1] ?? XML_SCOPE);
    const q = tagName(t, i);
    const names = seen.get(scope) ?? new Map<string, string>();
    seen.set(scope, names);
    let shown = names.get(q);
    if (shown === undefined) {
      const colon = q.indexOf(":");
      const prefix = colon === -1 ? "" : q.slice(0, colon);
      shown = `${scope.get(prefix) ?? "?"}:${q.slice(colon + 1)}`;
      names.set(q, shown);
    }
    n.name.push(shown);
    n.scope.push(scope);
  }
}

const PLACES = new WeakMap<Named, ReadonlyMap<string, readonly number[]>>();
const NOWHERE: readonly number[] = [];

/** Where the elements with a name stand in a part, in its order. */
export function placesOf(n: Named, name: string): readonly number[] {
  let places = PLACES.get(n);
  if (places === undefined) {
    const all = new Map<string, number[]>();
    for (let i = 0; i < n.name.length; i++) {
      const own = n.name[i] ?? "";
      if (own === "") continue;
      const at = all.get(own);
      if (at === undefined) all.set(own, [i]);
      else at.push(i);
    }
    places = all;
    PLACES.set(n, places);
  }
  return places.get(name) ?? NOWHERE;
}

/** Where the elements with any of these names stand, in the part's order. */
export const placesAmong = (n: Named, names: readonly string[]): number[] =>
  names.flatMap((name) => placesOf(n, name)).sort((a, b) => a - b);

const BREAKS = /[\n\r]+/u;

/** A text on its own, not as a part of the source it was cut from, which it would hold in memory after its draft is gone. */
const apart = (text: string): string => (text.length < 13 ? text : ` ${text}`.slice(1));

/**
 * The value of attribute `local` in the namespace whose canonical prefix is `ns` ("" for no namespace). One of a
 * namespace is a name, a number or a word of a list, as a style's, a reviewer's, a font's, a bookmark's and a content
 * control's are: a line break in it, which only a reference holds (&#10;), reads as a space everywhere,
 * so that no name ends a line of the folder. A picture's alternative text has no namespace, and keeps its lines.
 */
export function attr(n: Named, i: number, ns: string, local: string): string | undefined {
  const scope = n.scope[i];
  for (const a of attributesOf(n.t, i)) {
    const colon = a.name.indexOf(":");
    if (a.name.slice(colon + 1) !== local) continue;
    const prefix = colon === -1 ? null : a.name.slice(0, colon);
    const canon = prefix === null ? "" : (scope?.get(prefix) ?? "?");
    if (canon !== ns) continue;
    const value = decodeAttribute(a.raw);
    return ns !== "" && BREAKS.test(value) ? value.split(BREAKS).join(" ").trim() : apart(value);
  }
  return undefined;
}

/** w:val, the attribute most WordprocessingML properties carry. */
export function wVal(n: Named, i: number): string | undefined {
  return attr(n, i, "w", "val");
}

/** The rows of a table or the cells of a row, those in a content control or other frame round them too. */
export function partsOf(n: Named, el: number, name: "w:tr" | "w:tc"): number[] {
  const frames = new Set(["w:sdt", "w:sdtContent", "w:customXml"]);
  return children(n, el).flatMap((c) => (n.name[c] === name ? [c] : frames.has(n.name[c] ?? "") ? partsOf(n, c, name) : []));
}

export function children(n: Named, i: number): number[] {
  return childElements(n.t, i);
}

/** The first child element with this name, or -1. */
export function child(n: Named, i: number, name: string): number {
  for (const c of childElements(n.t, i)) if (n.name[c] === name) return c;
  return -1;
}

/**
 * True when element i is a form of an mc:AlternateContent that is passed over: any but its first mc:Choice. It holds
 * the same words as that one, for a program that cannot read that one (ECMA-376 Part 3 9.3).
 */
export function otherForm(n: Named, i: number): boolean {
  const up = n.t.parent[i] ?? -1;
  if (up < 0 || n.name[up] !== "mc:AlternateContent") return false;
  const first = child(n, up, "mc:Choice");
  return first >= 0 && i !== first;
}

/** An element's words as Word shows them: a line end in its markup, as an indented file has, is a space. */
export function text(n: Named, i: number): string {
  return apart(textContent(n.t, i).replace(/\r\n?|\n/gu, " "));
}

/** A toggle property such as <w:b/>: on unless w:val says false, 0 or off (ECMA-376 17.17.4). */
export function toggleOn(n: Named, i: number): boolean {
  const v = wVal(n, i);
  return v === undefined || !(v === "0" || v === "false" || v === "off");
}

/** The integer value of an attribute, or null when absent or not an integer. */
export function intAttr(n: Named, i: number, ns: string, local: string): number | null {
  const v = attr(n, i, ns, local);
  if (v === undefined || !/^-?\d+$/.test(v.trim())) return null;
  return Number.parseInt(v, 10);
}

export const REL_TYPES = {
  styles: "/styles",
  numbering: "/numbering",
  footnotes: "/footnotes",
  endnotes: "/endnotes",
  comments: "/comments",
  commentsExtended: "/commentsExtended",
  commentsIds: "/commentsIds",
  commentsExtensible: "/commentsExtensible",
  people: "/people",
  header: "/header",
  footer: "/footer",
  hyperlink: "/hyperlink",
  image: "/image",
  theme: "/theme",
  settings: "/settings",
  fontTable: "/fontTable",
  glossaryDocument: "/glossaryDocument",
} as const;

/** Transitional, Strict and Microsoft relationship types all end with the same path segment. */
export function relTypeIs(type: string, kind: keyof typeof REL_TYPES): boolean {
  return type.endsWith(REL_TYPES[kind]);
}
