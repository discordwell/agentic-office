// Element names by namespace, not by prefix: a part may bind WordprocessingML to any prefix, or use the Strict
// namespace, and the reader must see "w:p" either way. One pass per part names every element.
import { apart } from "@agentic-office/contracts/marks";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { keptWith } from "../kept.ts";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  earlier,
  others,
  stirred,
  type Copied,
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

export const nameElements = (t: XmlTokens): Named => NAMED.get(t) ?? atOnce(namedSteps(t));

/** As nameElements, in steps. */
export function* namedSteps(t: XmlTokens): Steps<Named> {
  const had = NAMED.get(t);
  if (had !== undefined) return had;
  const from = earlier(t, (was) => NAMED.get(was));
  const [name, scope] = from === null ? [[], []] : [spread(from.was.name, from.copied, t.count), spread(from.was.scope, from.copied, t.count)];
  const named = { t, name, scope };
  const seen: Seen = new Map();
  for (const [a, b] of others(from?.copied ?? [], t.count, (c) => c.at)) yield* nameNew(named, a, b, seen);
  const made = NAMED.get(t);
  if (made !== undefined) return made;
  NAMED.set(t, named);
  PART.set(named, (from === null ? undefined : PART.get(from.was)) ?? {});
  return named;
}

/** The old values where they stand now, and any in the places between them. */
function spread<T>(was: readonly T[], copied: readonly Copied[], count: number): T[] {
  if (was.length === count) {
    const out = was.slice();
    for (const c of copied) if (c.at !== c.from) for (let i = c.from; i < c.to; i++) out[c.at + i - c.from] = was[i] as T;
    return out;
  }
  const parts: T[][] = [];
  let at = 0;
  for (const c of copied) {
    parts.push(new Array<T>(c.at - at).fill(was[0] as T), was.slice(c.from, c.to));
    at = c.at + c.to - c.from;
  }
  return ([] as T[]).concat(...parts);
}

/** By scope, each tag's qualified name's canonical name, so a part's thousand w:r tags make one string. */
type Seen = Map<ReadonlyMap<string, string>, Map<string, string>>;

/** Names the tokens [from, to), which every token before them has been. */
function* nameNew(n: { readonly t: XmlTokens; readonly name: string[]; readonly scope: (ReadonlyMap<string, string> | undefined)[] }, from: number, to: number, seen: Seen): Steps<void> {
  const { t } = n;
  for (let i = from; i < to; i++) {
    if (i % 4096 === 0) yield;
    const kind = t.kind[i];
    if (kind !== TOKEN.start && kind !== TOKEN.empty) {
      n.name[i] = "";
      n.scope[i] = undefined;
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
    n.name[i] = shown;
    n.scope[i] = scope;
  }
}

const PLACES = new WeakMap<Named, ReadonlyMap<string, readonly number[]>>();
const NOWHERE: readonly number[] = [];

/** Where the elements with a name stand in a part, in its order. */
export function placesOf(n: Named, name: string): readonly number[] {
  const places = PLACES.get(n) ?? placesIn(n);
  PLACES.set(n, places);
  return places.get(name) ?? NOWHERE;
}

function placesIn(n: Named): ReadonlyMap<string, readonly number[]> {
  const from = earlier(n.t, (was) => {
    const places = PLACES.get(NAMED.get(was) ?? n);
    return places === undefined ? undefined : { places, count: was.count };
  });
  const copied = from?.copied ?? [];
  const fresh = new Map<string, number[]>();
  for (const [a, b] of others(copied, n.name.length, (c) => c.at))
    for (let i = a; i < b; i++) {
      const own = n.name[i] ?? "";
      if (own === "") continue;
      const at = fresh.get(own);
      if (at === undefined) fresh.set(own, [i]);
      else at.push(i);
    }
  if (from === null) return fresh;
  const all = new Map<string, readonly number[]>(fresh);
  const { from: a, to: b } = stirred(copied, from.was.count);
  // An element round the edit is touched by it too: its name's places are a new list, though they are where they were.
  const round = new Set<string>();
  for (let e = n.t.parent[a] ?? -1; e >= 0; e = n.t.parent[e] ?? -1) round.add(n.name[e] ?? "");
  for (const [name, was] of from.was.places) {
    const own = fresh.get(name) ?? [];
    const [i, j] = [countBelow(was, a), countBelow(was, b)];
    if (i === j && own.length === 0) all.set(name, round.has(name) ? was.slice() : was);
    else {
      const now = [...was.slice(0, i), ...[...movedOf(was, i, j, copied), ...own].sort((x, y) => x - y), ...was.slice(j)];
      if (now.length > 0) all.set(name, now);
    }
  }
  return all;
}

/** Where the elements with a name stand among the tokens [from, to). */
export function placesWithin(n: Named, name: string, from: number, to: number): readonly number[] {
  const places = placesOf(n, name);
  return places.slice(countBelow(places, from), countBelow(places, to));
}

/** How many of the places, in order, are before token `at`. */
export function countBelow(places: readonly number[], at: number): number {
  let [low, high] = [0, places.length];
  while (low < high) {
    const mid = (low + high) >> 1;
    if ((places[mid] ?? 0) < at) low = mid + 1;
    else high = mid;
  }
  return low;
}

/** The places from the i-th to the j-th that are copied, where they are now. */
function movedOf(was: readonly number[], i: number, j: number, copied: readonly Copied[]): number[] {
  const now: number[] = [];
  for (const c of copied) {
    while (i < j && (was[i] ?? 0) < c.from) i++;
    for (; i < j && (was[i] ?? 0) < c.to; i++) now.push((was[i] ?? 0) - c.from + c.at);
  }
  return now;
}

/** What every draft of a part shares. */
const PART = new WeakMap<Named, object>();

/**
 * What `make` makes of a part's elements of these names, of what they hold and of the names of what they stand in, given
 * again in each draft no edit has touched one of them in since. As in keptWith, `by` names everything else it reads.
 */
export function keptByNames<T>(names: readonly string[]): (n: Named, by: readonly unknown[], make: () => T) => T {
  const kept = keptWith<T>();
  return (n, by, make) => kept(PART.get(n) ?? n, [...names.map((x) => placesOf(n, x)), ...by], make);
}

/**
 * What `read` reads of each element with a name and of what it holds, in the part's order: of one no edit has touched, what
 * was read of it in an earlier draft. It names no token, since an edit before one moves it.
 */
export function readOfEach<T>(name: string, read: (n: Named, i: number) => T): (n: Named) => readonly T[] {
  const kept = new WeakMap<Named, { readonly places: readonly number[]; readonly made: readonly T[] }>();
  const readAnew = (n: Named): readonly T[] => {
    const places = placesOf(n, name);
    const from = earlier(n.t, (was) => {
      const had = kept.get(NAMED.get(was) ?? n);
      return had === undefined ? undefined : { ...had, count: was.count };
    });
    if (from === null) return places.map((i) => read(n, i));
    const { from: a, to: b } = stirred(from.copied, from.was.count);
    const { places: were, made } = from.was;
    const [i, j] = [countBelow(were, a), countBelow(were, b)];
    const now = places.slice(i, places.length - (were.length - j)).map((at) => read(n, at));
    const out = [...made.slice(0, i), ...now, ...made.slice(j)];
    // An element round the edit begins before it.
    for (let e = n.t.parent[a] ?? -1; e >= 0; e = n.t.parent[e] ?? -1) if (n.name[e] === name) out[countBelow(places, e)] = read(n, e);
    return out;
  };
  return (n) => {
    const had = kept.get(n)?.made ?? readAnew(n);
    kept.set(n, { places: placesOf(n, name), made: had });
    return had;
  };
}

/** Where the elements with any of these names stand, in the part's order. */
export const placesAmong = (n: Named, names: readonly string[]): number[] =>
  names.flatMap((name) => placesOf(n, name)).sort((a, b) => a - b);

const BREAKS = /[\n\r]+/u;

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
    if (a.name.slice(colon + 1) === local && canonOf(scope, a.name, colon) === ns) return shownValue(a.raw, ns);
  }
  return undefined;
}
const canonOf = (scope: Named["scope"][number] | undefined, name: string, colon: number): string => (colon === -1 ? "" : (scope?.get(name.slice(0, colon)) ?? "?"));
function shownValue(raw: string, ns: string): string {
  const value = decodeAttribute(raw);
  return ns !== "" && BREAKS.test(value) ? value.split(BREAKS).join(" ").trim() : apart(value);
}

/** The attributes of an element in the namespace whose canonical prefix is `ns`, by their local names, each as attr gives it. */
export function attrsIn(n: Named, i: number, ns: string): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  for (const a of attributesOf(n.t, i)) {
    const colon = a.name.indexOf(":");
    const local = a.name.slice(colon + 1);
    if (!out.has(local) && canonOf(n.scope[i], a.name, colon) === ns) out.set(local, shownValue(a.raw, ns));
  }
  return out;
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
  return textContent(n.t, i).replace(/\r\n?|\n/gu, " ");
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
