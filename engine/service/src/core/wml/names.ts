// Element names by namespace, not by prefix: a part may bind WordprocessingML to any prefix, or use the Strict
// namespace, and the reader must see "w:p" either way. One pass per part names every element.
import {
  attributesOf,
  childElements,
  decodeAttribute,
  tagName,
  textContent,
  TOKEN,
  type XmlTokens,
} from "../xml/index.ts";

const CANONICAL = new Map<string, string>([
  ["http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w"],
  ["http://purl.oclc.org/ooxml/wordprocessingml/main", "w"],
  ["http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r"],
  ["http://purl.oclc.org/ooxml/officeDocument/relationships", "r"],
  ["http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", "wp"],
  ["http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing", "wp"],
  ["http://schemas.openxmlformats.org/drawingml/2006/main", "a"],
  ["http://purl.oclc.org/ooxml/drawingml/main", "a"],
  ["http://schemas.openxmlformats.org/drawingml/2006/picture", "pic"],
  ["http://schemas.openxmlformats.org/markup-compatibility/2006", "mc"],
  ["http://schemas.microsoft.com/office/word/2010/wordprocessingShape", "wps"],
  ["http://schemas.microsoft.com/office/word/2010/wordprocessingGroup", "wpg"],
  ["http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas", "wpc"],
  ["http://schemas.microsoft.com/office/word/2010/wordml", "w14"],
  ["http://schemas.microsoft.com/office/word/2012/wordml", "w15"],
  ["http://schemas.microsoft.com/office/word/2016/wordml/cid", "w16cid"],
  ["http://schemas.microsoft.com/office/word/2018/wordml/cex", "w16cex"],
  ["urn:schemas-microsoft-com:vml", "v"],
  ["http://schemas.openxmlformats.org/officeDocument/2006/math", "m"],
  ["http://www.w3.org/XML/1998/namespace", "xml"],
]);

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
  const name: string[] = Array.from({ length: t.count }, () => "");
  const scopes: (ReadonlyMap<string, string> | undefined)[] = Array.from({ length: t.count });
  const stack: ReadonlyMap<string, string>[] = [];
  // By scope, each tag's qualified name's canonical name, so a part's thousand w:r tags make one string.
  const seen = new Map<ReadonlyMap<string, string>, Map<string, string>>();
  let current = XML_SCOPE;
  for (let i = 0; i < t.count; i++) {
    const kind = t.kind[i];
    if (kind === TOKEN.end) {
      current = stack.pop() ?? XML_SCOPE;
      continue;
    }
    if (kind !== TOKEN.start && kind !== TOKEN.empty) continue;
    const scope = declaredScope(t, i, current);
    scopes[i] = scope;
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
    name[i] = shown;
    if (kind === TOKEN.start) {
      stack.push(current);
      current = scope;
    }
  }
  const named = { t, name, scope: scopes };
  NAMED.set(t, named);
  return named;
}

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
    if (a.name.slice(colon + 1) !== local) continue;
    const prefix = colon === -1 ? null : a.name.slice(0, colon);
    const canon = prefix === null ? "" : (scope?.get(prefix) ?? "?");
    if (canon !== ns) continue;
    const value = decodeAttribute(a.raw);
    return ns !== "" && BREAKS.test(value) ? value.split(BREAKS).join(" ").trim() : value;
  }
  return undefined;
}

/** w:val, the attribute most WordprocessingML properties carry. */
export function wVal(n: Named, i: number): string | undefined {
  return attr(n, i, "w", "val");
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

export function text(n: Named, i: number): string {
  return textContent(n.t, i);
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
  theme: "/theme",
  settings: "/settings",
  fontTable: "/fontTable",
} as const;

/** Transitional, Strict and Microsoft relationship types all end with the same path segment. */
export function relTypeIs(type: string, kind: keyof typeof REL_TYPES): boolean {
  return type.endsWith(REL_TYPES[kind]);
}
