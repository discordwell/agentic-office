// Reading SpreadsheetML tokens: elements by transitional namespace and local name, attributes as a reader sees them,
// and the relationship id attribute under whatever prefix the part binds. Strict parts read through the same calls.
import {
  attributesOf,
  childElements,
  isElement,
  localName,
  namespaceOf,
  prefixOf,
  resolvePrefix,
  tagName,
} from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { REL, SML, transitionalNs } from "./strict.ts";

export function nsOf(t: XmlTokens, i: number): string {
  return transitionalNs(namespaceOf(t, i));
}

export function isEl(t: XmlTokens, i: number, local: string, uri: string = SML): boolean {
  return localName(tagName(t, i)) === local && nsOf(t, i) === uri;
}

/** The child elements of i with this local name in this namespace. */
export function kids(t: XmlTokens, i: number, local: string, uri: string = SML): number[] {
  return childElements(t, i).filter((c) => isEl(t, c, local, uri));
}

export function kid(t: XmlTokens, i: number, local: string, uri: string = SML): number | undefined {
  return childElements(t, i).find((c) => isEl(t, c, local, uri));
}

/** Every element inside i, at any depth, with this local name in this namespace, in document order. */
export function descendants(t: XmlTokens, i: number, local: string, uri: string): number[] {
  const out: number[] = [];
  const end = t.pair[i] ?? i;
  for (let j = i + 1; j < end; j++) if (isElement(t, j) && isEl(t, j, local, uri)) out.push(j);
  return out;
}

/** An unprefixed attribute, as a reader sees it. */
export function attr(t: XmlTokens, i: number, name: string): string | undefined {
  const a = attributesOf(t, i).find((x) => x.name === name);
  return a === undefined ? undefined : decodeAttribute(a.raw);
}

/** A prefixed attribute in the given namespace, whatever its prefix: r:id, under Strict's namespace too. */
export function nsAttr(t: XmlTokens, i: number, uri: string, local: string): string | undefined {
  for (const a of attributesOf(t, i)) {
    const prefix = prefixOf(a.name);
    if (prefix === "" || prefix === "xmlns" || localName(a.name) !== local) continue;
    if (transitionalNs(resolvePrefix(t, i, prefix) ?? "") === uri) return decodeAttribute(a.raw);
  }
  return undefined;
}

export function relId(t: XmlTokens, i: number): string | undefined {
  return nsAttr(t, i, REL, "id");
}

/** xsd:boolean: "1" and "true", "0" and "false". */
export function bool(value: string | undefined, absent: boolean): boolean {
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return absent;
}

export function int(value: string | undefined): number | null {
  if (value === undefined || !/^\s*[+-]?\d+\s*$/u.test(value)) return null;
  return Number.parseInt(value, 10);
}

export function num(value: string | undefined): number | null {
  if (value === undefined || value.trim() === "") return null;
  const n = Number(value);
  return Number.isFinite(n) ? n : null;
}
