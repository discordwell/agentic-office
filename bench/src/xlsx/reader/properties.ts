/// <reference types="node" />
// Document properties (ECMA-376 Part 2, 11 for core, Part 1) and every text the package holds, so a check can tell
// that a string is in no part, hidden ones included.
import { elements, type XElement } from "../../reference/xml.ts";
import type { XlsxPackage } from "./package.ts";
import { at, kids, NS, textOf } from "./xml.ts";

const relPart = (pkg: XlsxPackage, type: string): string | null =>
  pkg.rels("").find((r) => r.type === type && r.part !== null)?.part ?? null;

function rootOf(pkg: XlsxPackage, part: string | null): XElement | undefined {
  if (part === null) return undefined;
  try {
    return pkg.xml(part)?.doc.root;
  } catch {
    // A property part that does not parse holds no property; readTexts still gives its bytes.
    return undefined;
  }
}

export function readProperties(pkg: XlsxPackage): Map<string, string> {
  const out = new Map<string, string>();
  const core = rootOf(pkg, relPart(pkg, "core-properties"));
  for (const el of core === undefined ? [] : elements(core))
    out.set(`core:${el.local}`, textOf(el));
  const app = rootOf(pkg, relPart(pkg, "extended-properties"));
  for (const el of app === undefined ? [] : elements(app))
    if (elements(el).length === 0) out.set(`app:${el.local}`, textOf(el));
  const custom = rootOf(pkg, relPart(pkg, "custom-properties"));
  for (const p of custom === undefined ? [] : kids(custom, NS.custom, "property"))
    out.set(`custom:${at(p, "name") ?? ""}`, textOf(p));
  return out;
}

function collect(el: XElement, out: string[]): void {
  for (const a of el.attrs) if (a.value !== "") out.push(a.value);
  for (const c of el.children) {
    if (c.kind === "text") {
      if (c.text.trim() !== "") out.push(c.text);
    } else collect(c, out);
  }
}

const utf8 = new TextDecoder("utf-8");

/** Each XML-like part's texts and attribute values; a part that does not parse gives its decoded bytes whole. */
export function readTexts(pkg: XlsxPackage): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const e of pkg.entries) {
    if (!/\.(xml|rels|vml)$/i.test(e.name)) continue;
    const texts: string[] = [];
    try {
      const root = pkg.xml(e.name)?.doc.root;
      if (root !== undefined) collect(root, texts);
    } catch {
      texts.push(utf8.decode(e.data));
    }
    out.set(e.name, texts);
  }
  return out;
}
