// The data that a content control shows (w:dataBinding, ECMA-376 Part 1 17.5.2.6): an element or an attribute of a
// custom XML part, or a property of the file. Word fills the control from it on opening, so a value goes there too.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, propertiesPart } from "../opc/index.ts";
import { attr, child, customXmlParts, itemIdOf, type ControlProps, type Named } from "../wml/index.ts";
import { attributesOf, childElements, elementRange, escapeAttribute, escapeText, isElement, localName, namespaceOf, tagName, tokenText, type XmlSplice, type XmlTokens } from "../xml/index.ts";

export interface Binding {
  readonly store: string;
  readonly path: string;
  readonly prefixes: ReadonlyMap<string, string>;
}

export function bindingOf(n: Named, props: ControlProps): Binding | null {
  const at = props.pr < 0 ? -1 : child(n, props.pr, "w:dataBinding");
  if (at < 0) return null;
  const maps = attr(n, at, "w", "prefixMappings") ?? "";
  const prefixes = new Map([...maps.matchAll(/xmlns:([\w.-]+)=(?:'([^']*)'|"([^"]*)")/gu)].map((m) => [m[1] ?? "", m[2] ?? m[3] ?? ""] as const));
  return { store: (attr(n, at, "w", "storeItemID") ?? "").toUpperCase(), path: attr(n, at, "w", "xpath") ?? "", prefixes };
}

/** What two controls that show the same data have in common. */
export const bindingKey = (b: Binding): string => `${b.store} ${b.path}`;

const STEP = /^(@)?(?:([\w.-]+):)?([\w.-]+)(?:\[(\d+)\])?$/u;

/** The element a path leads to, and the attribute of it where it names one; null for a path of another kind. */
function nodeAt(t: XmlTokens, { path, prefixes }: Binding): { readonly el: number; readonly attribute: string | null } | null {
  let el = -1;
  // "//n:client": the first of that name, wherever it stands.
  const anywhere = path.startsWith("//");
  for (const [k, step] of path.replace(/^\/\/?/u, "").split("/").entries()) {
    const [, at, prefix, name = "", nth = "1"] = STEP.exec(step) ?? [];
    if (name === "") return null;
    if (at !== undefined) return el < 0 ? null : { el, attribute: name };
    const uri = prefix === undefined ? "" : (prefixes.get(prefix) ?? "");
    const among = k > 0 ? childElements(t, el) : anywhere ? Array.from({ length: t.count }, (_, i) => i).filter((i) => isElement(t, i)) : [t.root];
    const next = among.filter((c) => localName(tagName(t, c)) === name && namespaceOf(t, c) === uri)[Number(nth) - 1];
    if (next === undefined) return null;
    el = next;
  }
  return el < 0 ? null : { el, attribute: null };
}

/** The splice that gives the data `value`, with its part; null where the file has no such data. */
export function boundSplice(doc: OpenDocument, b: Binding, value: string): { readonly part: PartName; readonly splice: XmlSplice } | null {
  const stores = customXmlParts(doc);
  const own = stores.filter((c) => b.store !== "" && itemIdOf(doc, c.part)?.toUpperCase() === b.store);
  const parts = [...(own.length > 0 ? own : stores).map((c) => c.part), propertiesPart(doc, "core"), propertiesPart(doc, "extended")];
  for (const part of parts) {
    const read = partXml(doc, part);
    const t = read?.ok === true ? read.xml.tokens : null;
    const node = t === null ? null : nodeAt(t, b);
    if (t === null || node === null) continue;
    if (node.attribute !== null) {
      const a = attributesOf(t, node.el).find((x) => localName(x.name) === node.attribute);
      return a === undefined ? null : { part, splice: { from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, t.source[a.valueStart - 1] === "'" ? "'" : '"') } };
    }
    if (childElements(t, node.el).length > 0) return null;
    const open = tokenText(t, node.el).replace(/\s*\/?>$/u, ">");
    return { part, splice: { ...elementRange(t, node.el), text: `${open}${escapeText(value)}</${tagName(t, node.el)}>` } };
  }
  return null;
}
