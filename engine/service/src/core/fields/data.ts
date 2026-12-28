// The data a field is tied to (w:dataBinding, ECMA-376 17.5.2.6): one element or attribute of a custom XML part, or one
// of the file's own properties, which Word puts into every field tied to it as it opens the file. A path that leads to
// nothing, or a store the file lacks, ties to nothing: Word leaves such a field as it is.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { emptyPropertyPart, packagePart, propertiesPart, rootChildSplice } from "../opc/index.ts";
import { attr, child, customXmlParts, itemIdOf, type Named } from "../wml/index.ts";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  escapeAttribute,
  escapeText,
  localName,
  namespaceOf,
  resolvePrefix,
  tagName,
  textContent,
  TOKEN,
  tokenText,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { endOf, pathOf, rootChildOf, type DataPath } from "./path.ts";

export interface Tie {
  /** The same for every field tied to the same place. */
  readonly key: string;
  readonly part: PartName;
  /** What a person calls the place: "the file's title", "<Tenant> in customXml/item1.xml". */
  readonly name: string;
  /** The file's own property it is, as Word calls it; null for other data. */
  readonly property: string | null;
  /** What it holds, "" for nothing. */
  readonly held: string;
  /** What gives it another value. */
  readonly splices: (value: string) => readonly XmlSplice[];
}

const CORE = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}";
const EXTENDED = "{6668398D-A668-4E3E-A5EB-62B293D839F1}";
const DC = "http://purl.org/dc/elements/1.1/";
const CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
/** The root of each part of the file's own properties, by its store's id. */
const ROOTS: Readonly<Record<string, { readonly ns: string; readonly local: string }>> = {
  [CORE]: { ns: CP, local: "coreProperties" },
  [EXTENDED]: { ns: EP, local: "Properties" },
};
/** The file's properties by their elements: what Word calls each. */
const PROPERTIES: Readonly<Record<string, string>> = {
  [`${DC} title`]: "title",
  [`${DC} subject`]: "subject",
  [`${DC} creator`]: "author",
  [`${CP} keywords`]: "tags",
  [`${DC} description`]: "comments",
  [`${CP} category`]: "category",
  [`${CP} contentStatus`]: "status",
  [`${EP} Company`]: "company",
  [`${EP} Manager`]: "manager",
};

interface Store {
  readonly part: PartName;
  readonly tokens: XmlTokens;
}

const stores = new WeakMap<OpenDocument, ReadonlyMap<string, Store>>();

/** The parts a field may be tied to, by the id that names each, in capitals. */
function storesOf(doc: OpenDocument): ReadonlyMap<string, Store> {
  const had = stores.get(doc);
  if (had !== undefined) return had;
  const own = ([[CORE, "core"], [EXTENDED, "extended"]] as const).flatMap(([id, kind]) => {
    const part = propertiesPart(doc, kind);
    // A file without the part has an empty one, which a write makes (constructs/write-properties.ts).
    const held = packagePart(doc, part);
    const tokens = held === undefined ? emptyPropertyPart(part) : (held.xml?.tokens ?? null);
    return tokens === null ? [] : [[id, { part, tokens }] as const];
  });
  const data = customXmlParts(doc).map(({ part, tokens }, k) => [(itemIdOf(doc, part) ?? `#${k}`).toUpperCase(), { part, tokens }] as const);
  const out = new Map([...data, ...own]);
  stores.set(doc, out);
  return out;
}

const NIL = "http://www.w3.org/2001/XMLSchema-instance";

/** The splices that give an element these words: its tag stays, since it may declare its prefix there and nowhere else. */
function wordsSplices(t: XmlTokens, el: number, value: string): XmlSplice[] {
  const start = t.start[el] ?? 0;
  const tag = tokenText(t, el);
  // xsi:nil says that an element is empty, and none with words may have it.
  const nil = value === "" ? undefined : attributesOf(t, el).find((a) => localName(a.name) === "nil" && resolvePrefix(t, el, a.name.replace(/:.*$/u, "")) === NIL);
  const from = nil === undefined ? 0 : start + t.source.slice(start, nil.valueStart).search(/\s+[^\s=]+\s*=\s*["']$/u);
  const out: XmlSplice[] = nil === undefined ? [] : [{ from, to: nil.valueEnd + 1, text: "" }];
  const text = escapeText(value);
  if (t.kind[el] !== TOKEN.empty) return [...out, { from: t.start[el + 1] ?? 0, to: t.start[t.pair[el] ?? el] ?? 0, text }];
  const close = start + tag.replace(/\s*\/>$/u, "").length;
  return [...out, { from: close, to: start + tag.length, text: `>${text}</${tagName(t, el)}>` }];
}

function tieAt({ part, tokens: t }: Store, id: string, path: DataPath): Tie | null {
  const end = endOf(t, path);
  const own = ROOTS[id];
  if (end === null) {
    // A property nobody has set has no element, and Word makes one.
    const named = own === undefined ? null : rootChildOf(path, own);
    const said = named === null ? undefined : PROPERTIES[`${named.ns} ${named.local}`];
    if (named === null || said === undefined) return null;
    return { key: `${part} ${named.local}`, part, name: `the file's ${said}`, property: said, held: "", splices: (value) => [rootChildSplice(t, named.ns, named.local, value)] };
  }
  const { el, attribute: a } = end;
  const local = localName(tagName(t, el));
  if (a !== null) {
    const quote = t.source[a.valueStart - 1] === "'" ? "'" : '"';
    return {
      key: `${part} ${el}@${a.name}`,
      part,
      name: `"${localName(a.name)}" of <${local}> in ${part.slice(1)}`,
      property: null,
      held: decodeAttribute(a.raw),
      splices: (value) => [{ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, quote) }],
    };
  }
  if (childElements(t, el).length > 0) return null;
  const said = own === undefined ? undefined : PROPERTIES[`${namespaceOf(t, el)} ${local}`];
  return {
    key: said === undefined ? `${part} ${el}` : `${part} ${local}`,
    part,
    name: said === undefined ? `<${local}> in ${part.slice(1)}` : `the file's ${said}`,
    property: said ?? null,
    held: textContent(t, el).replaceAll("_x000d_", "").replace(/\r\n?/gu, "\n"),
    splices: (value) => wordsSplices(t, el, value),
  };
}

/** What a control's w:dataBinding says: the data it is tied to, or the path to it that is not read. */
export interface Binding {
  readonly tie: Tie | null;
  readonly unread: string | null;
}
const UNBOUND: Binding = { tie: null, unread: null };

/** The binding of the control with properties `pr`. */
export function bindingOf(doc: OpenDocument, n: Named, pr: number): Binding {
  const binding = pr < 0 ? -1 : child(n, pr, "w:dataBinding");
  if (binding < 0) return UNBOUND;
  const [id, written] = [(attr(n, binding, "w", "storeItemID") ?? "").toUpperCase(), attr(n, binding, "w", "xpath") ?? ""];
  const maps = attr(n, binding, "w", "prefixMappings") ?? "";
  const spaces = new Map([...maps.matchAll(/xmlns:([\w.-]+)\s*=\s*(?:'([^']*)'|"([^"]*)")/gu)].map((m) => [m[1] ?? "", m[2] ?? m[3] ?? ""] as const));
  const all = storesOf(doc);
  // With no store named, the first the path leads into.
  const among = id === "" ? [...all] : [...all].filter(([x]) => x === id);
  if (among.length === 0 || written.trim() === "") return UNBOUND;
  const path = pathOf(written, spaces);
  if (path === null) return { tie: null, unread: written };
  for (const [x, store] of among) {
    const tie = tieAt(store, x, path);
    if (tie !== null) return { tie, unread: null };
  }
  return UNBOUND;
}
export const tieOf = (doc: OpenDocument, n: Named, pr: number): Tie | null => bindingOf(doc, n, pr).tie;
