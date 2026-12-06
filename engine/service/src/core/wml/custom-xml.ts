// Custom XML data parts (ECMA-376 Part 1, Part 4): each is related from the main part, and its own relationship
// names its properties part with the item's ds:itemID. A part is found by its root's namespace, never by its name,
// since a save may rename it (inference).
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, packagePart, relationshipsOf } from "../opc/index.ts";
import {
  attribute,
  attributesOf,
  childElements,
  decodeAttribute,
  localName,
  namespaceOf,
  tagName,
  textContent,
  TOKEN,
  type XmlTokens,
} from "../xml/index.ts";

export const CUSTOM_XML_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";
export const CUSTOM_XML_PROPS_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps";
export const CUSTOM_XML_PROPS_TYPE =
  "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";
export const DATASTORE_NS = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";

export interface CustomXmlPart {
  readonly part: PartName;
  /** The root element's namespace, "" for none. */
  readonly namespace: string;
  /** The root's local name. */
  readonly root: string;
  readonly tokens: XmlTokens;
}
export interface Entry {
  readonly key: string;
  readonly value: string;
  /** Token index of the entry element. */
  readonly at: number;
}

const endsWith = (type: string, suffix: string): boolean => type.endsWith(suffix);

/** Every custom XML data part the main part relates, in relationship order. */
export function customXmlParts(doc: OpenDocument): CustomXmlPart[] {
  const out: CustomXmlPart[] = [];
  for (const r of relationshipsOf(doc, mainDocumentPart(doc))) {
    if (!endsWith(r.type, "/customXml") || r.part === null) continue;
    const tokens = packagePart(doc, r.part)?.xml?.tokens;
    if (tokens === undefined) continue;
    out.push({
      part: r.part,
      namespace: namespaceOf(tokens, tokens.root),
      root: localName(tagName(tokens, tokens.root)),
      tokens,
    });
  }
  return out;
}

/** The first custom XML data part whose root is in this namespace, or null. */
export function customXmlPartIn(doc: OpenDocument, namespace: string): CustomXmlPart | null {
  return customXmlParts(doc).find((p) => p.namespace === namespace) ?? null;
}

/** The entries of an entries part, in order, or null when the part has another shape. */
export function entriesOf(p: CustomXmlPart): Entry[] | null {
  if (p.root !== "entries") return null;
  const t = p.tokens;
  const out: Entry[] = [];
  for (const c of childElements(t, t.root)) {
    if (localName(tagName(t, c)) !== "entry" || namespaceOf(t, c) !== p.namespace) return null;
    const key = attribute(t, c, "key");
    if (key === undefined) return null;
    const value = t.kind[c] === TOKEN.empty ? "" : textContent(t, c);
    out.push({ key, value, at: c });
  }
  return out;
}

/** The ds:itemID of the properties part a data part's relationship names, or null. */
export function itemIdOf(doc: OpenDocument, part: PartName): string | null {
  const props = relationshipsOf(doc, part).find((r) => endsWith(r.type, "/customXmlProps"));
  const t =
    props?.part === undefined || props.part === null
      ? undefined
      : packagePart(doc, props.part)?.xml?.tokens;
  if (t === undefined) return null;
  const id = attributesOf(t, t.root).find((a) => a.name.endsWith("itemID"));
  return id === undefined ? null : decodeAttribute(id.raw);
}
