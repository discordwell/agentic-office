// The file's own properties Word shows in File > Info: the title, author, last editor, subject, keywords (Word's Tags),
// description (its Comments) and category are the package's core properties, the company and manager extended ones. Each
// part is the one the package's relationship reaches, whatever its name (ECMA-376 Part 2): Word calls them
// docProps/core.xml and docProps/app.xml, .NET's packaging package/services/metadata/core-properties/<id>.psmdcp.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  elementRange,
  escapeText,
  localName,
  namespaceOf,
  tagName,
  textContent,
  tokenizeXml,
  tokenText,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { appendToRoot, XML_DECLARATION } from "./edits.ts";
import { transitionalType } from "./kind.ts";
import { packagePart, partXml, relationshipsOf } from "./package.ts";

const CORE_PROPS_PART = "/docProps/core.xml" as PartName;
const APP_PROPS_PART = "/docProps/app.xml" as PartName;

export const FILE_PROPERTIES = [
  "title",
  "author",
  "lastModifiedBy",
  "company",
  "subject",
  "manager",
  "keywords",
  "description",
  "category",
] as const;
export type FileProperty = (typeof FILE_PROPERTIES)[number];

/** Those a line shows only where the file has words for them, few enough for a line. */
const WHERE_HELD: readonly FileProperty[] = ["keywords", "description", "category"];
const LINE_HOLDS = 300;

const DC = "http://purl.org/dc/elements/1.1/";
const CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const EXT = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

type PropertyKind = "core" | "extended";
/** Each kind's part: how the type of the relationship that reaches it ends, and the name Word gives it. */
const PARTS: Readonly<Record<PropertyKind, { readonly rel: string; readonly usual: PartName }>> = {
  core: { rel: "/metadata/core-properties", usual: CORE_PROPS_PART },
  extended: { rel: "/extended-properties", usual: APP_PROPS_PART },
};

/** The part of the file that holds these properties, or the name Word gives it when the file has none. */
export function propertiesPart(doc: OpenDocument, kind: PropertyKind): PartName {
  const { rel, usual } = PARTS[kind];
  const own = relationshipsOf(doc, null).find(
    (r) => transitionalType(r.type).endsWith(rel) && packagePart(doc, r.part ?? "") !== undefined,
  );
  return own?.part ?? usual;
}

/** Where each property is kept: its part, and its element's namespace (null: its part's root's) and local name. */
const PROPERTY_AT: Readonly<
  Record<
    FileProperty,
    { readonly in: PropertyKind; readonly ns: string | null; readonly local: string }
  >
> = {
  title: { in: "core", ns: DC, local: "title" },
  subject: { in: "core", ns: DC, local: "subject" },
  author: { in: "core", ns: DC, local: "creator" },
  lastModifiedBy: { in: "core", ns: CP, local: "lastModifiedBy" },
  manager: { in: "extended", ns: null, local: "Manager" },
  company: { in: "extended", ns: null, local: "Company" },
  keywords: { in: "core", ns: CP, local: "keywords" },
  description: { in: "core", ns: DC, local: "description" },
  category: { in: "core", ns: CP, local: "category" },
};

/** The part of the file that holds this property. */
export const propertyPart = (doc: OpenDocument, name: FileProperty): PartName =>
  propertiesPart(doc, PROPERTY_AT[name].in);

const childNamed = (t: XmlTokens, ns: string | null, local: string): number | undefined =>
  childElements(t, t.root).find(
    (c) =>
      namespaceOf(t, c) === (ns ?? namespaceOf(t, t.root)) && localName(tagName(t, c)) === local,
  );
const elementOf = (t: XmlTokens, name: FileProperty): number | undefined =>
  childNamed(t, PROPERTY_AT[name].ns, PROPERTY_AT[name].local);

/** A property's text, "" when its part has no element for it or the file has no such part (a write makes it); undefined when the part does not read as XML. */
function textOf(doc: OpenDocument, name: FileProperty): string | undefined {
  const read = partXml(doc, propertyPart(doc, name));
  if (read === undefined) return "";
  if (!read.ok) return undefined;
  const el = elementOf(read.xml.tokens, name);
  return el === undefined ? "" : textContent(read.xml.tokens, el);
}

/** Each property's text on one line, a line break in it a space; absent when its part does not read as XML. */
export function fileProperties(doc: OpenDocument): Partial<Record<FileProperty, string>> {
  const out: Partial<Record<FileProperty, string>> = {};
  for (const name of FILE_PROPERTIES) {
    const text = textOf(doc, name);
    if (text !== undefined) out[name] = text.replace(/\s*[\n\r]+\s*/gu, " ");
  }
  return out;
}

/** The properties a line of the folder shows: no empty one of WHERE_HELD, nor one that is long or of several lines. */
export function shownProperties(doc: OpenDocument): Partial<Record<FileProperty, string>> {
  const out = fileProperties(doc);
  for (const name of WHERE_HELD) {
    const text = (textOf(doc, name) ?? "").trim();
    if (text === "" || text.length > LINE_HOLDS || /[\n\r]/u.test(text)) delete out[name];
  }
  return out;
}

/** The page count the extended properties keep (<Pages>), as the program that last saved the file counted; null if none. */
export function storedPages(doc: OpenDocument): number | null {
  const read = partXml(doc, propertiesPart(doc, "extended"));
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const el = childNamed(t, null, "Pages");
  const n = el === undefined ? NaN : Number(textContent(t, el).trim());
  return Number.isInteger(n) && n > 0 ? n : null;
}

/**
 * A property part as Word and PowerPoint write one that holds no property yet, the relationship type that reaches it
 * and its type.
 */
export const NEW_PROPERTY_PART: Readonly<
  Record<string, { readonly text: string; readonly rel: string; readonly type: string }>
> = {
  [CORE_PROPS_PART]: {
    text: `<cp:coreProperties xmlns:cp="${CP}" xmlns:dc="${DC}" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"></cp:coreProperties>`,
    rel: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
    type: "application/vnd.openxmlformats-package.core-properties+xml",
  },
  [APP_PROPS_PART]: {
    text: `<Properties xmlns="${EXT}" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"></Properties>`,
    rel: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
    type: "application/vnd.openxmlformats-officedocument.extended-properties+xml",
  },
};

/** That empty part as tokens, which a save makes in a file that lacks it; null for another part. */
export function emptyPropertyPart(part: PartName): XmlTokens | null {
  const made = NEW_PROPERTY_PART[part];
  const fresh = made === undefined ? null : tokenizeXml(`${XML_DECLARATION}${made.text}`);
  return fresh?.ok === true ? fresh.tokens : null;
}

/** The splice that gives a property `value`: its element's text replaced, or a new element last in the root. */
export const propertySplice = (t: XmlTokens, name: FileProperty, value: string): XmlSplice =>
  rootChildSplice(t, PROPERTY_AT[name].ns, PROPERTY_AT[name].local, value);

/** The same for the element of this name right under the root; `ns` null: of the root's namespace. */
export function rootChildSplice(t: XmlTokens, space: string | null, local: string, value: string): XmlSplice {
  const ns = space ?? namespaceOf(t, t.root);
  const el = childNamed(t, ns, local);
  if (el !== undefined) {
    // Its own start tag stays: a library may declare the element's prefix there and nowhere else.
    const open = tokenText(t, el).replace(/\s*\/?>$/u, ">");
    return { ...elementRange(t, el), text: `${open}${escapeText(value)}</${tagName(t, el)}>` };
  }
  const declared = attributesOf(t, t.root).find(
    (a) => a.name.startsWith("xmlns:") && decodeAttribute(a.raw) === ns,
  );
  const prefix = declared?.name.slice("xmlns:".length);
  const q = prefix === undefined ? local : `${prefix}:${local}`;
  const open = prefix !== undefined || namespaceOf(t, t.root) === ns ? q : `${q} xmlns="${ns}"`;
  return appendToRoot(t, `<${open}>${escapeText(value)}</${q}>`);
}
