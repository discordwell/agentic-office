// The file's own properties Word shows in File > Info that name a work, a person or an organisation: the title,
// author, last editor and subject are the package's core properties (docProps/core.xml), the company and manager
// extended properties (docProps/app.xml).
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
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { appendToRoot, XML_DECLARATION } from "./edits.ts";
import { partXml } from "./package.ts";

export const CORE_PROPS_PART = "/docProps/core.xml" as PartName;
export const APP_PROPS_PART = "/docProps/app.xml" as PartName;

export const FILE_PROPERTIES = [
  "title",
  "author",
  "lastModifiedBy",
  "company",
  "subject",
  "manager",
] as const;
export type FileProperty = (typeof FILE_PROPERTIES)[number];

const DC = "http://purl.org/dc/elements/1.1/";
const CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const EXT = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

/** Where each property is kept: its part, and its element's namespace and local name. */
export const PROPERTY_AT: Readonly<
  Record<FileProperty, { readonly part: PartName; readonly ns: string; readonly local: string }>
> = {
  title: { part: CORE_PROPS_PART, ns: DC, local: "title" },
  subject: { part: CORE_PROPS_PART, ns: DC, local: "subject" },
  author: { part: CORE_PROPS_PART, ns: DC, local: "creator" },
  lastModifiedBy: { part: CORE_PROPS_PART, ns: CP, local: "lastModifiedBy" },
  manager: { part: APP_PROPS_PART, ns: EXT, local: "Manager" },
  company: { part: APP_PROPS_PART, ns: EXT, local: "Company" },
};

const elementOf = (t: XmlTokens, name: FileProperty): number | undefined =>
  childElements(t, t.root).find(
    (c) =>
      namespaceOf(t, c) === PROPERTY_AT[name].ns &&
      localName(tagName(t, c)) === PROPERTY_AT[name].local,
  );

/**
 * Each property's text, "" when its part has no element for it or the file has no such part (a write makes it);
 * absent when its part does not read as XML.
 */
export function fileProperties(doc: OpenDocument): Partial<Record<FileProperty, string>> {
  const out: Partial<Record<FileProperty, string>> = {};
  for (const name of FILE_PROPERTIES) {
    const read = partXml(doc, PROPERTY_AT[name].part);
    if (read === undefined) out[name] = "";
    if (read === undefined || !read.ok) continue;
    const el = elementOf(read.xml.tokens, name);
    out[name] = el === undefined ? "" : textContent(read.xml.tokens, el);
  }
  return out;
}

/** The page count the extended properties keep (<Pages>), as the program that last saved the file counted; null if none. */
export function storedPages(doc: OpenDocument): number | null {
  const read = partXml(doc, APP_PROPS_PART);
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const el = childElements(t, t.root).find(
    (c) => namespaceOf(t, c) === EXT && localName(tagName(t, c)) === "Pages",
  );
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
export function propertySplice(t: XmlTokens, name: FileProperty, value: string): XmlSplice {
  const { ns, local } = PROPERTY_AT[name];
  const el = elementOf(t, name);
  if (el !== undefined) {
    const q = tagName(t, el);
    return { ...elementRange(t, el), text: `<${q}>${escapeText(value)}</${q}>` };
  }
  const declared = attributesOf(t, t.root).find(
    (a) => a.name.startsWith("xmlns:") && decodeAttribute(a.raw) === ns,
  );
  const prefix = declared?.name.slice("xmlns:".length);
  const q = prefix === undefined ? local : `${prefix}:${local}`;
  const open = prefix !== undefined || namespaceOf(t, t.root) === ns ? q : `${q} xmlns="${ns}"`;
  return appendToRoot(t, `<${open}>${escapeText(value)}</${q}>`);
}
