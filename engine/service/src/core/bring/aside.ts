// A change set aside as a comment that says it (a clash's other side, or a pending change the folder turned into a
// comment): written under the session's author and dated as the save, its words naming the reviewer and the change,
// `Wib Marl suggested: replace "a" with "b"`, so that no reader takes it for words the reviewer wrote. The reviewer's
// own date, which turning the comment back into the change writes it under (take.ts), is kept in a custom XML data
// part of the package (ECMA-376 Part 1, 15.2.4 and 22.5), one entry per comment by its w16cid:durableId. A comment
// ao wrote before this form, `Replace "a" with "b"` under the reviewer's own name and date, still reads.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  appendToRoot,
  CONTENT_TYPES_PART,
  freeName,
  mainDocumentPart,
  packagePart,
  registryEdits,
  replaceParts,
  XML_DECLARATION,
  type PartText,
} from "../opc/index.ts";
import { guid } from "../constructs/write-entries.ts";
import {
  CUSTOM_XML_PROPS_REL,
  CUSTOM_XML_PROPS_TYPE,
  CUSTOM_XML_REL,
  customXmlPartIn,
  DATASTORE_NS,
  entriesOf,
} from "../wml/index.ts";
import { elementRange, escapeAttribute, escapeText, spliceXml, tagName } from "../xml/index.ts";

/** The namespace of the part that keeps each set-aside change's own date. */
export const ASIDE_NS = "https://github.com/discordwell/agentic-office/set-aside";

/** A change a comment says: words it deletes and types, and for an insertion alone the words it goes after or before. */
export interface Said {
  readonly deleted: string;
  readonly inserted: string;
  readonly beside?: { readonly words: string; readonly before: boolean };
}

/** The words of a set-aside change's comment. */
export function asideText(reviewer: string, s: Said): string {
  const what =
    s.deleted === ""
      ? `insert "${s.inserted}" ${s.beside?.before === true ? "before" : "after"} "${s.beside?.words ?? ""}"`
      : s.inserted === ""
        ? `delete "${s.deleted}"`
        : `replace "${s.deleted}" with "${s.inserted}"`;
  return `${reviewer} suggested: ${what}`;
}

/** What a comment's words say, from the verb on: replace, delete or insert, in either case. */
function saidOf(text: string, cap: boolean): Said | null {
  const [r, i, d] = cap ? ["Replace", "Insert", "Delete"] : ["replace", "insert", "delete"];
  const rx = new RegExp(`^${r} "([\\s\\S]+)" with "([\\s\\S]+)"$`, "u").exec(text);
  if (rx !== null) return { deleted: rx[1] ?? "", inserted: rx[2] ?? "" };
  const ix = new RegExp(`^${i} "([\\s\\S]+)" (after|before) "([\\s\\S]+)"$`, "u").exec(text);
  if (ix !== null)
    return {
      deleted: "",
      inserted: ix[1] ?? "",
      beside: { words: ix[3] ?? "", before: ix[2] === "before" },
    };
  const dx = new RegExp(`^${d} "([\\s\\S]+)"$`, "u").exec(text);
  return dx === null ? null : { deleted: dx[1] ?? "", inserted: "" };
}

/**
 * The change a comment's words say and whose it is: the reviewer the words name, or null for the older form whose
 * reviewer is the comment's own author. null when the words say no change.
 */
export function readAside(text: string): { readonly reviewer: string | null; readonly said: Said } | null {
  const named = /^(.+?) suggested: ([\s\S]+)$/u.exec(text);
  const said = named === null ? null : saidOf(named[2] ?? "", false);
  if (named !== null && said !== null) return { reviewer: named[1] ?? "", said };
  const old = saidOf(text, true);
  return old === null ? null : { reviewer: null, said: old };
}

/** Whose and when a set-aside change's comment is: the session's author, and the save's date. */
export interface Stamp {
  readonly author: string;
  readonly date: string;
}

/** A set-aside change's own date, by its comment's durableId. */
export interface AsideDate {
  readonly durableId: string;
  readonly date: string;
}

/** Each set-aside change's own date the package keeps, by its comment's durableId in upper case. */
export function asideDates(doc: OpenDocument): ReadonlyMap<string, string> {
  const part = customXmlPartIn(doc, ASIDE_NS);
  const entries = part === null ? null : entriesOf(part);
  return new Map((entries ?? []).map((e) => [e.key.toUpperCase(), e.value] as const));
}

const entryXml = (prefix: string, a: AsideDate): string => {
  const el = prefix === "" ? "entry" : `${prefix}:entry`;
  return `<${el} key="${escapeAttribute(a.durableId.toUpperCase(), '"')}">${escapeText(a.date)}</${el}>`;
};

/** The part edits that keep `put` and drop the entries of the durableIds `drop`: the part edited, or made. */
function asideEdits(doc: OpenDocument, put: readonly AsideDate[], drop: readonly string[]): PartText[] {
  const gone = new Set([...drop, ...put.map((a) => a.durableId)].map((d) => d.toUpperCase()));
  const part = customXmlPartIn(doc, ASIDE_NS);
  const entries = part === null ? [] : entriesOf(part);
  if (entries === null) return [];
  if (part !== null) {
    const t = part.tokens;
    const tag = tagName(t, t.root);
    const prefix = tag.includes(":") ? (tag.split(":")[0] ?? "") : "";
    const splices = entries
      .filter((e) => gone.has(e.key.toUpperCase()))
      .map((e) => ({ ...elementRange(t, e.at), text: "" }));
    if (put.length > 0) splices.push(appendToRoot(t, put.map((a) => entryXml(prefix, a)).join("")));
    return splices.length === 0 ? [] : [{ part: part.part, text: spliceXml(t.source, splices) }];
  }
  if (put.length === 0) return [];
  const item = freeName(doc, "/customXml/", "item", true);
  const props = freeName(doc, "/customXml/", "itemProps", true);
  const id = guid(`aside:${put.map((a) => a.durableId).join(":")}`);
  const types = packagePart(doc, CONTENT_TYPES_PART)?.xml?.text ?? "";
  const xmlDefault = /<(?:\w+:)?Default\b[^>]*\bExtension\s*=\s*["']xml["']/iu.test(types);
  const registry = registryEdits(doc, [
    {
      source: mainDocumentPart(doc),
      fresh: [{ name: item, rel: CUSTOM_XML_REL, type: xmlDefault ? null : "application/xml" }],
    },
    { source: item, fresh: [{ name: props, rel: CUSTOM_XML_PROPS_REL, type: CUSTOM_XML_PROPS_TYPE }] },
  ]);
  return [
    {
      part: item,
      text: `${XML_DECLARATION}<entries xmlns="${ASIDE_NS}">${put.map((a) => entryXml("", a)).join("")}</entries>`,
    },
    {
      part: props,
      text: `${XML_DECLARATION}<ds:datastoreItem ds:itemID="${id}" xmlns:ds="${DATASTORE_NS}"><ds:schemaRefs/></ds:datastoreItem>`,
    },
    ...registry.edits,
  ];
}

/** The document keeping `put` and without the entries of `drop`, or why it would not read as a Word file. */
export function withAside(
  doc: OpenDocument,
  put: readonly AsideDate[],
  drop: readonly string[] = [],
): OpenDocument | string {
  const edits = asideEdits(doc, put, drop);
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  return r.ok ? r.doc : "the file would not read as a Word file";
}
