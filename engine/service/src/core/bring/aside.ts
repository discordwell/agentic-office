// A change set aside as a comment that says it (a clash's other side, or a pending change the folder turned into a
// comment): written under the session's author and dated as the save, its words naming the reviewer and the change,
// `Wib Marl suggested: replace "a" with "b"`, so that no reader takes it for words the reviewer wrote. The reviewer's
// own date, which turning the comment back into the change writes it under (take.ts), is kept in a custom XML data
// part of the package (ECMA-376 Part 1, 15.2.4 and 22.5), one entry per comment by its w16cid:durableId, with the
// SHA-256 of the words ao wrote. That entry, not the comment's words, makes a comment a set-aside (CommentInfo.aside): a
// person may write any words; one who edits the set-aside's words or resolves it makes it hers (projection/blocks.ts).
import type { OpenDocument } from "@agentic-office/contracts";
import { HexIds } from "../comments/ids.ts";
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
import {
  ASIDE_NS,
  CUSTOM_XML_PROPS_REL,
  CUSTOM_XML_PROPS_TYPE,
  CUSTOM_XML_REL,
  customXmlPartIn,
  DATASTORE_NS,
  entriesOf,
  wordsDigest,
} from "../wml/index.ts";
import { elementRange, escapeAttribute, escapeText, spliceXml, tagName } from "../xml/index.ts";

/** A change a comment says: words it deletes and types, and for an insertion alone the words it goes after or before. */
export interface Said {
  readonly deleted: string;
  readonly inserted: string;
  readonly beside?: { readonly words: string; readonly before: boolean };
}

/** The words of a set-aside change's comment; `against`: whose change of the same words it clashes with, where one does. */
export function asideText(reviewer: string, s: Said, against?: string): string {
  const what =
    s.deleted === ""
      ? `insert "${s.inserted}" ${s.beside?.before === true ? "before" : "after"} "${s.beside?.words ?? ""}"`
      : s.inserted === ""
        ? `delete "${s.deleted}"`
        : `replace "${s.deleted}" with "${s.inserted}"`;
  const clash = against === undefined ? "" : `. This clashes with ${against}'s change of the same words.`;
  return `${reviewer} suggested: ${what}${clash}`;
}

/** A set-aside comment's words with no word of the clash, as a comment of a bring before said them too. */
export const withoutClash = (text: string): string =>
  text.replace(/^([\s\S]*")\. This clashes with [\s\S]+'s change of the same words\.$/u, "$1");

/** What a comment's words say, from the verb on: replace, delete or insert. */
function saidOf(text: string): Said | null {
  const rx = /^replace "([\s\S]+)" with "([\s\S]+)"$/u.exec(text);
  if (rx !== null) return { deleted: rx[1] ?? "", inserted: rx[2] ?? "" };
  const ix = /^insert "([\s\S]+)" (after|before) "([\s\S]+)"$/u.exec(text);
  if (ix !== null)
    return {
      deleted: "",
      inserted: ix[1] ?? "",
      beside: { words: ix[3] ?? "", before: ix[2] === "before" },
    };
  const dx = /^delete "([\s\S]+)"$/u.exec(text);
  return dx === null ? null : { deleted: dx[1] ?? "", inserted: "" };
}

const SUGGESTED = " suggested: ";

/**
 * Each reading of a set-aside comment's words as asideText writes them, the reviewer and the change: one for each
 * " suggested: " in them after which they say a change, as a reviewer's name can hold those words too.
 */
export function readAsides(text: string): { readonly reviewer: string; readonly said: Said }[] {
  const out: { readonly reviewer: string; readonly said: Said }[] = [];
  for (let k = text.indexOf(SUGGESTED); k >= 0; k = text.indexOf(SUGGESTED, k + 1)) {
    const said = k === 0 ? null : saidOf(withoutClash(text.slice(k + SUGGESTED.length)));
    if (said !== null) out.push({ reviewer: text.slice(0, k), said });
  }
  return out;
}

/**
 * The change a set-aside comment's words say and the reviewer they name; null when they say none, as asideText does.
 * `reviewer`: the name its entry keeps (AsideEntry.reviewer), which decides between readings; null: the first.
 */
export function readAside(
  text: string,
  reviewer: string | null,
): { readonly reviewer: string; readonly said: Said } | null {
  const all = readAsides(text);
  return (reviewer === null ? all[0] : all.find((r) => r.reviewer === reviewer)) ?? null;
}

/** Whose and when a set-aside change's comment is: the session's author, and the save's date. */
export interface Stamp {
  readonly author: string;
  readonly date: string;
}

/**
 * A set-aside change's own date and reviewer and its comment's words as ao wrote them, by that comment's durableId, and
 * the paraId of its last paragraph, by which it is found when another tool drops the comments' durableIds.
 */
export interface AsideDate {
  readonly durableId: string;
  readonly paraId: string;
  readonly date: string;
  readonly reviewer: string;
  readonly words: string;
}

const entryXml = (prefix: string, a: AsideDate): string => {
  const el = prefix === "" ? "entry" : `${prefix}:entry`;
  const key = escapeAttribute(a.durableId.toUpperCase(), '"');
  const [para, by] = [escapeAttribute(a.paraId.toUpperCase(), '"'), escapeAttribute(a.reviewer, '"')];
  const digest = wordsDigest(a.words);
  return `<${el} key="${key}" para="${para}" sha256="${digest}" reviewer="${by}">${escapeText(a.date)}</${el}>`;
};

/** A GUID hashed from `seed`, so the same seed names the same data store item. */
function guid(seed: string): string {
  const h = new HexIds(new Set(), 0xffffffff);
  const [a, b, c, d] = [0, 1, 2, 3].map((k) => h.next(`${seed}:${k}`));
  const x = `${a}${b}${c}${d}`;
  return `{${x.slice(0, 8)}-${x.slice(8, 12)}-${x.slice(12, 16)}-${x.slice(16, 20)}-${x.slice(20, 32)}}`;
}

/** The part edits that keep `put`: the part edited, or made. */
function asideEdits(doc: OpenDocument, put: readonly AsideDate[]): PartText[] {
  const gone = new Set(put.map((a) => a.durableId.toUpperCase()));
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

/** The document keeping `put`, or why it would not read as a Word file. */
export function withAside(doc: OpenDocument, put: readonly AsideDate[]): OpenDocument | string {
  const edits = asideEdits(doc, put);
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  return r.ok ? r.doc : "the file would not read as a Word file";
}
