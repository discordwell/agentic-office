// One file read to be joined: its parts by what they are, and its own words for its styles, theme and settings.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { fileProperties, mainDocumentPart, relationshipsOf, type Relationship } from "../opc/index.ts";
import type { GoesOn } from "./goes-on.ts";
import { child, customXmlParts, namedPart, readDocument, related, type Named, type WDoc } from "../wml/index.ts";

/** A file to join: the name its new styles take, and its package. */
export interface JoinFile {
  readonly name: string;
  readonly doc: OpenDocument;
  /** What it goes on with of the file before it; left out, it is a file of its own on a new page. */
  readonly on?: GoesOn;
  /** Its title line stays behind. */
  readonly untitled?: boolean;
}

/** The kinds of part whose elements one part of the joined file holds for every file; people and fonts once each. */
export const LISTED = ["footnotes", "endnotes", "comments", "commentsExtended", "commentsIds", "commentsExtensible", "people", "fontTable"] as const;
export type Listed = (typeof LISTED)[number];

export interface FileRead {
  readonly doc: OpenDocument;
  readonly on: GoesOn;
  readonly gone: ReadonlySet<string>;
  readonly label: string;
  readonly main: PartName;
  readonly n: Named;
  readonly body: number;
  readonly rels: readonly Relationship[];
  readonly wdoc: WDoc;
  readonly settings: Named | null;
  readonly theme: Named | null;
  readonly styles: Named | null;
  readonly numbering: Named | null;
  readonly listed: ReadonlyMap<Listed, { readonly part: PartName; readonly n: Named }>;
  /** Every part whose ids must be the joined file's own: the body, headers, footers, notes, comments and data. */
  readonly held: readonly Named[];
  /** Its title and the other properties a field may show, by the field's name. */
  readonly properties: ReadonlyMap<string, string>;
}

/** The name behind the styles of a file: its own without the extension, short enough to be read in a list of styles. */
export function labelOf(name: string): string {
  const stem = name.replace(/\.\w+$/u, "").trim();
  if (stem.length <= 24) return stem;
  const cut = stem.slice(0, 25);
  const space = cut.lastIndexOf(" ");
  return (space > 11 ? cut.slice(0, space) : cut.slice(0, 24)).trim();
}

const ALONE: GoesOn = { page: false, heads: false, numbers: false };

/** The file read, or why it cannot be. `gone`: the bookmarks, upper case, that went with its title line. */
export function readFile({ name, doc, on = ALONE }: JoinFile, gone: ReadonlySet<string> = new Set()): FileRead | string {
  const main = mainDocumentPart(doc);
  const n = namedPart(doc, main);
  const body = n === null ? -1 : child(n, n.t.root, "w:body");
  if (n === null || body < 0) return "its body could not be read";
  const rels = relationshipsOf(doc, main);
  const named = (kind: Parameters<typeof related>[1]): Named | null => namedPart(doc, related(rels, kind));
  const listed = new Map(
    LISTED.flatMap((k) => {
      const part = related(rels, k);
      const own = namedPart(doc, part);
      return part === null || own === null ? [] : [[k, { part, n: own }] as const];
    }),
  );
  const stories = rels.flatMap((r) => (/\/(?:header|footer)$/u.test(r.type) ? [namedPart(doc, r.part)] : []));
  const data = customXmlParts(doc).flatMap((c) => relationshipsOf(doc, c.part).map((r) => namedPart(doc, r.part)));
  const held = [n, ...stories, ...[...listed.values()].map((x) => x.n), ...data].filter((x) => x !== null);
  const p = fileProperties(doc);
  const properties = new Map([["TITLE", p.title], ["SUBJECT", p.subject], ["AUTHOR", p.author], ["LASTSAVEDBY", p.lastModifiedBy]].map(([k, v]) => [k ?? "", v ?? ""] as const));
  return {
    doc,
    on,
    gone,
    label: labelOf(name),
    main,
    n,
    body,
    rels,
    wdoc: readDocument(doc),
    settings: named("settings"),
    theme: named("theme"),
    styles: named("styles"),
    numbering: named("numbering"),
    listed,
    held,
    properties,
  };
}
