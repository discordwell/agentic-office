// What a copy to send leaves out of any Office file, a Word file, a workbook and a deck alike: what its properties say of
// who made it, the paths of its pictures, what a server keeps in it, its preview picture and parts that nothing shows.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  elementRange,
  escapeAttribute,
  localName,
  mainDocumentPart,
  packageParts,
  partKey,
  partXml,
  PartPlan,
  relationshipsOf,
  replaceParts,
  spliceXml,
  tagName,
  usedParts,
  type PartEdit,
} from "@agentic-office/service/core";
import { PATH_VALUE, strayData } from "../check/office.ts";
import type { Held } from "../check/types.ts";
import type { Note } from "../types.ts";
import type { CleanCopy } from "./types.ts";

export interface Asked {
  readonly changes: CleanCopy["changes"];
  readonly keep: ReadonlySet<"comments" | "names" | "hidden" | "charts">;
  readonly author: string | null;
  readonly now: Date;
}

/** A copy, and whether the file was signed. */
export interface Cleaned {
  readonly bytes: Uint8Array;
  readonly signed: boolean;
  readonly notes?: readonly Note[];
  /** Of the rows, columns and sheets that did not show, those that went and those that something that shows needs. */
  readonly hidden?: { readonly went: ReadonlySet<Held>; readonly stay: ReadonlySet<Held> };
}

/** Where a workbook fetches its data from, which it does no more by a name alone. */
const SOURCES = /\/(?:connections|xmlMaps)\.xml$/u;
/** The parts that hold what the file shows. */
const CONTENT = /^\/(?:word|xl|ppt)\//u;

export function replaced(doc: OpenDocument, edits: readonly PartEdit[]): OpenDocument {
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(`the copy's parts do not read: ${r.refusal.detail}`);
  return r.doc;
}
export function planned(doc: OpenDocument, plan: (p: PartPlan) => void): OpenDocument {
  const p = new PartPlan(doc);
  plan(p);
  const r = p.build();
  if (!r.ok) throw new Error(`the copy's parts do not read: ${r.refusal.detail}`);
  return r.doc;
}

/** What the properties keep of who made the file, where, and how long it took. */
const OF_THE_MAKER = new Set(["Manager", "Company", "Template", "TotalTime", "HyperlinkBase", "HLinks"]);
/** What a mail program keeps in a file that was sent round, and a server in one that was shared from it. */
const OF_THE_ROUND = /^(?:_(?:Author\w*|AdHocReviewCycleID|EmailSubject|PreviousAdHocReviewCycleID|ReviewingToolsShownOnce|NewReviewCycle|dlc_\w+)|SharedWith(?:Users|Details)|ContentTypeId)$/u;

function propertiesBare(doc: OpenDocument): PartEdit[] {
  return relationshipsOf(doc, null).flatMap((r): PartEdit[] => {
    const kind = /\/(extended|custom)-?[pP]roperties$/u.exec(r.type)?.[1];
    const read = r.part === null || kind === undefined ? undefined : partXml(doc, r.part);
    if (r.part === null || read?.ok !== true) return [];
    const t = read.xml.tokens;
    const nameOf = (el: number): string => decodeAttribute(attributesOf(t, el).find((a) => localName(a.name) === "name")?.raw ?? "");
    const goes = childElements(t, t.root).filter((el) => (kind === "extended" ? OF_THE_MAKER.has(localName(tagName(t, el))) : OF_THE_ROUND.test(nameOf(el))));
    return goes.length === 0 ? [] : [{ part: r.part, text: spliceXml(t.source, goes.map((el) => ({ ...elementRange(t, el), text: "" }))) }];
  });
}

/** A picture's name that is the path it was put in from is its file's name alone. */
function pathsBare(doc: OpenDocument): PartEdit[] {
  return packageParts(doc).flatMap(({ name, xml }): PartEdit[] => {
    if (xml === null || !CONTENT.test(name) || SOURCES.test(name) || name.endsWith(".rels")) return [];
    const text = xml.text.replace(PATH_VALUE, (_, attribute: string, raw: string) => `${attribute}="${escapeAttribute(decodeAttribute(raw).split(/[\\/:]/u).at(-1) ?? "")}"`);
    return text === xml.text ? [] : [{ part: name, text }];
  });
}

/** The file without what its properties, its pictures' names and a server's data say of who made it and where. */
export function namesBare(doc: OpenDocument): OpenDocument {
  const bare = replaced(doc, propertiesBare(doc));
  const renamed = replaced(bare, pathsBare(bare));
  const main = mainDocumentPart(renamed);
  return planned(renamed, (p) => {
    for (const d of strayData(renamed)) if (d.ofServer) p.unrelate(main, d.id);
  });
}

/** The address of a link that nothing goes by any more. */
const isStrayLink = (text: string, name: PartName, r: { readonly id: string; readonly type: string }): boolean => CONTENT.test(name) && /\/(?:hyperlink|image)$/u.test(r.type) && !text.includes(`"${r.id}"`) && !text.includes(`'${r.id}'`);

/** The file's parts that nothing in it shows, its preview picture and its signatures. */
export function withoutStrays(doc: OpenDocument): { readonly doc: OpenDocument; readonly signed: boolean } {
  const used = usedParts(doc);
  const own = relationshipsOf(doc, null);
  const signed = own.some((r) => r.type.endsWith("/digital-signature/origin"));
  const p = new PartPlan(doc);
  for (const r of own) if (/\/(?:metadata\/thumbnail|digital-signature\/origin)$/u.test(r.type)) p.unrelate(null, r.id);
  for (const { name, xml } of packageParts(doc))
    if (!name.endsWith(".rels")) for (const r of relationshipsOf(doc, name)) if (r.part === null ? isStrayLink(xml?.text ?? "", name, r) : !used.has(partKey(r.part))) p.unrelate(name, r.id);
  const made = p.build(true);
  if (!made.ok) throw new Error(`the copy's parts do not read: ${made.refusal.detail}`);
  return { doc: made.doc, signed };
}
