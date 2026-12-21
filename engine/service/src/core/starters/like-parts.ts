// The parts of the other file that a file made like it keeps (like.ts): what Word finds by kind and that holds a look,
// and what the new file's own markup names, its headers' and footers' parts. The rest goes, with its relationship and
// its content type: the body's pictures, charts and their workbooks, its links, the other sections' headers, the
// comments, the list of people who wrote or reviewed the file, the data behind its cover page and its sources, the
// template's place on its writer's disk, the preview picture and the signatures.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { counter } from "../anchors/counter.ts";
import { mintInitialAnchors } from "../anchors/index.ts";
import { PartPlan } from "../deck-write/parts.ts";
import {
  mainDocumentPart,
  partXml,
  relationshipsOf,
  type PackageResult,
  type Relationship,
} from "../opc/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { acceptRevisions } from "../revisions/write/index.ts";
import { attributesOf, decodeAttribute } from "../xml/index.ts";

/** The kinds the main part's markup never names, that give the look or what a control of a header asks for. */
const LOOK =
  /\/(?:styles|stylesWithEffects|numbering|settings|webSettings|fontTable|theme|footnotes|endnotes|glossaryDocument)$/u;
/** The file's preview picture and its signatures, which are of the old file. */
const OF_THE_OLD_FILE = /\/(?:metadata\/thumbnail|digital-signature\/origin)$/u;

const textOf = (doc: OpenDocument, part: PartName | null): string => {
  const read = part === null ? undefined : partXml(doc, part);
  return read?.ok === true ? read.xml.text : "";
};

/** Every value an attribute of the part has: the relationship ids it names are among them. */
function valuesIn(doc: OpenDocument, part: PartName): ReadonlySet<string> {
  const read = partXml(doc, part);
  if (read?.ok !== true) return new Set();
  const t = read.xml.tokens;
  const values = Array.from({ length: t.count }, (_, i) => attributesOf(t, i));
  return new Set(values.flatMap((of) => of.map((a) => decodeAttribute(a.raw))));
}

/** Whether a control of a header or footer that stays shows this custom XML item, by the id its properties give it. */
function shownItem(doc: OpenDocument, item: Relationship, stories: readonly string[]): boolean {
  if (item.part === null || !item.type.endsWith("/customXml")) return false;
  const ids = relationshipsOf(doc, item.part).flatMap(
    (r) => /\bitemID="([^"]+)"/u.exec(textOf(doc, r.part))?.[1] ?? [],
  );
  return ids.some((id) => stories.some((text) => text.includes(id)));
}

/** The file with the tracked changes of its headers and footers accepted, so none names who made it and when. */
export function settled(doc: OpenDocument): OpenDocument {
  const keys = revisionsOf(doc).entries.flatMap((e) => (e.shape === null ? [e.key] : []));
  if (keys.length === 0) return doc;
  return acceptRevisions({ doc, anchors: mintInitialAnchors(doc, counter()) }, keys).doc;
}

/** The file without the parts and links that are not of its look. */
export function onlyLook(doc: OpenDocument): PackageResult {
  const main = mainDocumentPart(doc);
  const plan = new PartPlan(doc);
  const named = valuesIn(doc, main);
  const own = relationshipsOf(doc, main);
  const stories = own.filter((r) => named.has(r.id)).map((r) => textOf(doc, r.part));
  for (const r of own)
    if (!named.has(r.id) && !LOOK.test(r.type) && !shownItem(doc, r, stories))
      plan.unrelate(main, r.id);
  for (const settings of own.filter((r) => r.part !== null && r.type.endsWith("/settings"))) {
    const kept = valuesIn(doc, settings.part ?? main);
    for (const r of relationshipsOf(doc, settings.part))
      if (!kept.has(r.id)) plan.unrelate(settings.part, r.id);
  }
  for (const r of relationshipsOf(doc, null))
    if (OF_THE_OLD_FILE.test(r.type)) plan.unrelate(null, r.id);
  return plan.build(true);
}
