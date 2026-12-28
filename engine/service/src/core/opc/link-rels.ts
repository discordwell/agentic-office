// A link's address is a relationship of its part, which the link's markup names by id, and so is the way to a picture, a
// chart or a header. A write that takes the thing away, or gives a link another address, leaves the old relationship
// with nothing that names it: it goes, and with it each part that only it led to, so the file keeps no address no link
// of it leads to, and no picture and no chart's figures that no page shows.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attributesOf, changedIn, childElements, decodeAttribute, elementRange, spliceXml, type XmlTokens } from "../xml/index.ts";
import { CONTENT_TYPES_PART } from "./content-types.ts";
import { packagePart, packageParts, relationshipsOf } from "./package.ts";
import { partKey, relationshipsPartOf } from "./part-name.ts";
import type { Relationship } from "./relationships.ts";
import { replaceParts, withoutParts } from "./replace.ts";
import { NAMED, usedParts } from "./used-parts.ts";

interface Edit {
  readonly part: PartName;
  readonly text: string;
}

const names = (xml: string, id: string): boolean =>
  xml.includes(`"${id}"`) || xml.includes(`'${id}'`);

/** The part less the children of its root whose attribute `name` is one that `gone` takes. */
function without(t: XmlTokens, name: string, gone: (value: string) => boolean): string {
  const els = childElements(t, t.root).filter((el) =>
    attributesOf(t, el).some((a) => a.name === name && gone(decodeAttribute(a.raw))),
  );
  return spliceXml(t.source, els.map((el) => ({ ...elementRange(t, el), text: "" })));
}

/** The relationships of the part that `was` names and `now` does not, of a link or of a thing its page shows. */
function lostOf(doc: OpenDocument, part: PartName, was: string, now: string): Relationship[] {
  const s = changedIn(was, now);
  // An id that is named no more was named where the two differ, or across an end of that.
  const gone = (id: string): boolean => names(was.slice(Math.max(0, s.from - id.length - 1), s.was + id.length + 1), id) && !names(now, id);
  return relationshipsOf(doc, part).filter(
    (r) => (r.type.endsWith("/hyperlink") || (NAMED.test(r.type) && r.part !== null)) && gone(r.id),
  );
}

/** The parts that `lost` led to and nothing leads to in `doc`, each with what it alone leads to. */
function unreached(doc: OpenDocument, lost: readonly Relationship[]): PartName[] {
  const targets = lost.flatMap((r) => (r.part === null ? [] : [r.part]));
  if (targets.length === 0) return [];
  const used = usedParts(doc);
  const out = new Map<string, PartName>();
  const walk = (part: PartName): void => {
    if (used.has(partKey(part)) || out.has(partKey(part)) || packagePart(doc, part) === undefined) return;
    out.set(partKey(part), part);
    for (const r of relationshipsOf(doc, part)) if (r.part !== null) walk(r.part);
  };
  for (const part of targets) walk(part);
  return [...out.values()];
}

/** `after` without the relationships a write from `before` left unnamed and the parts only they led to, and the parts that changes. */
export function withoutLostLinks(
  before: OpenDocument,
  after: OpenDocument,
): { readonly doc: OpenDocument; readonly parts: PartName[] } {
  const lost = packageParts(after).flatMap((p) => {
    const was = packagePart(before, p.name)?.xml?.text;
    const now = p.xml?.text;
    const rels = was === undefined || now === undefined || was === now ? [] : lostOf(after, p.name, was, now);
    return rels.length === 0 ? [] : [{ part: p.name, rels }];
  });
  const edits = lost.flatMap(({ part, rels }): Edit[] => {
    const name = relationshipsPartOf(part);
    const t = packagePart(after, name)?.xml?.tokens;
    const ids = new Set(rels.map((r) => r.id));
    return t === undefined ? [] : [{ part: name, text: without(t, "Id", (id) => ids.has(id)) }];
  });
  const cut = edits.length === 0 ? null : replaceParts(after, edits);
  if (cut?.ok !== true) return { doc: after, parts: [] };
  const parts = edits.map((e) => e.part);
  const gone = unreached(cut.doc, lost.flatMap((l) => l.rels));
  const types = packagePart(cut.doc, CONTENT_TYPES_PART)?.xml?.tokens;
  if (gone.length === 0 || types === undefined) return { doc: cut.doc, parts };
  const keys = new Set(gone.map(partKey));
  const typed = replaceParts(cut.doc, [{ part: CONTENT_TYPES_PART, text: without(types, "PartName", (name) => keys.has(partKey(name))) }]);
  const rels = gone.map(relationshipsPartOf).filter((name) => packagePart(after, name) !== undefined);
  const left = typed.ok ? withoutParts(typed.doc, [...gone, ...rels]) : typed;
  return left.ok ? { doc: left.doc, parts: [...parts, CONTENT_TYPES_PART, ...gone, ...rels] } : { doc: cut.doc, parts };
}
