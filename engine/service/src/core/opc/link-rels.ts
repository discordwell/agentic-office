// A link's address is a relationship of its part, which the link's markup names by id. A write that takes the link away,
// or gives it another address, leaves the old relationship with nothing that names it: it goes, so the file keeps no
// address no link of it leads to.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attributesOf, childElements, elementRange, spliceXml } from "../xml/index.ts";
import { packagePart, packageParts, relationshipsOf } from "./package.ts";
import { relationshipsPartOf } from "./part-name.ts";
import { replaceParts } from "./replace.ts";

const names = (xml: string, id: string): boolean =>
  xml.includes(`"${id}"`) || xml.includes(`'${id}'`);

/** The part's relationships without the links that `was` names and `now` does not; null where all stay. */
function withoutLost(
  doc: OpenDocument,
  part: PartName,
  was: string,
  now: string,
): { readonly part: PartName; readonly text: string } | null {
  const lost = new Set(
    relationshipsOf(doc, part)
      .filter((r) => r.type.endsWith("/hyperlink") && names(was, r.id) && !names(now, r.id))
      .map((r) => r.id),
  );
  const rels = relationshipsPartOf(part);
  const t = packagePart(doc, rels)?.xml?.tokens;
  if (lost.size === 0 || t === undefined) return null;
  const gone = childElements(t, t.root).filter((el) =>
    attributesOf(t, el).some((a) => a.name === "Id" && lost.has(a.raw)),
  );
  return {
    part: rels,
    text: spliceXml(
      t.source,
      gone.map((el) => ({ ...elementRange(t, el), text: "" })),
    ),
  };
}

/** `after` without the link relationships a write from `before` left unnamed, and the parts that changes. */
export function withoutLostLinks(
  before: OpenDocument,
  after: OpenDocument,
): { readonly doc: OpenDocument; readonly parts: PartName[] } {
  const edits = packageParts(after).flatMap((p) => {
    const was = packagePart(before, p.name)?.xml?.text;
    const now = p.xml?.text;
    if (was === undefined || now === undefined || was === now) return [];
    const e = withoutLost(after, p.name, was, now);
    return e === null ? [] : [e];
  });
  const r = edits.length === 0 ? null : replaceParts(after, edits);
  return r?.ok === true
    ? { doc: r.doc, parts: edits.map((e) => e.part) }
    : { doc: after, parts: [] };
}
