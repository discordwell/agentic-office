// Revisions: the object layer's spans, found by the /Prev chain, each with how many objects its sections list in use
// and which signatures' ranges end in it. The count reads the chain again with the same reader.
import type { SignatureModel } from "@agentic-office/contracts";
import { readXref, type ObjectDoc } from "../objects/index.ts";
import type { Revision } from "./model.ts";

export function revisionsOf(doc: ObjectDoc, signatures: readonly SignatureModel[]): Revision[] {
  const chain = readXref(doc.bytes);
  const counts = new Map<number, number>();
  chain.sections.forEach((section, k) => {
    const revision = chain.sectionRevision[k] ?? 0;
    const listed = [...section.entries.values()].filter((e) => e.kind !== "f").length;
    counts.set(revision, (counts.get(revision) ?? 0) + listed);
  });
  return doc.revisions.map((span, i) => ({
    ...span,
    index: i + 1,
    objects: counts.get(i) ?? 0,
    signedBy: signatures.filter((s) => s.covers.revision === i + 1).map((s) => s.key),
  }));
}
