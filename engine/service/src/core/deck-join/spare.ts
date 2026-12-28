// What a part of the deck led to and names no more, as the image of a picture that was taken out: it goes with it.
import type { OpenDocument } from "@agentic-office/contracts";
import { DRAWN } from "../deck-diagrams/index.ts";
import { PartPlan } from "../deck-write/parts.ts";
import { packagePart, packageParts, relationshipsOf } from "../opc/index.ts";

const names = (xml: string, id: string): boolean => xml.includes(`"${id}"`);

/** `was`: the deck before it was written in. */
export function withoutSpares(was: OpenDocument, doc: OpenDocument): { readonly doc: OpenDocument } | { readonly why: string } {
  const plan = new PartPlan(doc);
  let any = false;
  for (const { name, xml } of packageParts(doc)) {
    const before = packagePart(was, name)?.xml?.text;
    if (xml === null || before === undefined || before === xml.text || name.endsWith(".rels")) continue;
    const known = new Set(relationshipsOf(was, name).map((r) => r.id));
    const rels = relationshipsOf(doc, name);
    const gone = rels.filter((r) => known.has(r.id) && names(before, r.id) && !names(xml.text, r.id));
    // The drawing of a diagram is named by the diagram's data alone.
    const drawnBy = (some: typeof rels): Set<string> => new Set(some.flatMap((r) => (r.part === null ? [] : (DRAWN.exec(packagePart(doc, r.part)?.xml?.text ?? "")?.[2] ?? []))));
    const [spare, still] = [drawnBy(gone), drawnBy(rels.filter((r) => !gone.includes(r)))];
    for (const r of [...gone, ...rels.filter((x) => spare.has(x.id) && !still.has(x.id))]) {
      plan.unrelate(name, r.id);
      any = true;
    }
  }
  if (!any) return { doc };
  const built = plan.build();
  return built.ok ? built : { why: built.refusal.detail };
}
