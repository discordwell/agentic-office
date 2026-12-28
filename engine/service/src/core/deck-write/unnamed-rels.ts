// The relationships a write leaves with nothing that names them: each goes with the markup that named it, and with it
// the part it alone reached (parts.ts).
import type { PartName } from "@agentic-office/types";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { partXml, relationshipsOf } from "../opc/index.ts";
import { R } from "../pml/xml.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { PartPlan } from "./parts.ts";

/** Relationship ids the part's markup names, under the prefix it binds to the relationships namespace. */
function namedIds(text: string, rPfx: string | null): Set<string> {
  if (rPfx === null) return new Set();
  const re = new RegExp(
    `\\s${rPfx.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}:[A-Za-z]+="([^"]*)"`,
    "gu",
  );
  return new Set([...text.matchAll(re)].map((m) => m[1] ?? ""));
}

/** Drops each relationship of `part` its markup named before `splices` and does not after. */
export function dropUnnamed(plan: PartPlan, part: PartName, splices: readonly XmlSplice[]): void {
  const t = plan.tokens(part);
  const rPfx = prefixFor(t, R);
  const before = namedIds(t.source, rPfx);
  const after = namedIds(spliceXml(t.source, splices), rPfx);
  const rels = relationshipsOf(plan.doc, part);
  for (const r of rels) {
    if (!before.has(r.id) || after.has(r.id)) continue;
    plan.unrelate(part, r.id);
    // The drawing of a diagram is named by the diagram's data alone, and holds its words too.
    const drawing = r.type.endsWith("/diagramData") && r.part !== null ? drawingOf(plan, r.part) : undefined;
    if (rels.some((x) => x.id === drawing && x.type.endsWith("/diagramDrawing"))) plan.unrelate(part, drawing ?? "");
  }
}

/** The relationship by which a diagram's data names the drawing kept of it. */
function drawingOf(plan: PartPlan, data: PartName): string | undefined {
  const read = partXml(plan.doc, data);
  return read?.ok === true ? /<(?:\w+:)?dataModelExt\b[^>]*\brelId="([^"]*)"/u.exec(read.xml.text)?.[1] : undefined;
}
