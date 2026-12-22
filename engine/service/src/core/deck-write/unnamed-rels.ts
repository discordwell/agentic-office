// The relationships a write leaves with nothing that names them: each goes with the markup that named it, and with it
// the part it alone reached (parts.ts).
import type { PartName } from "@agentic-office/types";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { relationshipsOf } from "../opc/index.ts";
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
  for (const r of relationshipsOf(plan.doc, part))
    if (before.has(r.id) && !after.has(r.id)) plan.unrelate(part, r.id);
}
