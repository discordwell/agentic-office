// The calculation chain: xl/calcChain.xml keeps its bytes while the set of formula cells and their addresses is
// unchanged. When a formula cell is added, removed or moved, the part goes with its relationship and its
// content-type override, and Excel rebuilds it. The chain is never patched: no source documents its order rule.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  packagePart,
  relationshipsOf,
  relationshipsPartOf,
  type PartEdit,
} from "../opc/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  elementRange,
  spliceXml,
  type XmlTokens,
} from "../xml/index.ts";

export interface ChainDrop {
  readonly part: PartName;
  readonly edits: readonly PartEdit[];
}

/** Every formula cell, by sheet key and address, but for those in a piece of rows that `other` has too. */
function formulaCells(model: WorkbookModel, other: WorkbookModel): Set<string> {
  const out = new Set<string>();
  const shared = new Set(other.sheets.flatMap((s) => s.cells.parts));
  for (const s of model.sheets)
    for (const p of s.cells.parts)
      if (!shared.has(p)) for (const r of p.rowNumbers()) for (const c of p.row(r)) if (c.formula !== null) out.add(`${String(s.key)}!${r},${c.at.col}`);
  return out;
}

function sameSet(a: ReadonlySet<string>, b: ReadonlySet<string>): boolean {
  if (a.size !== b.size) return false;
  for (const k of a) if (!b.has(k)) return false;
  return true;
}

/** The root's children whose attribute `name` reads `value`, removed. */
export function without(t: XmlTokens, name: string, value: (v: string) => boolean): string {
  const gone = childElements(t, t.root).filter((k) =>
    attributesOf(t, k).some((a) => a.name === name && value(decodeAttribute(a.raw))),
  );
  return spliceXml(
    t.source,
    gone.map((k) => ({ ...elementRange(t, k), text: "" })),
  );
}

/** The drop of the calculation chain after a batch, or null when the chain stays or the workbook has none. */
export function chainDrop(
  doc: OpenDocument,
  before: WorkbookModel,
  after: WorkbookModel,
): ChainDrop | null {
  const rel = relationshipsOf(doc, after.part).find((r) => r.type.endsWith("/calcChain"));
  if (rel === undefined || rel.part === null) return null;
  if (sameSet(formulaCells(before, after), formulaCells(after, before))) return null;
  const part = rel.part;
  const edits: PartEdit[] = [];
  const relsName = relationshipsPartOf(after.part);
  const rels = packagePart(doc, relsName)?.xml?.tokens;
  if (rels !== undefined)
    edits.push({ part: relsName, text: without(rels, "Id", (v) => v === rel.id) });
  const types = packagePart(doc, CONTENT_TYPES_PART)?.xml?.tokens;
  const name = part.toLowerCase();
  if (types !== undefined)
    edits.push({
      part: CONTENT_TYPES_PART,
      text: without(types, "PartName", (v) => v.toLowerCase() === name),
    });
  return { part, edits };
}
