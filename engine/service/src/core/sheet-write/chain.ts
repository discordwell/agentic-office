// The calculation chain: xl/calcChain.xml keeps its bytes while the set of formula cells and their addresses is
// unchanged. When a formula cell is added, removed or moved, the part goes with its relationship and its
// content-type override, and Excel rebuilds it. The chain is never patched: no source documents its order rule.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, SheetKey } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  packagePart,
  relationshipsOf,
  relationshipsPartOf,
  type PartEdit,
} from "../opc/index.ts";
import { cellsOfRows, sameFormulaCells, type CellStore, type WorkbookModel } from "../sml/index.ts";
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

/** Whether the workbooks have their formulas in the same cells of the same sheets. */
function sameCells(a: WorkbookModel, b: WorkbookModel): boolean {
  const none = cellsOfRows(new Map());
  const on = (m: WorkbookModel, key: SheetKey): CellStore => m.sheets.find((s) => s.key === key)?.cells ?? none;
  return [...new Set([...a.sheets, ...b.sheets].map((s) => s.key))].every((key) => sameFormulaCells(on(a, key), on(b, key)));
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
  if (sameCells(before, after)) return null;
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
