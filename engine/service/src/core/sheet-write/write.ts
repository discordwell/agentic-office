// The cell writer: each changed cell's <c> rewritten or placed, every member of a shared group a write reaches
// expanded first, text through the shared-string table, and every other character of each worksheet part kept.
// Parts the batch does not touch are not edited, so they keep their bytes.
import { dynamicMark } from "./dynamic-mark.ts";
import type { OpenDocument } from "@agentic-office/contracts";
import type { CellAt, XfIndex } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { elementOf, sheetXml, type CellModel, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { expandedCell, newCell, rewrittenCell, type CellContent } from "./cell-xml.ts";
import { cellPrefix, placeCells, type Placement } from "./rows.ts";
import { cellKey, groupMembers } from "./shared.ts";
import type { StringTable } from "./strings.ts";

/** One cell's change: a new content, a new xf, or both; undefined keeps that half. */
export interface CellChange {
  readonly at: CellAt;
  readonly content?: CellContent;
  readonly xf?: XfIndex;
}

const SHARED_TEXT = /^<(?:[\w.-]+:)?c\b[^>]*?\st\s*=\s*["']s["']/u;

function placementsOf(
  doc: OpenDocument,
  sheet: SheetModel,
  changes: readonly CellChange[],
  expand: readonly CellModel[],
  strings: StringTable,
): Placement[] {
  const slot = (s: string) => strings.slot(s);
  const prefix = cellPrefix(sheetXml(doc, sheet).xml.round.tokens);
  const out: Placement[] = [];
  const changed = new Map(changes.map((c) => [cellKey(c.at.row, c.at.col), c]));
  for (const m of expand) {
    const key = cellKey(m.at.row, m.at.col);
    const change = changed.get(key);
    if (change?.content !== undefined || m.formula === null) continue;
    const element = expandedCell(elementOf(doc, sheet, m.at) ?? "", m.formula.stored);
    const xf = change?.xf;
    out.push({ at: m.at, text: xf === undefined ? element : rewrittenCell(element, xf, undefined, slot) });
    changed.delete(key);
  }
  for (const c of changed.values()) {
    const element = elementOf(doc, sheet, c.at);
    if (element === undefined) {
      out.push({ at: c.at, text: newCell(c.at, c.xf ?? (0 as XfIndex), c.content ?? { kind: "empty" }, prefix, slot) });
      continue;
    }
    if (c.content !== undefined && SHARED_TEXT.test(element)) strings.release();
    out.push({ at: c.at, text: rewrittenCell(element, c.xf, c.content, slot) });
  }
  return out;
}

/** The worksheet parts with every change placed. The caller adds the string table's and the styles' edits. */
export function writeCells(
  doc: OpenDocument,
  model: WorkbookModel,
  changes: readonly CellChange[],
  strings: StringTable,
): PartEdit[] {
  const mark = changes.some((c) => c.content?.kind === "formula" && c.content.spills !== undefined) ? dynamicMark(doc) : null;
  const marked = (c: CellChange): CellChange =>
    mark !== null && c.content?.kind === "formula" && c.content.spills !== undefined ? { ...c, content: { ...c.content, mark: mark.cm } } : c;
  const edits = [...Map.groupBy(mark === null ? changes : changes.map(marked), (c) => c.at.sheet)].map(([key, list]) => {
    const sheet = model.sheets.find((s) => s.key === key);
    if (sheet?.part == null) throw new RangeError(`sheet ${String(key)} has no part to write`);
    const written = new Set(
      list.filter((c) => c.content !== undefined).map((c) => cellKey(c.at.row, c.at.col)),
    );
    return placeCells(doc, sheet, placementsOf(doc, sheet, list, groupMembers(sheet, written), strings));
  });
  return [...(mark?.edits ?? []), ...edits];
}
