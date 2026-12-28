// The cell writer: each changed cell's <c> rewritten or placed, every member of a shared group a write reaches
// expanded first, text through the shared-string table, and every other character of each worksheet part kept.
// Parts the batch does not touch are not edited, so they keep their bytes.
import { dynamicMark } from "./dynamic-mark.ts";
import type { OpenDocument } from "@agentic-office/contracts";
import type { CellAt, SheetKey, XfIndex } from "@agentic-office/types";
import { partXml, type PartEdit } from "../opc/index.ts";
import type { CellModel, CellStore, WorkbookModel } from "../sml/index.ts";
import { spliceXml } from "../xml/index.ts";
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
  text: string,
  cells: CellStore,
  changes: readonly CellChange[],
  expand: readonly CellModel[],
  strings: StringTable,
  prefix: string,
): Placement[] {
  const slot = (s: string) => strings.slot(s);
  const out: Placement[] = [];
  const changed = new Map(changes.map((c) => [cellKey(c.at.row, c.at.col), c]));
  for (const m of expand) {
    const key = cellKey(m.at.row, m.at.col);
    const change = changed.get(key);
    if (change?.content !== undefined || m.formula === null) continue;
    const src = cells.srcOf(m);
    const element = expandedCell(text.slice(src.start, src.end), m.formula.stored);
    const xf = change?.xf;
    out.push({
      at: m.at,
      src,
      text: xf === undefined ? element : rewrittenCell(element, xf, undefined, slot),
    });
    changed.delete(key);
  }
  for (const c of changed.values()) {
    const had = cells.get(c.at.row, c.at.col);
    if (had === undefined) {
      out.push({
        at: c.at,
        src: null,
        text: newCell(c.at, c.xf ?? (0 as XfIndex), c.content ?? { kind: "empty" }, prefix, slot),
      });
      continue;
    }
    const src = cells.srcOf(had);
    const element = text.slice(src.start, src.end);
    if (c.content !== undefined && SHARED_TEXT.test(element)) strings.release();
    out.push({ at: c.at, src, text: rewrittenCell(element, c.xf, c.content, slot) });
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
  const bySheet = new Map<SheetKey, CellChange[]>();
  const mark = changes.some((c) => c.content?.kind === "formula" && c.content.spills !== undefined) ? dynamicMark(doc) : null;
  const marked = (c: CellChange): CellChange =>
    mark !== null && c.content?.kind === "formula" && c.content.spills !== undefined ? { ...c, content: { ...c.content, mark: mark.cm } } : c;
  // Appended in place: a copy of the list for each change is quadratic in the batch's cells.
  for (const c of mark === null ? changes : changes.map(marked)) {
    const list = bySheet.get(c.at.sheet);
    if (list === undefined) bySheet.set(c.at.sheet, [c]);
    else list.push(c);
  }
  const edits: PartEdit[] = [...(mark?.edits ?? [])];
  for (const [key, list] of bySheet) {
    const sheet = model.sheets.find((s) => s.key === key);
    if (sheet?.part == null) throw new RangeError(`sheet ${String(key)} has no part to write`);
    const read = partXml(doc, sheet.part);
    if (read === undefined || !read.ok) throw new RangeError(`${sheet.part} does not read`);
    const t = read.xml.tokens;
    const written = new Set(
      list.filter((c) => c.content !== undefined).map((c) => cellKey(c.at.row, c.at.col)),
    );
    const placed = placementsOf(
      t.source,
      sheet.cells,
      list,
      groupMembers(sheet, written),
      strings,
      cellPrefix(t),
    );
    edits.push({ part: sheet.part, text: spliceXml(t.source, placeCells(t, placed)) });
  }
  return edits;
}
