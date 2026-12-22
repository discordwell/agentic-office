// After a batch's recalculation: each chart that reads a cell the batch wrote or recalculated has its caches brought
// back to its cells (core/charts/caches.ts), so a viewer that draws a chart from its cache shows the values the cells
// hold now. A chart that reads no such cell is not touched, whatever its caches hold.
import type { CellAt, PartName } from "@agentic-office/types";
import { cacheSplices } from "../charts/caches.ts";
import { refCells } from "../charts/data.ts";
import { readChart } from "../charts/read.ts";
import { partXml, replaceParts, type PartEdit } from "../opc/index.ts";
import { readWorkbook, type ChartModel, type WorkbookModel } from "../sml/index.ts";
import { spliceXml } from "../xml/index.ts";
import type { SheetDraft } from "./types.ts";

export interface CachesDone {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
}

const keyOf = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/** The chart reads one of `changed`: a cell of its series' names, categories or values. */
function reads(model: WorkbookModel, chart: ChartModel, changed: ReadonlySet<string>): boolean {
  const refs = chart.series.flatMap((s) => [s.name, s.categories, s.values]);
  return refs.some((ref) => {
    const r = ref === null ? null : refCells(model, ref);
    return r !== null && r.cells.some((c) => changed.has(keyOf({ sheet: r.sheet.key, ...c })));
  });
}

/**
 * The draft with those charts' caches written again; the draft itself when none differs. A string says why not.
 * `formed`: the cells that took a number format in the batch, by keyOf.
 */
export function refreshCaches(
  draft: SheetDraft,
  changed: readonly CellAt[],
  formed: ReadonlySet<string> = new Set(),
): CachesDone | string {
  if (changed.length === 0) return { book: draft, parts: [] };
  const keys = new Set(changed.map(keyOf));
  const edits: PartEdit[] = [];
  for (const sheet of draft.model.sheets)
    for (const chart of sheet.charts) {
      if (!reads(draft.model, chart, keys)) continue;
      const x = partXml(draft.doc, chart.part);
      if (x === undefined || !x.ok) continue;
      const splices = cacheSplices(x.xml.tokens, readChart(x.xml.tokens), draft.model, (sheet, row, col) =>
        formed.has(keyOf({ sheet, row, col })),
      );
      if (splices.length > 0)
        edits.push({ part: chart.part, text: spliceXml(x.xml.text, splices) });
    }
  if (edits.length === 0) return { book: draft, parts: [] };
  const written = replaceParts(draft.doc, edits);
  if (!written.ok) return `chart caches: ${written.refusal.detail}`;
  const read = readWorkbook(written.doc);
  if (!read.ok) return `reread: ${read.refusal.detail}`;
  return { book: { doc: written.doc, model: read.model }, parts: edits.map((e) => e.part) };
}
