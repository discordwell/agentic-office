// After a batch's recalculation: each chart that reads a cell the batch wrote or recalculated has its caches brought
// back to its cells (core/charts/caches.ts), so a viewer that draws a chart from its cache shows the values the cells
// hold now, in the number format they have now. A chart that reads no such cell is not touched, whatever its caches hold.
import type { CellAt, PartName } from "@agentic-office/types";
import { cacheSplices, type Formed } from "../charts/caches.ts";
import { cellsRead } from "../charts/data.ts";
import { joinedGaps } from "../charts/joined-gaps.ts";
import { readChart } from "../charts/read.ts";
import { partXml, replaceParts, type PartEdit } from "../opc/index.ts";
import { isThemed, readCharts } from "../sml/charts.ts";
import { readWorkbook, type ChartModel, type WorkbookModel } from "../sml/index.ts";
import { spliceXml } from "../xml/index.ts";
import type { SheetDraft } from "./types.ts";

export interface CachesDone {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
}

const keyOf = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/** The chart reads a cell `changed` says of: one of its series' names, categories or values. */
function reads(model: WorkbookModel, chart: ChartModel, changed: Formed): boolean {
  const refs = chart.series.flatMap((s) => [s.name, s.categories, s.values]);
  return refs.some((ref) => {
    const r = ref === null ? null : cellsRead(model, ref);
    return r !== null && r.cells.some((c) => changed(r.sheet.key, c.row, c.col));
  });
}

/**
 * The draft with those charts' caches written again; the draft itself when none differs. A string says why not.
 * `formed`: whether a cell took a number format in the batch. `own`: the charts the batch made or changed, whose line is
 * to run across #N/A (core/charts/joined-gaps.ts).
 */
export function refreshCaches(
  draft: SheetDraft,
  changed: readonly CellAt[],
  formed: Formed = () => false,
  own: readonly PartName[] = [],
): CachesDone | string {
  const keys = new Set(changed.map(keyOf));
  const other: Formed = (sheet, row, col) => keys.has(keyOf({ sheet, row, col })) || formed(sheet, row, col);
  return storedAnew(draft, (chart) => reads(draft.model, chart, other), formed, own);
}

/** The draft with the caches of every chart that `takes` brought back to its cells, and `own` as above; a string says why not. */
export function storedAnew(draft: SheetDraft, takes: (chart: ChartModel) => boolean, formed: Formed = () => false, own: readonly PartName[] = []): CachesDone | string {
  const edits: PartEdit[] = [];
  for (const sheet of draft.model.sheets)
    // The model holds no chart of a chart sheet, on which nothing is written: its figures are kept as any chart's.
    for (const chart of sheet.kind === "chartsheet" && sheet.part !== null ? readCharts(draft.doc, sheet.part, isThemed(draft.doc)) : sheet.charts) {
      const [stale, mine] = [takes(chart), own.includes(chart.part)];
      if (!stale && !mine) continue;
      const x = partXml(draft.doc, chart.part);
      if (x === undefined || !x.ok) continue;
      const { tokens } = x.xml;
      const now = readChart(tokens);
      const splices = [...(stale ? cacheSplices(tokens, now, draft.model, formed) : []), ...(mine ? joinedGaps(tokens, now, draft.model) : [])];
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
