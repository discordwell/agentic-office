// The look a new worksheet chart takes from a chart the workbook holds: the nearest on its own sheet, else the nearest
// on the sheet nearest in tab order. It takes what that chart states of its texts, axes, gridlines, data labels, legend
// and series' colours (charts/taken-look.ts); a workbook with none keeps the new chart's own.
import type { Area } from "@agentic-office/types";
import { paletteOf, readChart, takenLook, type TakenLook } from "../charts/index.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";

/** How far a chart's anchor lies from `at`, in rows and columns; one with no cell anchor is furthest. */
const apart = (a: Area | null, at: Area): number =>
  a === null ? Number.MAX_SAFE_INTEGER : Math.abs(a.top - at.top) + Math.abs(a.left - at.left);

export function likeChart(
  plan: PartPlan,
  model: WorkbookModel,
  sheet: SheetModel,
  at: Area,
): TakenLook | null {
  const k = model.sheets.indexOf(sheet);
  const near = model.sheets
    .flatMap((s, i) => s.charts.map((c) => ({ c, tabs: Math.abs(i - k), cells: apart(c.at, at) })))
    .toSorted((a, b) => a.tabs - b.tabs || a.cells - b.cells);
  for (const { c } of near) {
    try {
      const t = plan.tokens(c.part);
      const read = readChart(t);
      if (!read.ex && read.plots.length > 0) return takenLook(t, read, paletteOf(plan.doc, c.part, t));
    } catch {
      continue;
    }
  }
  return null;
}
