// Where a chart goes on its sheet and how large it is: the cells its line names, or for one that names none a block clear
// of what the sheet holds, made larger where its bars' value labels need the room (core/charts/label-room.ts).
import type { SheetChartFact } from "@agentic-office/contracts";
import { formatA1, type Area, type RangeAt } from "@agentic-office/types";
import { labelRoom, readChart, type Frame } from "../charts/index.ts";
import { columnPoints, pagesAcross } from "../printing/index.ts";
import { frameOf } from "../sheet-write/charts.ts";
import type { ChartModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { clearOf } from "./chart-room.ts";

/**
 * Where a chart with no `at` goes, 8 columns by 15 rows: two columns right of the sheet's content, or below it when
 * beside it would print across a page edge and below would not; each moved down past the charts and filled cells it
 * would cover, so it sits clear.
 */
export function placed(model: WorkbookModel, sheet: SheetModel, at: RangeAt | null): Area {
  if (at !== null && (at.top !== at.bottom || at.left !== at.right)) return at;
  const box = (top: number, left: number): Area => ({
    top,
    left,
    bottom: top + 14,
    right: left + 7,
  });
  if (at !== null) return box(at.top, at.left);
  const beside = clearOf(sheet, box(sheet.used?.top ?? 1, (sheet.used?.right ?? 0) + 2));
  const below = clearOf(sheet, box((sheet.used?.bottom ?? 0) + 2, sheet.used?.left ?? 1));
  const one = (a: Area): boolean => pagesAcross(model, sheet, a.left, a.right).length === 1;
  return one(beside) || !one(below) ? beside : below;
}

/** Where an edit's `at` puts a chart: over its cells, or from its one cell at the size the chart has now. */
export function movedTo(model: WorkbookModel, sheet: SheetModel, chart: ChartModel, at: RangeAt): Area {
  const was = chart.at;
  if (was === null || at.top !== at.bottom || at.left !== at.right) return placed(model, sheet, at);
  return {
    top: at.top,
    left: at.left,
    bottom: at.top + was.bottom - was.top,
    right: at.left + was.right - was.left,
  };
}

/** The cells of `at` with rows added under them, or columns at their right, until they are as large as `frame`. */
function grown(sheet: SheetModel, at: Area, frame: Frame): Area {
  const out = { ...at };
  while (frameOf(sheet, out).h < frame.h - 0.01) out.bottom++;
  for (let w = frameOf(sheet, out).w; w < frame.w - 0.01; w += Math.max(columnPoints(sheet, out.right), 1)) out.right++;
  return out;
}

/** What the value labels of the chart in `t`, over `at`, need: other cells, null where none do; undefined where they fit. */
function needOf(sheet: SheetModel, at: Area, t: XmlTokens): Area | null | undefined {
  const needs = labelRoom(t, readChart(t), frameOf(sheet, at))?.needs;
  return needs == null ? needs : grown(sheet, at, needs);
}

/**
 * `at`, for a new chart whose part over some cells is as `xmlOver` gives it, made larger while its value labels print
 * over each other, as a larger chart's other text is larger too, and clear of the rest.
 */
export function roomFor(sheet: SheetModel, at: Area, xmlOver: (at: Area) => string): Area {
  let out = at;
  for (let k = 0; k < 6; k++) {
    const r = tokenizeXml(xmlOver(out));
    const need = r.ok ? needOf(sheet, out, r.tokens) : undefined;
    if (need == null) break;
    out = need;
  }
  return out === at ? at : clearOf(sheet, out);
}

/** The receipt's fact of a chart whose value labels print over each other at the least size: the cells that give them room. */
export function crowdOf(sheet: SheetModel, at: Area, t: XmlTokens): Pick<SheetChartFact, "crowd"> {
  const need = needOf(sheet, at, t);
  return need === undefined ? {} : { crowd: { at: need === null ? null : formatA1(need, null) } };
}
