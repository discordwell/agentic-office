// A line over #N/A, which a formula gives where there is no figure to draw. Excel runs the line across such a point
// whatever its chart says of empty cells; LibreOffice 24.2 lets it fall to 0 unless the chart joins its empty cells by a
// line. A chart that says so is drawn alike by both, and where none of its cells is empty it says nothing else.
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { CHART } from "../sml/strict.ts";
import { attr, bool, descendants, kid } from "../sml/xml.ts";
import { elementRange, tagName } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { refCells } from "./data.ts";
import type { ChartRead } from "./model.ts";

/** The namespace of Excel's "Show #N/A as an empty cell", under which joining them would change its drawing. */
const NA_AS_EMPTY = "http://schemas.microsoft.com/office/drawing/2017/03/chart";

const isGap = (c: CellModel | undefined): boolean => c?.cached?.kind === "error" && c.cached.e === "#N/A";
const isEmpty = (c: CellModel | undefined): boolean => c === undefined || c.input.kind === "empty";

/** The splice that joins the empty cells of a line chart that reads #N/A and no empty cell; none for another chart. */
export function joinedGaps(t: XmlTokens, read: ChartRead, book: WorkbookModel): XmlSplice[] {
  const chart = read.ex ? undefined : kid(t, t.root, "chart", CHART);
  const blanks = chart === undefined ? undefined : kid(t, chart, "dispBlanksAs", CHART);
  if (blanks === undefined || attr(t, blanks, "val") !== "gap") return [];
  if (descendants(t, t.root, "dispNaAsBlank", NA_AS_EMPTY).some((el) => bool(attr(t, el, "val"), true))) return [];
  const lines = read.plots.map((p) => p.local === "lineChart" && p.stack === null);
  if (read.plots.some((p, i) => lines[i] !== true && p.local !== "barChart")) return [];
  const cells = read.series.flatMap((s) => {
    const r = lines[s.plot] !== true || s.values.ref === null ? null : refCells(book, s.values.ref);
    return r === null ? [] : r.cells.map((c) => r.sheet.cells.get(c.row, c.col));
  });
  return cells.some(isGap) && !cells.some(isEmpty) ? [{ ...elementRange(t, blanks), text: `<${tagName(t, blanks)} val="span"/>` }] : [];
}
