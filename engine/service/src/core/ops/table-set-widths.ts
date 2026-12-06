// An existing table's column widths: each grid column in points, or kept, written as one change of its w:tblGrid
// (Word's w:tblGridChange) and of each cell whose w:tcW then differs (w:tcPrChange), and its w:tblW when that is a
// fixed width, so widening a table's columns needs no delete and rebuild of the table.
import type { RefusalReason } from "@agentic-office/contracts";
import type { SetTable } from "@agentic-office/types";
import { wAt } from "../revisions/write/xml.ts";
import {
  attr,
  cellWidth,
  child,
  gridWidths,
  rowWidth,
  type Named,
  type WTable,
} from "../wml/index.ts";
import { shares } from "./table-fit.ts";
import { gridMarkup, spanProps, widthMarkup } from "./table-props.ts";
import { spanOf, type Span } from "./table-guard.ts";
import { found, refuse, type Found } from "./targets.ts";

/** What a table's new widths change: its grid's children, each cell's new properties, and its w:tblW. */
export interface WidthsPlan {
  readonly grid: string | null;
  readonly cells: readonly { readonly cell: number; readonly tcPr: string }[];
  /** The new w:tblW, when the table has a fixed one; null leaves it. */
  readonly tblW: string | null;
  /** The elements the change writes, for the pending-change check. */
  readonly spans: readonly Span[];
}

const NONE: WidthsPlan = { grid: null, cells: [], tblW: null, spans: [] };
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

const issue = (index: number, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `formats[${index}].widths`, problem, expected, didYouMean: null }],
});

/** Each cell's properties when its width changes: the grid widths it covers, as a pct row's share of its sum in pct. */
function cellChanges(n: Named, table: WTable, grid: readonly number[]): WidthsPlan["cells"] {
  return table.rows.flatMap((row) => {
    let column = 0;
    const covered = row.cells.map((c) => {
      const w = sum(grid.slice(column, column + c.span));
      column += c.span;
      return w;
    });
    const unit = rowWidth(
      n,
      row.cells.map((c) => c.at),
    );
    const pct = unit?.unit === "pct";
    const widths = pct ? shares(covered, unit.value) : covered;
    return row.cells.flatMap((c, k) => {
      const value = widths[k] ?? 0;
      const kind = pct ? "pct" : "dxa";
      const was = cellWidth(n, c.at);
      if (was?.unit === kind && was.value === value) return [];
      const tcW = widthMarkup(n, c.at, kind, value);
      return [{ cell: c.at, tcPr: spanProps(n, c.at, c.span, 0, tcW) }];
    });
  });
}

/** The change `op.widths` asks of `table`, or why it cannot be made; none when it asks none or the widths are as asked. */
export function widthsPlan(
  n: Named,
  table: WTable,
  op: SetTable,
  index: number,
): Found<WidthsPlan> {
  if (op.widths === undefined) return found(NONE);
  const old = gridWidths(n, table.at);
  if (op.widths.length !== old.length)
    return refuse(
      issue(index, `${op.widths.length} widths for ${old.length} columns`, `${old.length} widths`),
    );
  const grid = old.map((x, k) => {
    const pt = op.widths?.[k];
    return pt === null || pt === undefined ? x : Math.round(pt * 20);
  });
  if (grid.every((x, k) => x === old[k])) return found(NONE);
  const tblPr = child(n, table.at, "w:tblPr");
  const tblW = tblPr < 0 ? -1 : child(n, tblPr, "w:tblW");
  const fixed = tblW >= 0 && (attr(n, tblW, "w", "type") ?? "dxa") === "dxa";
  const w = wAt(n.t, table.at);
  const cells = cellChanges(n, table, grid);
  const gridEl = child(n, table.at, "w:tblGrid");
  return found({
    grid: gridMarkup(n, table.at, grid),
    cells,
    tblW: fixed ? `<${w.el("tblW")} ${w.el("w")}="${sum(grid)}" ${w.el("type")}="dxa"/>` : null,
    spans: [
      ...(gridEl < 0 ? [] : [spanOf(n, gridEl)]),
      ...cells.map((c) => spanOf(n, child(n, c.cell, "w:tcPr"))).filter((s) => s.from >= 0),
    ],
  });
}
