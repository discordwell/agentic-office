// The heights and the hiding a batch asks for whole rows and columns, held against what the sheet has: each line that
// changes, with what it comes to. A row asked to fit takes the height its text needs, with no customHeight, so Excel
// fits it again when its text changes.
import type { LinesSet, SheetKey, XfIndex } from "@agentic-office/types";
import { lineHeight } from "../regions/widths.ts";
import type { LineHidden } from "../sheet-write/layout.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { sheetOf } from "./context.ts";
import { wholeAxis } from "./format-lines.ts";
import type { ColumnChange } from "./layout.ts";
import { heightNeed, type RowChange } from "./row-heights.ts";

export interface LinesPlan {
  readonly heights: Map<number, RowChange>;
  readonly hidden: LineHidden[];
}
type Widths = ReadonlyMap<SheetKey, ReadonlyMap<number, ColumnChange>>;

/** The height that shows a row's text whole: its wrapped cells' lines, else one line of its largest font. */
function fitted(model: WorkbookModel, sheet: SheetModel, row: number, widths: Widths): number {
  const base = model.styles.classOf(0 as XfIndex)?.font.size ?? 11;
  let to = Math.max(sheet.defaultHeight ?? 0, lineHeight(base));
  for (const c of sheet.cells.row(row)) {
    const size = c.input.kind === "empty" && c.formula === null ? base : (model.styles.classOf(c.xf)?.font.size ?? base);
    to = Math.max(to, lineHeight(size), heightNeed(model, sheet, c, widths)?.given ?? 0);
  }
  return Math.min(409, to);
}

/** The row's height as asked; null where it has it already. */
function heightOf(model: WorkbookModel, sheet: SheetModel, row: number, asked: number | "fit", widths: Widths): RowChange | null {
  const from = sheet.rows.get(row)?.size ?? null;
  const byHand = sheet.heightsByHand.has(row);
  if (asked !== "fit") return byHand && from === asked ? null : { row, from, to: asked, custom: true, by: "set" };
  return from === null && !byHand ? null : { row, from, to: fitted(model, sheet, row, widths), custom: false, by: "fit" };
}

/** What the batch's asked heights and hiding change, by sheet, a later ask for a line in place of an earlier one's. */
export function linesPlans(model: WorkbookModel, asks: readonly LinesSet[], widths: Widths): Map<SheetKey, LinesPlan> {
  const out = new Map<SheetKey, LinesPlan>();
  for (const a of asks) {
    const sheet = sheetOf(model, a.range.sheet);
    const axis = wholeAxis(a.range);
    if (sheet === undefined || axis === null) continue;
    const plan = out.get(sheet.key) ?? { heights: new Map<number, RowChange>(), hidden: [] };
    out.set(sheet.key, plan);
    const [first, last] = axis === "rows" ? [a.range.top, a.range.bottom] : [a.range.left, a.range.right];
    for (let line = first; line <= last; line++) {
      if ("height" in a) {
        const h = heightOf(model, sheet, line, a.height, widths);
        if (h === null) plan.heights.delete(line);
        else plan.heights.set(line, h);
      } else if (((axis === "rows" ? sheet.rows : sheet.cols).get(line)?.hidden ?? false) !== a.hidden)
        plan.hidden.push({ axis, line, hidden: a.hidden });
    }
  }
  return out;
}
