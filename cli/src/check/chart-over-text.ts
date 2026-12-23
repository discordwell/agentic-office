// Texts that run on under a chart: one wider than its cell shows over the empty cells beside it, until the chart's frame.
import { cut, listed } from "@agentic-office/service/ao/check";
import { columnPoints, DIGIT_PX } from "@agentic-office/service/core/printing";
import { cellNeed, isFilled, PADDING, valueOf } from "@agentic-office/service/core/regions";
import type { Drawn } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";

/** What of a text must lie under the chart to be missed, in digits: two letters. */
const MISSED = 2;
/** Texts named each by its cell. */
const NAMED = 4;
const POINTS = (DIGIT_PX * 72) / 96;

/** Whether the text of `c` runs on under a frame that begins at `edge`, in points. */
function runsUnder(model: WorkbookModel, sheet: SheetModel, c: CellModel, edge: number): boolean {
  const align = model.styles.classOf(c.xf)?.align.horizontal ?? "general";
  if (valueOf(c)?.kind !== "text" || (align !== "general" && align !== "left")) return false;
  const start = Array.from({ length: c.at.col - 1 }, (_, i) => columnPoints(sheet, i + 1)).reduce((a, b) => a + b, 0);
  return (cellNeed(model, sheet, c)?.least ?? 0) - PADDING - MISSED > (edge - start) / POINTS;
}

export function textsUnder(model: WorkbookModel, sheet: SheetModel, { over, x }: Drawn): { readonly what: string; readonly seen: string; readonly fix: string; readonly rank: 1; readonly reach: number } | null {
  const texts = sheet.cells.rowNumbers().flatMap((row): CellModel[] => {
    if (row < over.top || row > over.bottom || sheet.rows.get(row)?.hidden === true) return [];
    const last = sheet.cells.row(row).filter((c) => c.at.col < over.left && isFilled(c)).toSorted((a, b) => b.at.col - a.at.col)[0];
    return last === undefined || sheet.cols.get(last.at.col)?.hidden === true || !runsUnder(model, sheet, last, x.from) ? [] : [last];
  });
  const [first] = texts;
  if (first === undefined) return null;
  const at = (c: CellModel): string => `${columnLetters(c.at.col)}${c.at.row}`;
  const words = valueOf(first);
  const [seen, them] =
    texts.length === 1
      ? [`the text in ${at(first)} ("${cut(words?.kind === "text" ? words.s : "")}") runs on under it`, "it"]
      : [`the texts in ${listed([...texts.slice(0, NAMED).map(at), ...(texts.length > NAMED ? [`${texts.length - NAMED} more cells`] : [])])} run on under it`, "them"];
  return { what: "text", seen, fix: `Wrap ${them} in the cells left of the chart, merged and with the row high enough, or move the chart clear of ${them}`, rank: 1, reach: texts.length };
}
