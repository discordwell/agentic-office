// A workbook's chart as Excel draws it: its points, their format and its series' names read from the cells they name as
// these are now, where its own part stores none, as a script's does, or what the cells held before.
import { cellPoint, refCells, type ChartPoints, type ChartRead, type ChartText } from "@agentic-office/service/core/charts";
import type { WorkbookModel } from "@agentic-office/service/core/sml";

/** The chart read from its cells; what names no one row or column of the workbook stays as stored. `hides`: it leaves hidden cells out. */
export function asCells(read: ChartRead, book: WorkbookModel, hides: boolean): ChartRead {
  const points = (p: ChartPoints): ChartPoints => {
    const from = p.ref === null ? null : refCells(book, p.ref);
    if (from === null || (from.area.top !== from.area.bottom && from.area.left !== from.area.right)) return p;
    const { sheet } = from;
    const drawn = from.cells.filter((c) => !hides || (sheet.rows.get(c.row)?.hidden !== true && sheet.cols.get(c.col)?.hidden !== true));
    const cells = drawn.map((c) => sheet.cells.get(c.row, c.col));
    const figure = cells.find((c) => typeof cellPoint(c) === "number");
    return { ...p, count: cells.length, points: cells.map(cellPoint), formatCode: figure === undefined ? p.formatCode : (book.styles.xf(figure.xf)?.code ?? null) };
  };
  const name = (n: ChartText | null): ChartText | null => {
    const from = n?.ref == null ? null : refCells(book, n.ref);
    const [at] = from?.cells ?? [];
    const held = from === null || at === undefined ? null : cellPoint(from.sheet.cells.get(at.row, at.col));
    return n === null || held === null ? n : { ...n, text: String(held) };
  };
  return { ...read, series: read.series.map((s) => ({ ...s, name: name(s.name), categories: points(s.categories), values: points(s.values) })) };
}
