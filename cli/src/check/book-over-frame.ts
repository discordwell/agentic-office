// New texts that are longer than their cell and run out of the frame of a table's last column, over the empty cell
// beside it, as a remark in a column made for "Yes" and "No". What the old list did in that column is its owner's.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { cellNeed, columnWidth, isFilled, widthFor } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** How much wider than its cell a text is seen to run out of it: programs set letters a little apart. */
const CLEAR = 1.15;
/** What a column may well be widened to for a heading or a short value, in digits. */
const SHORT = 30;

const textOf = (c: CellModel): string | null => (c.formula === null && c.input.kind === "text" ? c.input.s : null);

/** The cells whose text runs out of a frame that ends with their column. */
function outOf(model: WorkbookModel, sheet: SheetModel): CellModel[] {
  if (sheet.kind !== "worksheet" || sheet.state !== "visible") return [];
  return sheet.cells.rowNumbers().flatMap((r) => [...sheet.cells.row(r)]).filter((c) => {
    const own = model.styles.xf(c.xf)?.sides;
    if (textOf(c) === null || !own?.left || !own.right || !own.bottom) return false;
    const align = model.styles.classOf(c.xf)?.align.horizontal ?? null;
    if (align !== null && align !== "general" && align !== "left") return false;
    const next = sheet.cells.get(c.at.row, c.at.col + 1);
    const beside = next === undefined ? undefined : model.styles.xf(next.xf)?.sides;
    if ((next !== undefined && isFilled(next)) || beside?.right || beside?.bottom || columnWidth(sheet, c.at.col + 1) === 0) return false;
    const width = columnWidth(sheet, c.at.col);
    return width > 0 && (cellNeed(model, sheet, c)?.least ?? 0) > width * CLEAR;
  });
}

/** They are found with a sheet's pages (book-print.ts). `but`: the sheets that such texts make print wider, which is said there. */
export function overFrames({ was, now }: BookLook, but: ReadonlySet<string>): Finding[] {
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    const all = but.has(sheet.name) ? [] : outOf(now.model, sheet);
    const old = all.length === 0 ? undefined : olds.get(sheet);
    const had = new Set(was === null || old === undefined ? [] : outOf(was.model, old).map((c) => c.at.col));
    const cells = all.filter((c) => !had.has(c.at.col)).map((c) => c.at);
    const [first] = cells;
    if (first === undefined) return [];
    const one = cells.length === 1;
    const set = [...new Set(cells.map((c) => c.row))].filter((r) => sheet.rows.get(r)?.size != null);
    const height = set.length === 0 ? `with no height set on ${one ? "its row" : "their rows"}` : `and take the height off ${set.length === 1 ? `row ${set[0] ?? ""}` : "their rows"}`;
    const needs = [...Map.groupBy(all.filter((c) => !had.has(c.at.col)), (c) => c.at.col)].map(([col, cs]) => ({ col, need: Math.max(...cs.map((c) => cellNeed(now.model, sheet, c)?.need ?? 0)) }));
    const orWider = needs.every((n) => n.need <= SHORT) ? `, or make column ${listed(needs.map((n) => `${columnLetters(n.col)} ${widthFor(n.need)}`))} wide` : "";
    const over = [...new Set(cells.map((c) => c.col + 1))].map((c) => columnLetters(c));
    return [{
      key: `over frame ${sheet.name} ${first.row}:${first.col}`,
      at: cellsOn(sheet.name, cells),
      seen: `${one ? "its text is longer than its cell and runs" : "their texts are longer than their cells and run"} out of the frame, over the empty ${over.length === 1 ? "column" : "columns"} ${listed(over)}`,
      fix: `Wrap ${one ? "it in its cell" : "them in their cells"}, ${height}${orWider}`,
      rank: 2,
    }];
  });
}
