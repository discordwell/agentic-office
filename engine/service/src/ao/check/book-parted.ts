// A figure typed over a formula that did no more than show another cell, `=Beds!B2`: that cell holds the old one still,
// so the workbook says two things of one matter, and whatever reads the other cell goes on with the old figure.
import { formatA1 } from "@agentic-office/types";
import { shownText } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { cellNow, type Sheets } from "./book-shifted.ts";
import type { Finding } from "./things.ts";

/** A formula that is one cell and nothing else. */
const ONE_CELL = /^(?:(?:'(?:[^']|'')+'|[^\s'!()+*/&,;:-]+)!)?\$?[A-Z]{1,3}\$?\d+$/u;
const NAMED = 3;

/** The cell that `old`'s formula showed, where it stands now, with the typed number it held and holds. */
function shownBy(x: Sheets, s: SheetModel, old: CellModel): { readonly sheet: SheetModel; readonly cell: CellModel; readonly n: number } | null {
  const ref = old.formula?.refs[0];
  if (ref?.kind !== "cell" || !ONE_CELL.test(old.formula?.stored ?? "")) return null;
  const from = ref.sheet === null ? s : x.was.sheets.find((o) => o.key === ref.sheet);
  const sheet = from === undefined ? undefined : x.now.get(from);
  const had = from?.cells.get(ref.range.top, ref.range.left);
  const row = from === undefined ? undefined : x.rows(from).now.get(ref.range.top);
  if (from === undefined || sheet === undefined || had === undefined || row === undefined) return null;
  const cell = cellNow(x, from, sheet, row, ref.range.left);
  if (cell === undefined || had.formula !== null || cell.formula !== null || had.input.kind !== "number" || cell.input.kind !== "number") return null;
  return had.input.n === cell.input.n ? { sheet, cell, n: cell.input.n } : null;
}

/** Of the formulas of `s` that are typed numbers on `to` now, those that hold another figure than the cell they showed. */
export function partedCells(x: Sheets, now: WorkbookModel, s: SheetModel, to: SheetModel, typed: readonly { readonly old: CellModel; readonly now: CellModel }[]): { readonly cells: ReadonlySet<CellModel>; readonly findings: readonly Finding[] } {
  const parted = typed.flatMap((p) => {
    const from = shownBy(x, s, p.old);
    return from === null || p.now.input.kind !== "number" || p.now.input.n === from.n ? [] : [{ ...p, from }];
  });
  const at = (c: CellModel, sheet: SheetModel | null = null): string => formatA1({ top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col }, sheet?.name ?? null);
  const shows = (c: CellModel): string => shownText(c, now).shown;
  const findings = parted.slice(0, NAMED).map(({ old, now: cell, from }): Finding => {
    const source = at(from.cell, from.sheet === to ? null : from.sheet);
    return {
      key: `parted from ${from.sheet.name}`,
      at: `sheet "${to.name}", ${at(cell)}`,
      seen: `"${shows(cell)}" is typed over the formula \`=${old.formula?.stored ?? ""}\`, and ${source} still holds "${shows(from.cell)}"`,
      fix: `Type the new figure in ${source} and put the formula back, or say in your reply that ${source} keeps the old one, and why`,
      rank: 1,
    };
  });
  return { cells: new Set(parted.map((p) => p.now)), findings };
}
