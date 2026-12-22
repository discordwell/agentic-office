// A sheet's cells as the values a list writes, row by row. A number is written in full and plain, a day as 2026-05-04
// and a time as 09:30, which every program reads one way; a number shown as a code, 0073, as the code it shows.
import type { CellValue } from "@agentic-office/contracts";
import type { Area } from "@agentic-office/types";
import { formatKind, renderNumber, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { isoOf } from "../xlsx/text.ts";
import type { SheetAsk } from "./settings.ts";

export interface GridCell {
  readonly cell: CellModel;
  /** What the list writes. */
  readonly text: string;
  /** What the other way of writing it gives, where that is another text: what the cell shows, or its value in full. */
  readonly other: string | null;
}

export interface Grid {
  /** The cells the list is made of, from the first that holds a value to the last. */
  readonly area: Area;
  /** The sheet's row and column numbers the list writes, in order. */
  readonly rows: readonly number[];
  readonly cols: readonly number[];
  readonly cells: readonly (readonly (GridCell | null)[])[];
  /** Those of the area hidden in the sheet, written or left out. */
  readonly hidden: { readonly rows: readonly number[]; readonly cols: readonly number[] };
}

/** The last day a workbook shows, 31 December 9999. */
const LAST_DAY = 2_958_465;
/** Hours that run on past a day, [h]:mm. */
const RUNS_ON = /\[(?:h+|m+|s+)\]/iu;
/** A format that shows a number as a code: two digits or more whatever it is, with no thousands and no decimals. */
const isCode = (code: string): boolean => {
  const bare = (code.split(";")[0] ?? "").replace(/"[^"]*"|\\./gu, "");
  return /00/u.test(bare) && !/[#?.,%/E]/u.test(bare) && /^[^A-Za-z@]*$/u.test(bare);
};

/** A number with the 15 digits Excel holds of it. */
const plain = (n: number): string => String(Number(n.toPrecision(15)));

/** The value in full, and as its cell shows it. */
function textsOf(v: CellValue, code: string, date1904: boolean, ask: SheetAsk): { readonly full: string; readonly shown: string } {
  if (v.kind === "text") return { full: v.s, shown: v.s };
  if (v.kind !== "number") return { full: v.kind === "bool" ? String(v.b).toUpperCase() : v.e, shown: v.kind === "bool" ? String(v.b).toUpperCase() : v.e };
  const drawn = renderNumber(v, code, date1904);
  const kind = formatKind(code);
  const number = ask.decimal === "comma" ? plain(v.n).replace(".", ",") : plain(v.n);
  const shown = "shown" in drawn ? drawn.shown.trim() : number;
  if (kind === "general") return { full: number, shown: number };
  if (isCode(code) || RUNS_ON.test(code)) return { full: shown, shown };
  const day = (kind === "date" || kind === "time") && v.n >= 0 && v.n < LAST_DAY + 1;
  return { full: day ? isoOf(v.n, date1904, kind === "time") : number, shown };
}

/** The area of `sheet` that holds values, within the cells asked for; null for none. */
function areaOf(sheet: SheetModel, asked: Area | null): Area | null {
  let area: Area | null = null;
  for (const r of sheet.cells.rowNumbers())
    for (const { at, input, cached } of sheet.cells.row(r)) {
      if (input.kind === "empty" && cached === null) continue;
      if (asked !== null && (at.row < asked.top || at.row > asked.bottom || at.col < asked.left || at.col > asked.right)) continue;
      area =
        area === null
          ? { top: at.row, left: at.col, bottom: at.row, right: at.col }
          : { top: Math.min(area.top, at.row), left: Math.min(area.left, at.col), bottom: Math.max(area.bottom, at.row), right: Math.max(area.right, at.col) };
    }
  return area;
}

const span = (from: number, to: number): number[] => Array.from({ length: to - from + 1 }, (_, k) => from + k);

/** The list of a sheet as it is asked for, or null where no cell of it holds a value. */
export function gridOf(model: WorkbookModel, sheet: SheetModel, ask: SheetAsk): Grid | null {
  const area = areaOf(sheet, ask.cells);
  if (area === null) return null;
  const [rows, cols] = [span(area.top, area.bottom), span(area.left, area.right)];
  const hidden = {
    rows: rows.filter((r) => sheet.rows.get(r)?.hidden === true),
    cols: cols.filter((c) => sheet.cols.get(c)?.hidden === true),
  };
  const kept = (all: readonly number[], out: readonly number[]): readonly number[] => {
    const gone = new Set(ask.withoutHidden ? out : []);
    return all.filter((n) => !gone.has(n));
  };
  const [keptRows, keptCols] = [kept(rows, hidden.rows), kept(cols, hidden.cols)];
  const read = (cell: CellModel | undefined): GridCell | null => {
    if (cell === undefined || (cell.input.kind === "empty" && cell.cached === null)) return null;
    const value = cell.cached ?? (cell.input.kind === "formula" || cell.input.kind === "empty" ? null : cell.input);
    if (value === null) return { cell, text: "", other: null };
    const { full, shown } = textsOf(value, model.styles.xf(cell.xf)?.code ?? "General", model.date1904, ask);
    const [text, other] = ask.shown ? [shown, full] : [full, shown];
    return { cell, text: text.replace(/\r\n?/gu, "\n"), other: other === text ? null : other };
  };
  return { area, rows: keptRows, cols: keptCols, cells: keptRows.map((r) => keptCols.map((c) => read(sheet.cells.get(r, c)))), hidden };
}
