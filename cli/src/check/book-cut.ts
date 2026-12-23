// Texts that a change left alone and cut off: a heading that ran on over the empty cell beside it until that cell was
// filled, or that its column, made narrower, no longer holds. What the change itself wrote too wide is said with the
// faults of what it wrote (left-faults.ts). A line a sheet, with the width that shows each column's.
import { WIDEST_COLUMN } from "@agentic-office/contracts";
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { cutAmong, cutSaid, ONE_LINE, writtenCells, type CutColumn } from "@agentic-office/service/ao/xlsx";
import { cellNeed, cutOf, cutOff, narrowColumns, PADDING, widthFor } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, parseA1 } from "@agentic-office/types";
import type { StillFault } from "../still-faults.ts";
import { WORKBOOK } from "../xlsx/where.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** How much wider than its column a text must be to be cut for certain, where its face is not here to measure. */
const CLEAR = 1.1;
/** What a text must need past its column to lose a part someone sees, in digits: the padding at its sides, and half a digit. */
const SEEN = PADDING + 0.5;

/** The share of its need by which a text may be wider than measured: Excel rounds a digit to whole pixels, 7.43 to 7 at Calibri 11. */
const ROUNDED = 0.07;

const textOf = (c: CellModel | undefined): string => (c?.input.kind === "text" ? c.input.s : "");
const widthOf = (s: SheetModel, col: number): number => s.cols.get(col)?.size ?? s.defaultWidth;

const cellsOf = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]);

/** The columns of a sheet with texts it held before and showed whole, cut off now. */
function since(was: WorkbookModel, { now, edits }: BookLook, old: SheetModel, sheet: SheetModel): CutColumn[] {
  const cutIn = new Set(narrowColumns(now.model, sheet).flatMap((n) => (n.cut > 0 ? [n.col] : [])));
  if (cutIn.size === 0) return [];
  const wrote = new Set(writtenCells(edits().filter((e) => "sheet" in e && e.sheet === sheet.name)).map((c) => `${c.row}:${c.col}`));
  const cut = cellsOf(sheet).filter((c) => cutIn.has(c.at.col) && textOf(c) !== "" && !wrote.has(`${c.at.row}:${c.at.col}`) && cutOff(now.model, sheet, c));
  const texts = new Set(cut.map(textOf));
  const stood = Map.groupBy(cellsOf(old).filter((c) => texts.has(textOf(c))), textOf);
  const whole = (c: CellModel): boolean => stood.get(textOf(c))?.every((o) => cutOf(was, old, o, (cellNeed(was, old, o)?.need ?? 0) * ROUNDED) === null) === true;
  return cutAmong(now.model, sheet, cut.filter(whole).map((c) => c.at)).filter((c) => c.need >= widthOf(sheet, c.col) + SEEN && (c.standIn === null || c.need >= widthOf(sheet, c.col) * CLEAR));
}

/** A sheet's texts that show whole at a width of their column, in one finding; those with another way out, each apart. */
function said(sheet: SheetModel, cut: readonly CutColumn[]): Finding[] {
  const finding = (on: readonly CutColumn[], fix: string): Finding => {
    const cells = on.flatMap((c) => c.rows.map((row) => ({ row, col: c.col })));
    const [first] = cells;
    const seen = cells.length === 1 ? "its text is cut off by the next cell, where it showed whole before the change" : "their texts are cut off by the next cells, where they showed whole before the change";
    return { key: `cutsince ${sheet.name} ${first === undefined ? "" : textOf(sheet.cells.get(first.row, first.col))}`, at: cellsOn(sheet.name, cells), seen, fix, rank: 1 };
  };
  const plain = cut.filter((c) => c.beside === null && c.costs === null && widthFor(c.need, WIDEST_COLUMN) >= c.need && widthFor(c.need, WIDEST_COLUMN) <= ONE_LINE);
  const widths = plain.map((c, k) => `${k === 0 ? "column " : ""}${columnLetters(c.col)} to ${widthFor(c.need, WIDEST_COLUMN)} (it is ${Math.round(widthOf(sheet, c.col) * 100) / 100})`);
  const alone = plain.length === 1 && plain[0]?.rows.length === 1;
  return [
    ...(plain.length === 0 ? [] : [finding(plain, `Set the width of ${listed(widths)}, or wrap ${alone ? "it" : "them"}`)]),
    ...cut.filter((c) => !plain.includes(c)).map((c) => {
      const { how } = cutSaid(c, WORKBOOK.width);
      return finding([c], `${how.charAt(0).toUpperCase()}${how.slice(1)}`);
    }),
  ];
}

/** Whether each text of a fault of the change's own cells stood cut off in the same column before, as a value that a list repeats. */
export function cutAsBefore({ was, now }: Pick<BookLook, "was" | "now">, { watch }: StillFault): boolean {
  if (was === null || watch?.kind !== "cut") return false;
  const [old, sheet] = [...sheetsNow(was.model, now.model)].find(([, s]) => String(s.key) === watch.sheet) ?? [];
  if (old === undefined || sheet === undefined) return false;
  return watch.cells.every((cell) => {
    const at = parseA1(cell);
    if (!at.ok) return false;
    const { top: row, left: col } = at.range;
    const text = textOf(sheet.cells.get(row, col));
    return cellsOf(old).some((c) => c.at.col === col && textOf(c) === text && cutOff(was.model, old, c));
  });
}

export function cutSince(look: BookLook): Finding[] {
  const { was, now } = look;
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) =>
    sheet.kind === "worksheet" && old.kind === "worksheet" && sheet.state === "visible" ? said(sheet, since(was.model, look, old, sheet)) : [],
  );
}
