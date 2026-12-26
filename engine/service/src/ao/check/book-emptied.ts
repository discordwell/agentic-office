// Cells of a changed workbook that held a formula and hold nothing now, while the figures it reckoned with stand and a
// formula still reads the cell, as a script leaves them that cleared one cell more than it meant to, or that saved a
// workbook of its own read for its values alone, where the file held none. A sum over such a cell is short, and shows
// nothing of it. A formula that was put elsewhere is not gone.
import { formatA1 } from "@agentic-office/types";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { sameRow, type Sheets } from "./book-shifted.ts";
import { placeOf } from "./lines.ts";
import { listed, some, type Finding } from "./things.ts";

/** Formulas from which on a sheet that has none of them any more lost them all in one go. */
const ALL = 3;
/** The formulas that read a cell, named one by one. */
const READERS = 2;

const one = (row: number, col: number): string => formatA1({ top: row, bottom: row, left: col, right: col }, null);
const formulasOf = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => c.formula !== null));

interface Emptied {
  readonly old: CellModel;
  readonly row: number;
  readonly col: number;
}

/** The cells of the new workbook that hold what an old formula read. */
function readNow(x: Sheets, s: SheetModel, to: SheetModel, formula: CellModel): { readonly on: SheetModel; readonly row: number; readonly col: number }[] {
  return (formula.formula?.refs ?? []).flatMap((r) => {
    if (r.kind !== "cell" && r.kind !== "range") return [];
    const old = r.sheet === null || r.sheet === s.key ? s : x.was.sheets.find((o) => o.key === r.sheet);
    const on = old === s ? to : old === undefined ? undefined : x.now.get(old);
    if (old === undefined || on === undefined) return [];
    const [lines, cols] = [x.rows(old).now, x.cols(old)];
    return old.cells.rowNumbers().filter((row) => row >= r.range.top && row <= r.range.bottom).flatMap((row) =>
      old.cells.row(row).flatMap(({ at }) => {
        const [is, col] = [lines.get(row), cols.now.get(at.col) ?? (cols.moved ? undefined : at.col)];
        return at.col < r.range.left || at.col > r.range.right || is === undefined || col === undefined ? [] : [{ on, row: is, col }];
      }),
    );
  });
}

/** The old sheet's formulas whose row and column stand, whose cell is empty, and of what they reckoned with something is there yet. */
function emptiedOn(x: Sheets, s: SheetModel, to: SheetModel): Emptied[] {
  const { now, moved } = x.cols(s);
  const rows = x.rows(s).now;
  const put = new Set(formulasOf(to).map((c) => c.formula?.stored));
  let left = formulasOf(s).flatMap((old): Emptied[] => {
    const [row, col] = [rows.get(old.at.row), now.get(old.at.col) ?? (moved ? undefined : old.at.col)];
    if (old.role !== "own" || row === undefined || col === undefined || !s.cells.row(old.at.row).some((c) => c.formula === null && c.input.kind === "text" && c.input.s.trim() !== "")) return [];
    const cell = to.cells.get(row, col);
    return (cell !== undefined && isFilled(cell)) || put.has(old.formula?.stored) || !sameRow(x, s, to, old.at.row, row) ? [] : [{ old, row, col }];
  });
  // A total of cells that were emptied with it reckoned with what these did.
  const found: Emptied[] = [];
  for (let more = true; more; ) {
    const stands = left.filter(({ old }) => readNow(x, s, to, old).some(({ on, row, col }) => ((c) => c !== undefined && isFilled(c))(on.cells.get(row, col)) || (on === to && found.some((f) => f.row === row && f.col === col))));
    found.push(...stands);
    left = left.filter((e) => !stands.includes(e));
    more = stands.length > 0;
  }
  return found.toSorted((a, b) => a.old.at.row - b.old.at.row || a.old.at.col - b.old.at.col);
}

/** The cells, as `Year!C4`, or `E13` on the sheet itself, whose formula reads one of these. */
const readersOf = (now: WorkbookModel, to: SheetModel, cells: readonly Emptied[]): string[] =>
  now.sheets.flatMap((s) =>
    formulasOf(s).flatMap((c) =>
      (c.formula?.refs ?? []).some((r) => (r.kind === "cell" || r.kind === "range") && (r.sheet ?? s.key) === to.key && cells.some(({ row, col }) => row >= r.range.top && row <= r.range.bottom && col >= r.range.left && col <= r.range.right))
        ? [`${s === to ? "" : `${s.name}!`}${one(c.at.row, c.at.col)}`]
        : [],
    ),
  );

export function emptiedFormulas(x: Sheets, now: WorkbookModel): Finding[] {
  return [...x.now].flatMap(([s, to]): Finding[] => {
    if (s.kind !== "worksheet" || to.kind !== "worksheet") return [];
    const cells = emptiedOn(x, s, to);
    const [first] = cells;
    if (first === undefined) return [];
    const readers = readersOf(now, to, cells);
    const none = formulasOf(s).length >= ALL && formulasOf(to).length === 0;
    if (readers.length === 0 && !none) return [];
    const [n, more] = [cells.length, readers.length - READERS];
    const read = more > 0 ? `${readers.slice(0, READERS).join(", ")} and ${more} more` : listed(readers);
    return [{
      key: `emptied formulas ${s.name}`,
      at: `sheet "${s.name}", ${some(areasOf(cells.map(({ row, col }) => ({ row, col }))).map((a) => formatA1(a, null)))}`,
      seen: `${n === 1 ? "the formula" : `${n} formulas like`} \`=${first.old.formula?.stored ?? ""}\` ${n === 1 ? "is" : "are"} gone and the ${n === 1 ? "cell is" : "cells are"} empty, ${readers.length === 0 ? "and the sheet holds no formula any more" : `while ${read} still ${readers.length === 1 ? "reads" : "read"} ${n === 1 ? "it" : "them"}`}`,
      fix: `Put ${n === 1 ? "it" : "them"} back${none ? " (what pandas writes, or openpyxl from a workbook loaded with data_only=True, has no formulas)" : ""}, or say in your reply that ${n === 1 ? "it was" : "they were"} to go`,
      rank: 1,
      places: cells.map(({ old }) => placeOf(`sheet "${s.name}"`, one(old.at.row, old.at.col))),
    }];
  });
}
