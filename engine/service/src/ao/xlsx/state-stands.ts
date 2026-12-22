// The cells of a sheet's block that a save gives a state and leaves in the colour of another: a state no row of the
// block has, typed over an old one, or one whose cell a line of format.md dressed otherwise. They are looked at in the
// workbook as saved, since a refused edit may leave the old state in the cell, or the look out.
import { renamed, standsAs, wordOf, type StateColumn } from "@agentic-office/contracts/states";
import type { Area } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { grown } from "./new-looks.ts";
import { cellKey } from "./sheet.ts";
import { placeSaid, type States, type Written } from "./state-columns.ts";
import { dressOf } from "./state-dress.ts";
import { shownText } from "./text.ts";

/** A cell the save gives a state that its colour goes with. */
export interface StateGiven {
  readonly sheet: SheetModel["key"];
  readonly row: number;
  readonly col: number;
  readonly words: string;
  /** What to say of it where it stands in `look`, the cell to put right being `at`; null where that is its own. */
  readonly stands: (look: string) => { readonly seen: string; readonly fix: (at: string) => string } | null;
  readonly fill: boolean;
}

/** Cells left in another state's colour, alike in all but their place. */
export interface StateStands {
  readonly sheet: SheetModel;
  readonly cells: readonly string[];
  readonly words: string;
  readonly seen: string;
  readonly fix: string;
}

/** The columns whose looks say a row's states, one a state: the state's own, else the first that goes with it. */
const saying = (s: States): (readonly [StateColumn, number])[] => {
  const by = new Map<number, readonly [StateColumn, number]>();
  s.columns.forEach((col, k) => {
    if (col !== null && (k === col.by || !by.has(col.by))) by.set(col.by, [col, k]);
  });
  return [...by.values()];
};

/** The cell that shows `word`'s look in the block's column `k` once the save is written; null where it deletes that row. */
function showing(s: States, col: StateColumn, k: number, word: string, now: (row: number, col: number) => Area | null): string | null {
  const n = s.still(word, col.by) ?? col.rows.get(word);
  if (n === undefined) return null;
  const place = s.place(n, k);
  const at = place.sheet === null ? now(place.row, place.col) : null;
  if (place.sheet !== null) return placeSaid(place);
  return at === null ? null : cellKey(at.top, at.left);
}

/** The states row `w` is given, each in the cell that shows it, where the save leaves it. */
export function statesGiven(s: States, w: Written, sheet: SheetModel, edits: readonly SheetEdit[]): StateGiven[] {
  const moves = linesMoved(edits, w.sheet);
  const placed = (row: number, col: number, rows: "new" | "laid"): Area | null =>
    grown({ top: row, bottom: row, left: col, right: col }, moves, { rows, cols: "laid" });
  return saying(s).flatMap(([col, k]): StateGiven[] => {
    const words = w.words.get(col.by)?.trim() ?? "";
    const at = placed(w.row, s.block.left + k, w.inserted ? "new" : "laid");
    const word = wordOf(words);
    const had = w.copies === w.row ? s.word(w.row - s.block.data.first, col.by) : null;
    if (at === null || word === "" || word === had) return [];
    const stands: StateGiven["stands"] = (look) => {
      const other = standsAs(col, look, word, had);
      if (other === null || (other === had && renamed(s.names(col.by), other, word))) return null;
      const own = col.looks.has(word) ? showing(s, col, k, word, (row, c) => placed(row, c, "laid")) : null;
      const its = col.looks.get(word) || "RRGGBB";
      const line = own === null ? `${col.fill ? "fill" : "color"} ${its}` : `like ${own}`;
      const is = s.still(other, col.by) === null ? "was" : "is";
      return {
        seen: `stands in ${look}, which ${is} "${s.said(other, col.by)}" in its list`,
        fix: (cell) => `\`${cell}: ${line}\` in format.md gives it ${its === "RRGGBB" ? "a colour of its own" : "its own"}`,
      };
    };
    return [{ sheet: sheet.key, row: at.top, col: at.left, words, stands, fill: col.fill }];
  });
}

/** A cell's state and colours in the workbook, as one text that another state or another colour changes. */
export function stateIn(model: WorkbookModel, sheet: SheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(row, col);
  const { fill, color } = dressOf(model, sheet, row, col);
  return [fill ?? "", color ?? "", cell === undefined ? "" : wordOf(shownText(cell, model))].join(" ");
}

/** Of the states a save gave, those that stand in another's colour in the workbook as saved. */
export function statesStanding(model: WorkbookModel, given: readonly StateGiven[]): StateStands[] {
  const out = new Map<string, StateStands & { cells: string[] }>();
  for (const g of given) {
    const sheet = model.sheets.find((s) => s.key === g.sheet);
    const cell = sheet?.cells.get(g.row, g.col);
    if (sheet === undefined || cell === undefined) continue;
    const { fill, color } = dressOf(model, sheet, g.row, g.col);
    const at = g.stands((g.fill ? fill : color) ?? "");
    if (at === null) continue;
    const key = `${String(g.sheet)} ${g.words} ${at.seen}`;
    const had = out.get(key);
    if (had !== undefined) had.cells.push(cellKey(g.row, g.col));
    else out.set(key, { sheet, cells: [cellKey(g.row, g.col)], words: g.words, seen: at.seen, fix: at.fix(cellKey(g.row, g.col)) });
  }
  return [...out.values()];
}
