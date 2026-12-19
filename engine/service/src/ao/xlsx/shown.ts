// The look words format.md shows that a save does not set alone: a line that states one its cells have already asks
// for nothing; one that asks to change one is set `like` a cell of any sheet whose whole look is the line's, as a line
// copied from another range asks; and one no cell's whole look gives is told that no line can set it.
import {
  columnLetters,
  parseA1,
  quoteSheet,
  type Area,
  type XfIndex,
} from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { wordsOfClass } from "./looks.ts";

export interface ShownLooks {
  /** Whether every cell of the range shows the word: a cell the file does not hold has the plain look. */
  every(sheet: string, range: string, word: string): boolean;
  /** A cell whose whole look is `asked`, of the sheet or else named with its own sheet; null when none has it. */
  like(sheet: string, asked: readonly string[]): string | null;
  /** Why a line cannot change these shown words, and where they can be set; `asked` is the line's whole look. */
  why(
    sheet: string,
    range: string,
    words: readonly string[],
    asked: readonly string[],
    on: boolean,
  ): string;
}

const sorted = (words: readonly string[]): string => JSON.stringify(words.toSorted());

export function shownLooks(model: WorkbookModel): ShownLooks {
  const base = model.styles.classOf(0 as XfIndex);
  const byClass = new Map(model.styles.classes.map((c) => [c.id, wordsOfClass(c, base)] as const));
  const wordsOf = (c: CellModel): readonly string[] => {
    const id = model.styles.classOf(c.xf)?.id;
    return (id === undefined ? undefined : byClass.get(id)) ?? [];
  };
  const sheetOf = (name: string): SheetModel | undefined =>
    model.sheets.find((s) => s.name === name);
  const cellsIn = function* (s: SheetModel, a: Area | null): Generator<CellModel> {
    for (const row of s.cells.rowNumbers())
      if (a === null || (row >= a.top && row <= a.bottom))
        for (const c of s.cells.row(row))
          if (a === null || (c.at.col >= a.left && c.at.col <= a.right)) yield c;
  };
  /**
   * The first cell, in row order, whose look is these words whole: of the sheet, else of another sheet in tab order,
   * named with its sheet, as a new sheet holds no cell to copy.
   */
  const likeOf = (sheet: string, asked: readonly string[]): string | null => {
    const want = sorted(asked);
    const own = sheetOf(sheet);
    for (const s of [...(own === undefined ? [] : [own]), ...model.sheets.filter((x) => x !== own)])
      for (const c of cellsIn(s, null)) {
        if (sorted(wordsOf(c)) !== want) continue;
        const at = `${columnLetters(c.at.col)}${c.at.row}`;
        return s === own ? at : `${quoteSheet(s.name)}!${at}`;
      }
    return null;
  };
  return {
    like: likeOf,
    every(sheet, range, word) {
      const s = sheetOf(sheet);
      const p = parseA1(range);
      if (s === undefined || !p.ok) return false;
      const a = p.range;
      let n = 0;
      for (const c of cellsIn(s, a)) {
        if (!wordsOf(c).includes(word)) return false;
        n++;
      }
      return n === (a.bottom - a.top + 1) * (a.right - a.left + 1);
    },
    why(sheet, range, words, asked, on) {
      const named = words.map((w) => `"${w}"`).join(" and ");
      const [it, verb] = [words.length === 1 ? "it" : "them", on ? "set" : "take off"];
      const like = likeOf(sheet, asked);
      return like === null
        ? `${named} ${words.length === 1 ? "is" : "are"} shown, and a save does not ${verb} ${it}: no cell of the workbook has the whole look asked for \`like\` to copy, so no line does`
        : `${named} ${words.length === 1 ? "is" : "are"} shown, and a save does not ${verb} ${it} alone: write \`${range}: like ${like}\`, as ${like} has the whole look asked`;
    },
  };
}
