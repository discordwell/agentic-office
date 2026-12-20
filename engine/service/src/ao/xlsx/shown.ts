// The look words format.md shows that a save does not set alone: a line that states one its cells have already asks
// for nothing; one that asks to change one is set `like` a cell of any sheet whose whole look is the line's, as a line
// copied from another range asks; one some cells of its range lack is copied to them from a cell whose shown words are
// the line's, on a sheet the save adds too; and one no cell's look gives is told that no line can set it.
import {
  columnLetters,
  formatA1,
  parseA1,
  quoteSheet,
  type Area,
  type XfIndex,
} from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { wordsOfClass } from "./looks.ts";

/** The words format.md shows that a save sets only with a cell's whole look. */
export const SHOWN_ONLY: RegExp =
  /^(border|underlined|struck through|size \S+|font .+|indent \d+|align (?!left$|center$|right$)\S+)$/u;

/** A line's shown words for the cells of its range that lack one, to copy from a cell whose shown words are those. */
export interface Copied {
  /** The cell, named with its sheet where it is of another. */
  readonly from: string;
  /** Its words a save sets: the cells it gives its whole look take them too. */
  readonly words: readonly string[];
  /** The cells that lack one of the line's shown words, as ranges. */
  readonly to: readonly string[];
}

/** Cells past this many in a range are not looked through for those that lack a word. */
const LOOKED = 10_000;

export interface ShownLooks {
  /** Whether every cell of the range shows the word: a cell the file does not hold has the plain look. */
  every(sheet: string, range: string, word: string): boolean;
  /** A cell whose whole look is `asked`, of the sheet or else named with its own sheet; null when none has it. */
  like(sheet: string, asked: readonly string[]): string | null;
  /** Whether the cell `ref` names, of the sheet or of the sheet it is named with, has a number format of its own. */
  numbered(sheet: string, ref: string): boolean;
  /**
   * The cells of the range that lack one of `shown`, and a cell whose shown words are `shown` whole, of the range, else
   * of the sheet, else of another; null when no cell has them so, or the range is too large to look through.
   */
  copied(sheet: string, range: string, shown: readonly string[]): Copied | null;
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
  /** The cells of `a` that lack one of `shown`, each row's runs of them joined down rows of the same columns. */
  const lacking = (s: SheetModel, a: Area, shown: readonly string[]): Area[] => {
    const runs: Area[] = [];
    for (let row = a.top; row <= a.bottom; row++)
      for (let col = a.left; col <= a.right; col++) {
        const c = s.cells.get(row, col);
        const words = c === undefined ? [] : wordsOf(c);
        if (shown.every((w) => words.includes(w))) continue;
        const last = runs.at(-1);
        if (last?.top === row && last.right === col - 1)
          runs[runs.length - 1] = { ...last, right: col };
        else runs.push({ top: row, bottom: row, left: col, right: col });
      }
    const joined: Area[] = [];
    for (const r of runs) {
      const k = joined.findIndex(
        (j) => j.bottom === r.top - 1 && j.left === r.left && j.right === r.right,
      );
      const j = joined[k];
      if (j === undefined) joined.push(r);
      else joined[k] = { ...j, bottom: r.bottom };
    }
    return joined;
  };
  return {
    like: likeOf,
    numbered(sheet, ref) {
      const p = parseA1(ref);
      if (!p.ok) return true;
      const c = sheetOf(p.sheet ?? sheet)?.cells.get(p.range.top, p.range.left);
      return c !== undefined && wordsOf(c).some((w) => w.startsWith("number "));
    },
    copied(sheet, range, shown) {
      // A sheet the save adds holds no cell yet: every cell of the range lacks the words, and another sheet's cell
      // gives them.
      const s = sheetOf(sheet);
      const p = parseA1(range);
      if (!p.ok) return null;
      const a = p.range;
      if ((a.bottom - a.top + 1) * (a.right - a.left + 1) > LOOKED) return null;
      const want = sorted(shown);
      const pick = (x: SheetModel, b: Area | null): CellModel | undefined =>
        cellsIn(x, b).find((c) => sorted(wordsOf(c).filter((w) => SHOWN_ONLY.test(w))) === want);
      const own = s === undefined ? undefined : (pick(s, a) ?? pick(s, null));
      const other =
        own === undefined
          ? model.sheets.find((x) => x !== s && pick(x, null) !== undefined)
          : undefined;
      const at = own ?? (other === undefined ? undefined : pick(other, null));
      if (at === undefined) return null;
      const ref = `${columnLetters(at.at.col)}${at.at.row}`;
      return {
        from: other === undefined ? ref : `${quoteSheet(other.name)}!${ref}`,
        words: wordsOf(at).filter((w) => !SHOWN_ONLY.test(w)),
        to: (s === undefined ? [a] : lacking(s, a, shown)).map((x) => formatA1(x, null)),
      };
    },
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
