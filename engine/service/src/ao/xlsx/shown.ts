// The look words format.md shows that a save does not set alone: a line that states one its cells have already asks
// for nothing; one that adds or drops one is given that part of the look of a cell that shows the line's words of its
// kind, of the range, else of the sheet, else of another sheet, as a sheet the save adds holds no cell; and one no
// cell's look gives is told that no line can set it.
import {
  columnLetters,
  formatA1,
  MAX_COLS,
  MAX_ROWS,
  parseA1,
  quoteSheet,
  type Area,
} from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { borderKind, isBorder } from "./borders.ts";
import { lookOf } from "./looks.ts";

/** The words format.md shows that a save sets only from a cell that has them. */
export const SHOWN_ONLY: RegExp =
  /^(border|underlined|struck through|size \S+|font .+|indent \d+|align (?!left$|center$|right$)\S+)$/u;

/** A word's kind, its first word: `size 12` is a size; a border's with its side: `top border thick` is a `top border`. */
export const kindOf = (word: string): string => borderKind(word) ?? word.split(" ")[0] ?? word;

/** The words a save takes off only by their name: those of SHOWN_ONLY, a border's and an alignment. */
export const byName = (word: string): boolean =>
  SHOWN_ONLY.test(word) || isBorder(word) || kindOf(word) === "align" || kindOf(word) === "vertical" || kindOf(word) === "rotate";

/** Whether a look's words hold `word`; `border` alone is any line on every side, whatever its weight and colour. */
const shows = (words: readonly string[], word: string): boolean =>
  words.includes(word) || (word === "border" && words.some((w) => kindOf(w) === "border"));

/** A part of a look a line changes, and the kinds of word that say what the part is. */
export interface Wanted<K extends string> {
  readonly part: K;
  readonly kinds: readonly string[];
}

/** Parts of a look to copy from one cell onto the cells of a range that lack what the line states of them. */
export interface Source<K extends string> {
  /** The cell, named with its sheet where it is of another. */
  readonly from: string;
  readonly parts: readonly K[];
  /** The cells that lack one of the line's words of these parts, as ranges; the whole range past LOOKED cells. */
  readonly to: readonly string[];
}

/** An empty cell past a sheet's cells, which has the plain look; null where its row or its column has a look. */
function emptyPast(s: SheetModel): string | null {
  const [row, col] = [(s.used?.bottom ?? 0) + 1, (s.used?.right ?? 0) + 1];
  const looks = (s.rows.get(row)?.xf ?? 0) !== 0 || (s.cols.get(col)?.xf ?? 0) !== 0;
  return looks || row > MAX_ROWS || col > MAX_COLS ? null : `${columnLetters(col)}${row}`;
}

/** Cells past this many in a range are not looked through for those that lack a word. */
const LOOKED = 10_000;

export interface ShownLooks {
  /** Whether every cell of the range shows the word: a cell the file does not hold has the plain look. */
  every(sheet: string, range: string, word: string): boolean;
  /** The words that cells of the range show and a save takes off by their name. */
  words(sheet: string, range: string): readonly string[];
  /** A cell whose whole look is `asked`, of the sheet or else named with its own sheet; null when none has it. */
  like(sheet: string, asked: readonly string[]): string | null;
  /** Whether the cell `ref` names, of the sheet or of the sheet it is named with, has a number format of its own. */
  numbered(sheet: string, ref: string): boolean;
  /**
   * For each part a line changes, a cell that shows the line's words of the part's kinds and no other of them: one
   * cell for every part where one has them all, else a cell a part; of the range, else of the sheet, else an empty one
   * past its cells for parts the line states no word of, else of another sheet. Null when a part has no such cell.
   */
  sources<K extends string>(
    sheet: string,
    range: string,
    words: readonly string[],
    wanted: readonly Wanted<K>[],
  ): Source<K>[] | null;
  /** Why a line cannot change these shown words, and where they can be set; `asked` is the line's words. */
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
  const wordsOf = (c: CellModel): readonly string[] => lookOf(model.styles, c.xf)?.words ?? [];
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
        if (shown.every((w) => shows(words, w))) continue;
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
    sources(sheet, range, words, wanted) {
      // A sheet the save adds holds no cell yet: every cell of the range lacks the words, and another sheet's cell
      // gives them.
      const s = sheetOf(sheet);
      const p = parseA1(range);
      if (!p.ok) return null;
      const a = p.range;
      const large = (a.bottom - a.top + 1) * (a.right - a.left + 1) > LOOKED;
      const of = (list: readonly string[], kinds: readonly string[]): string =>
        sorted(list.filter((w) => kinds.includes(kindOf(w))));
      const has = (c: CellModel, parts: readonly (typeof wanted)[number][]): boolean =>
        parts.every(
          (w) =>
            of(wordsOf(c), w.kinds) === of(words, w.kinds) ||
            (w.kinds.includes("border") && words.includes("border") && shows(wordsOf(c), "border")),
        );
      const pick = (parts: readonly (typeof wanted)[number][]): string | null => {
        const first = (x: SheetModel, b: Area | null): CellModel | undefined =>
          cellsIn(x, b).find((c) => has(c, parts));
        const own = s === undefined ? undefined : ((large ? undefined : first(s, a)) ?? first(s, null));
        const bare = s !== undefined && own === undefined && parts.every((w) => of(words, w.kinds) === sorted([]));
        const past = bare ? emptyPast(s) : null;
        if (past !== null) return past;
        const other =
          own === undefined ? model.sheets.find((x) => x !== s && first(x, null) !== undefined) : undefined;
        const at = own ?? (other === undefined ? undefined : first(other, null));
        if (at === undefined) return null;
        const ref = `${columnLetters(at.at.col)}${at.at.row}`;
        return other === undefined ? ref : `${quoteSheet(other.name)}!${ref}`;
      };
      const to = (parts: readonly (typeof wanted)[number][]): string[] => {
        const stated = words.filter(
          (w) => SHOWN_ONLY.test(w) && parts.some((x) => x.kinds.includes(kindOf(w))),
        );
        // A part the line states no word of is taken off every cell.
        const whole = s === undefined || large || parts.some((x) => of(words, x.kinds) === sorted([]));
        return (whole ? [a] : lacking(s, a, stated)).map((x) => formatA1(x, null));
      };
      const one = pick(wanted);
      if (one !== null) return [{ from: one, parts: wanted.map((w) => w.part), to: to(wanted) }];
      const each: { from: string; parts: (typeof wanted)[number]["part"][]; to: string[] }[] = [];
      for (const w of wanted) {
        const from = pick([w]);
        if (from === null) return null;
        each.push({ from, parts: [w.part], to: to([w]) });
      }
      return each;
    },
    words(sheet, range) {
      const s = sheetOf(sheet);
      const p = parseA1(range);
      if (s === undefined || !p.ok) return [];
      const all = new Set([...cellsIn(s, p.range)].flatMap(wordsOf));
      return [...all].filter(byName);
    },
    every(sheet, range, word) {
      const s = sheetOf(sheet);
      const p = parseA1(range);
      if (s === undefined || !p.ok) return false;
      const a = p.range;
      let n = 0;
      for (const c of cellsIn(s, a)) {
        if (!shows(wordsOf(c), word)) return false;
        n++;
      }
      return n === (a.bottom - a.top + 1) * (a.right - a.left + 1);
    },
    why(sheet, range, words, asked, on) {
      const named = words.map((w) => `"${w}"`).join(" and ");
      const [it, verb] = [words.length === 1 ? "it" : "them", on ? "set" : "take off"];
      const like = likeOf(sheet, asked);
      const none = `no cell of the workbook ${on ? "has" : "is without"} ${it} for a save to copy, so no line does`;
      return like === null
        ? `${named} ${words.length === 1 ? "is" : "are"} shown, and a save does not ${verb} ${it}: ${none}`
        : `${named} ${words.length === 1 ? "is" : "are"} shown, and a save does not ${verb} ${it} alone: write \`${range}: like ${like}\`, as ${like} has the look asked`;
    },
  };
}
