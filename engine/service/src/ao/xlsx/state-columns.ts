// What the looks of a sheet's block go with (contracts/states), as the folder laid it out and as the save's cells type
// its words, for the looks a state gives (state-looks.ts) and for a state left in another's colour (state-stands.ts).
import { stateColumns, wordOf, type StateCell, type StateColumn } from "@agentic-office/contracts/states";
import { startXf } from "../../core/sheet-ops/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { Block } from "./blocks.ts";
import { rowCellText } from "./diff-ctx.ts";
import type { From } from "./edits.ts";
import { lookOf } from "./looks.ts";
import type { SheetLayout } from "./sheet.ts";

/** The parts of a cell's look that go with a state, as a format target sets them. */
export interface Dress {
  readonly fill: string | null;
  readonly color: string | null;
  readonly bold: boolean;
  readonly italic: boolean;
}

export const PLAIN: Dress = { fill: null, color: null, bold: false, italic: false };

/** A block as the folder laid it out, and what each of its columns' looks go with. */
export interface States {
  readonly block: Block;
  readonly columns: readonly (StateColumn | null)[];
  /** Data row `n`, from 0, its cell in the block's column `k`. */
  readonly dress: (n: number, k: number) => Dress;
  /** The first data row, from 0, that says `word` in column `k` once the save is written; null where none does. */
  readonly still: (word: string, k: number) => number | null;
  /** Data row `n`'s word in column `k`, and a word of that column as its first row writes it. */
  readonly word: (n: number, k: number) => string;
  readonly said: (word: string, k: number) => string;
  /** Column `k`'s words before the save and after it, of the rows the save keeps. */
  readonly names: (k: number) => readonly (readonly [string, string])[];
}

/** A row the save writes in a block: the words it types by the block's columns. */
export interface Written {
  /** Its number: the folder's, or, of an inserted row, the one the sheet's file writes it with. */
  readonly row: number;
  /** The row whose look it has before its states give it theirs: its own, or, of a new row, the one above. */
  readonly copies: number;
  /** An insert adds it, so its looks go once that is in. */
  readonly inserted: boolean;
  readonly words: Map<number, string | null>;
  readonly sheet: string;
  readonly from: From;
}

export function dressOf(model: WorkbookModel, sheet: SheetModel, row: number, col: number): Dress {
  const words = lookOf(model.styles, startXf(sheet, { sheet: sheet.key, row, col }))?.words ?? [];
  const hex = (kind: string): string | null =>
    words.find((w) => w.startsWith(`${kind} `))?.slice(kind.length + 1) ?? null;
  return { fill: hex("fill"), color: hex("color"), bold: words.includes("bold"), italic: words.includes("italic") };
}

/** The state the save types in a row's cell of the block's column `k`: null where it deletes the row or types a formula, undefined where it types nothing. */
export type Typed = (row: number, k: number) => string | null | undefined;

export function statesOf(
  model: WorkbookModel,
  sheet: SheetModel,
  base: SheetLayout,
  block: Block,
  typed: Typed,
): States | null {
  const { first, last } = block.data;
  const dress = (n: number, k: number): Dress => dressOf(model, sheet, first + n, block.left + k);
  const cell = (n: number, k: number): StateCell => {
    const d = dress(n, k);
    const text = rowCellText(base, first + n, block.left + k) ?? "";
    return {
      word: wordOf(text.replace(/^→\s*/u, "")),
      fill: d.fill ?? "",
      ink: d.color ?? "",
      words: `${d.color ?? ""} ${d.bold} ${d.italic}`,
    };
  };
  const width = block.right - block.left + 1;
  const cells = Array.from({ length: last - first + 1 }, (_, n) =>
    Array.from({ length: width }, (_x, k) => cell(n, k)),
  );
  const columns = stateColumns(cells);
  if (columns.every((c) => c === null)) return null;
  const stays = new Map<string, number>();
  cells.forEach((row, n) =>
    row.forEach((x, k) => {
      const key = `${k} ${x.word}`;
      if (!stays.has(key) && (typed(first + n, k) ?? x.word) === x.word && typed(first + n, k) !== null) stays.set(key, n);
    }),
  );
  const word = (n: number, k: number): string => cells[n]?.[k]?.word ?? "";
  const names = new Map<number, readonly (readonly [string, string])[]>();
  const namesIn = (k: number): readonly (readonly [string, string])[] =>
    cells.flatMap((_, n) => {
      const now = typed(first + n, k);
      return now === null ? [] : [[word(n, k), now ?? word(n, k)] as const];
    });
  return {
    block,
    columns,
    dress,
    still: (w, k) => stays.get(`${k} ${w}`) ?? null,
    word,
    said: (w, k) => {
      const n = cells.findIndex((row) => row[k]?.word === w);
      return (rowCellText(base, first + n, block.left + k) ?? w).replace(/^→\s*/u, "").trim();
    },
    names: (k) => {
      const known = names.get(k) ?? namesIn(k);
      names.set(k, known);
      return known;
    },
  };
}
