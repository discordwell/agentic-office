// What the looks of a sheet's block go with (contracts/states), as the folder laid it out and as the save's cells type
// its words, for the looks a state gives (state-looks.ts) and for a state left in another's colour (state-stands.ts).
import { keyRows, stateColumns, wordOf, type KeyCell, type KeyRow, type StateCell, type StateColumn } from "@agentic-office/contracts/states";
import { formatA1 } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { Block } from "./blocks.ts";
import { rowCellText } from "./diff-ctx.ts";
import type { From } from "./edits.ts";
import type { SheetLayout } from "./sheet.ts";
import { dressOf, PLAIN, type Dress } from "./state-dress.ts";
import { keysBeside, type KeyAt } from "./state-keys.ts";

/** A cell by the folder's numbers; `sheet`: another one's name. */
export interface Place {
  readonly row: number;
  readonly col: number;
  readonly sheet: string | null;
}
export const placeSaid = ({ row, col, sheet }: Place): string =>
  formatA1({ top: row, bottom: row, left: col, right: col }, sheet);

/** A block as the folder laid it out, and what each of its columns' looks go with. */
export interface States {
  readonly block: Block;
  readonly columns: readonly (StateColumn | null)[];
  /** Data row `n`, from 0, or a key's word after them: its cell in the block's column `k`, and where that stands. */
  readonly dress: (n: number, k: number) => Dress;
  readonly place: (n: number, k: number) => Place;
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

/** The state the save types in a row's cell of the block's column `k`: null where it deletes the row or types a formula, undefined where it types nothing. */
export type Typed = (row: number, k: number) => string | null | undefined;

/** A block's columns in its parts, which an empty column divides: a list, and a key that stands beside it. */
function partsOf(base: SheetLayout, { top, left, data }: Block, cells: readonly (readonly StateCell[])[]): Set<number>[] {
  const heads = Array.from({ length: data.first - top }, (_, n) => top + n);
  const empty = (k: number): boolean =>
    cells.every((r) => r[k]?.word === "" && r[k]?.fill === "") &&
    heads.every((row) => (rowCellText(base, row, left + k) ?? "").trim() === "");
  const parts: Set<number>[] = [new Set()];
  (cells[0] ?? []).forEach((_, k) => (empty(k) ? parts.push(new Set()) : parts.at(-1)?.add(k)));
  return parts.filter((p) => p.size > 0);
}

type Cells = readonly (readonly (StateCell | null)[])[];

/** What the looks of each column go with, read in its own part of the block with the keys outside that. */
function readIn(
  parts: readonly ReadonlySet<number>[],
  cells: Cells,
  keysOutside: (cols: ReadonlySet<number>) => (readonly KeyCell<KeyAt>[])[],
): { readonly columns: (StateColumn | null)[]; readonly keys: KeyRow<KeyAt>[] } {
  const own = parts.map((cols) => cells.map((r) => r.map((x, k) => (cols.has(k) ? x : null))));
  const coloured = (part: Cells): boolean => part.some((r) => r.some((x) => x !== null && x.fill + x.ink !== ""));
  const keys = own.flatMap((part, i) => (coloured(part) ? keyRows(part, keysOutside(parts[i] ?? new Set())) : []));
  const rows = keys.map((r) => r.cells);
  const read = own.map((part) => stateColumns(part, rows));
  const columns = (cells[0] ?? []).map((_, k) => read[parts.findIndex((p) => p.has(k))]?.[k] ?? null);
  return { columns, keys };
}

export function statesOf(
  model: WorkbookModel,
  sheet: SheetModel,
  layouts: readonly SheetLayout[],
  base: SheetLayout,
  block: Block,
  typed: Typed,
): States | null {
  const { first, last } = block.data;
  const cell = (n: number, k: number): StateCell => {
    const d = dressOf(model, sheet, first + n, block.left + k);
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
  const { columns, keys } = readIn(partsOf(base, block, cells), cells, (cols) => keysBeside(model, layouts, sheet, block, cols));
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
  const shared = new Map<number, Dress>();
  const sharedIn = (k: number): Dress => {
    const own = cells.map((_, n) => dressOf(model, sheet, first + n, block.left + k));
    return { ...PLAIN, color: own[0]?.color ?? null, bold: own.every((d) => d.bold), italic: own.every((d) => d.italic) };
  };
  const dress = (n: number, k: number): Dress => {
    const key = keys[n - cells.length];
    if (key === undefined) return dressOf(model, sheet, first + n, block.left + k);
    // A key gives its colours alone: bold or italic is a state where the list writes each of its states so.
    const its = shared.get(k) ?? sharedIn(k);
    shared.set(k, its);
    return { ...its, fill: key.cells[k]?.fill || null, ...(k === key.column ? { color: key.at.dress.color } : {}) };
  };
  return {
    block,
    columns,
    dress,
    place: (n, k) => {
      const at = keys[n - cells.length]?.at;
      return at === undefined
        ? { row: first + n, col: block.left + k, sheet: null }
        : { row: at.row, col: at.col, sheet: at.sheet === sheet ? null : at.sheet.name };
    },
    still: (w, k) => stays.get(`${k} ${w}`) ?? null,
    word,
    said: (w, k) => {
      const n = cells.findIndex((row) => row[k]?.word === w);
      const key = n < 0 ? keys.find((r) => r.cells[k]?.word === w) : undefined;
      if (key !== undefined) return key.at.words;
      return (rowCellText(base, first + n, block.left + k) ?? w).replace(/^→\s*/u, "").trim();
    },
    names: (k) => {
      const known = names.get(k) ?? namesIn(k);
      names.set(k, known);
      return known;
    },
  };
}
