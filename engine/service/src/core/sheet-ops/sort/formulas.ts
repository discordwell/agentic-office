// The formulas of the rows a sort moves. One that reads its own row goes with it and reads it still; one that reads a
// cell of another of the rows follows that cell. A column whose every formula reads the rows above it in one form, a
// running total or a count, stays where it is and is worked out again. One that reads some of the rows only, a
// subtotal among them, stops the sort.
import { columnLetters, type SortRows } from "@agentic-office/types";
import { valueOf } from "../../regions/grid.ts";
import type { CellModel } from "../../sml/index.ts";
import { a1, cellsIn, sortLine, type Box, type Stop } from "./box.ts";
import { following, readOf, refsIn, type Read } from "./reads.ts";

/** Functions that read where their cell stands. */
const PLACED: ReadonlySet<string> = new Set(["ROW", "OFFSET", "INDIRECT", "CELL"]);

/** Whether a moved cell's value can hang on where it stands. */
export const placed = (c: CellModel, box: Box): boolean =>
  c.formula !== null &&
  (c.formula.functions.some((f) => PLACED.has(f)) ||
    refsIn(c.formula.stored).some((k) => {
      const r = readOf(k, box, c.at.sheet);
      return r !== null && r.first !== r.last;
    }));

/** What a cell's formula reads of other rows of the box: a row so far from its own, or some of the rows and not all. */
function others(c: CellModel, box: Box): { readonly row: boolean; readonly some: Read | null } {
  const reads = refsIn(c.formula?.stored ?? "").flatMap((k) => readOf(k, box, c.at.sheet) ?? []);
  return {
    row: reads.some((r) => r.first === r.last && r.first !== c.at.row && !r.pinned),
    some: reads.find((r) => r.first !== r.last && (r.first > box.top || r.last < box.bottom)) ?? null,
  };
}

/** The columns that stay: every row but the first holds one form of formula that reads other rows, or where it stands. */
function runningColumns(box: Box, cells: readonly CellModel[]): number[] {
  const out: number[] = [];
  for (const [col, own] of Map.groupBy(cells, (c) => c.at.col)) {
    const filled = own.filter((c) => c.input.kind !== "empty");
    const by = filled.filter((c) => {
      if (c.formula === null) return false;
      const o = others(c, box);
      return o.row || o.some !== null || c.formula.functions.includes("ROW");
    });
    const forms = new Set(by.map((c) => c.formula?.relative));
    const rest = filled.filter((c) => !by.includes(c));
    if (forms.size === 1 && rest.every((c) => c.at.row === box.top)) out.push(col);
  }
  return out.toSorted((a, b) => a - b);
}

const numberOf = (c: CellModel): number => {
  const v = valueOf(c);
  return v?.kind === "number" ? v.n : Number.NaN;
};

/**
 * A column that stays and yet names its rows: each cell goes on from the one above it alone, as months and years do. A
 * count of the rows from 0 or 1 is the place's own.
 */
function seriesStop(box: Box, cells: readonly CellModel[], running: readonly number[]): Stop | null {
  for (const col of running) {
    const own = cells.filter((c) => c.at.col === col && c.input.kind !== "empty");
    const by = own.filter((c) => c.formula !== null && others(c, box).row);
    const alone = by.every(
      (c) =>
        c.formula?.functions.includes("ROW") === false &&
        refsIn(c.formula.stored).every((k) => {
          const r = readOf(k, box, c.at.sheet);
          return r === null || (r.first === r.last && r.first !== c.at.row && r.left === col && r.right === col);
        }),
    );
    const n = own.map(numberOf);
    const counts = (n[0] === 0 || n[0] === 1) && n.every((v, k) => v === (n[0] ?? 0) + k);
    const [first, last] = [by[0], by.at(-1)];
    if (!alone || counts || first === undefined || last === undefined) continue;
    const range = first === last ? a1(first.at) : `${a1(first.at)}:${a1(last.at)}`;
    return {
      problem: `${a1(first.at)} =${first.formula?.stored ?? ""} goes on from the row above it, so its value would stay in its place while its row went`,
      expected: `type the values of ${range} in place of ${first === last ? "its formula" : "their formulas"}, so that each goes with its row, and save with the sort line`,
    };
  }
  return null;
}
export interface FormulaPlan {
  readonly running: readonly number[];
  /** Whether a column's cells stay in their rows. */
  readonly stays: (col: number) => boolean;
}

function keyStop(op: SortRows, box: Box, cells: readonly CellModel[], stays: ReadonlySet<number>): Stop | null {
  for (const { col } of op.by) {
    const letter = columnLetters(col);
    // Its first cell can start the count, so the one named reads others.
    const own = cells.filter((c) => c.at.col === col && c.formula !== null);
    const running = stays.has(col)
      ? (own.find((c) => others(c, box).row || others(c, box).some !== null) ?? own[0])
      : own.find((c) =>
          refsIn(c.formula?.stored ?? "").some((k) => {
            const r = readOf(k, box, c.at.sheet);
            return r !== null && r.left === r.right && stays.has(r.left);
          }),
        );
    if (running !== undefined)
      return {
        problem: `${a1(running.at)} =${running.formula?.stored ?? ""} is worked out from the rows above it, so column ${letter} has the order of its rows, whatever they are`,
        expected: "sort by a column of the rows' own",
      };
    const blank = cells.find((c) => c.at.col === col && c.formula !== null && c.cached === null);
    if (blank !== undefined)
      return {
        problem: `${a1(blank.at)} =${blank.formula?.stored ?? ""} holds no value ao worked out, so its row has no place in the order`,
        expected: "sort by another column, or write the values it is to go by in a column of their own",
      };
  }
  return null;
}

/** Which columns stay, or what stops the sort. */
export function formulaPlan(op: SortRows, box: Box): FormulaPlan | Stop {
  const cells = cellsIn(box);
  const running = runningColumns(box, cells);
  const stays = new Set(running);
  const series = seriesStop(box, cells, running);
  if (series !== null) return series;
  for (const c of cells) {
    const some = c.formula === null || stays.has(c.at.col) ? null : others(c, box).some;
    if (some === null) continue;
    const [first, last] = [Math.max(some.first, box.top), Math.min(some.last, box.bottom)];
    return {
      problem: `${a1(c.at)} =${c.formula?.stored ?? ""} reads rows ${first} to ${last}, some of the rows to sort, and would read others after it`,
      expected: `sort each run of rows it reads by itself: ${sortLine(op, first, last)}`,
    };
  }
  return keyStop(op, box, cells, stays) ?? { running, stays: (col) => stays.has(col) };
}

/** A moved cell's formula as its new row reads it; `to`: where each row of the box goes. */
export function movedFormula(c: CellModel, box: Box, plan: FormulaPlan, to: (row: number) => number): string {
  return following(c.formula?.stored ?? "", box, c.at.sheet, (row, read) => {
    const inPlace = row !== c.at.row && read.left === read.right && plan.stays(read.left);
    return inPlace ? null : to(row);
  });
}
