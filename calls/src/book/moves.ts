// Where a save's inserts and deletes leave the rows and columns of a sheet, asked by the places an edit names.
import { mapped, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { Area } from "@agentic-office/types";

type Line = Extract<SheetEdit, { kind: "insert" | "delete" }>;

export interface Moves {
  /** Where a row or column of the file given stands in the file given back; null where it is gone. */
  row(n: number): number | null;
  col(n: number): number | null;
  /** An area through them; null where none of it is left. */
  area(a: Area): Area | null;
}

const SAME: Moves = { row: (n) => n, col: (n) => n, area: (a) => a };

export function movesOf(lines: readonly Line[]): Moves {
  if (lines.length === 0) return SAME;
  const row = (n: number): number | null => mapped(n, "rows", lines);
  const col = (n: number): number | null => mapped(n, "cols", lines);
  /** The first line kept from `a` towards `z`. */
  const edge = (at: (n: number) => number | null, a: number, z: number): number | null => {
    for (let n = a; ; n += a <= z ? 1 : -1) {
      const now = at(n);
      if (now !== null || n === z) return now;
    }
  };
  return {
    row,
    col,
    area(a) {
      const [top, bottom] = [edge(row, a.top, a.bottom), edge(row, a.bottom, a.top)];
      const [left, right] = [edge(col, a.left, a.right), edge(col, a.right, a.left)];
      return top === null || bottom === null || left === null || right === null ? null : { top, bottom, left, right };
    },
  };
}
