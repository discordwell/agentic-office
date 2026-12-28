// ⟨merged above⟩ typed in a new row, a new column or a new table (NewBlock.merges): that cell joins the cell above it,
// which starts the merge where it is new too; one the table has starts it by its own row's change (cell-looks.ts).
import type { BaseEntry } from "./base.ts";
import type { RowLine } from "./line.ts";
import type { Refusal } from "./problems.ts";
import { endOf, starts } from "./row-spans.ts";
import type { Entry } from "./seq.ts";

export type Merge = "restart" | "continue";

/** Whether the cell at place `k` of a row line is merged into the one above it. */
export const above = (r: RowLine | null | undefined, k: number): boolean => r?.above?.[k] === true;

/** Why the cell at place `k` of row line `i` of a table cannot join the cell above it, or null. */
export function mergeProblem(rows: readonly RowLine[], i: number, k: number): Refusal | null {
  const [now, over] = [rows[i] as RowLine, rows[i - 1]];
  const said =
    over === undefined
      ? `Cell ${k + 1} of this row is in the table's first row, with no cell above it to merge into.`
      : !starts(over, k) || endOf(over, k) !== endOf(now, k)
        ? `Cell ${k + 1} of this row is under a cell of other columns; a merge joins cells of the same columns.`
        : null;
  return said === null ? null : { code: "not_expressible", capability: "table_structure", said };
}

/** Why a new row line cannot hold words where a merge of the table goes through it, `through` its places, or null. */
export function throughProblem(row: RowLine, through: (k: number) => boolean): Refusal | null {
  const k = row.cells.findIndex((p, at) => through(at) && !above(row, at) && p.some((t) => t.length > 0));
  if (k < 0) return null;
  const said = `Cell ${k + 1} of this row continues the vertical merge of the cell above it, which goes on in the row below: write ⟨merged above⟩ for it, and its words in the cell the merge starts with.`;
  return { code: "not_expressible", capability: "table_structure", said };
}

/** Why a cell of row line `i` of a table cannot join the cell above it as it says, or null. */
export function rowMergeProblem(rows: readonly RowLine[], i: number): Refusal | null {
  const nos = (rows[i]?.cells ?? []).flatMap((_, k) => (above(rows[i], k) ? (mergeProblem(rows, i, k) ?? []) : []));
  return nos[0] ?? null;
}

/**
 * The new cell at place `k` of row line `i` in a merge down its column, by the lines of its table: it goes on with the
 * cell above it, or starts the merge the line below goes on with. `goesOn`: the table's own merge passes through it.
 */
export function mergeAt(rows: readonly RowLine[], i: number, k: number, goesOn = false): Merge | null {
  if (above(rows[i], k)) return "continue";
  return above(rows[i + 1], k) && !goesOn ? "restart" : null;
}

/** New cells' merges as an insert takes them (NewBlock.merges), or none. */
export const mergesOf = (cells: readonly (Merge | null)[]): { readonly merges?: (Merge | null)[] } =>
  cells.some((m) => m !== null) ? { merges: [...cells] } : {};

/**
 * The merges of a new column's cells at grid place `at`, one per base row: `paired`, the rows that stay, by the lines
 * `rows` of the table; a row the save deletes has none.
 */
export const columnMerges = (
  base: readonly BaseEntry[],
  paired: readonly Entry[],
  rows: readonly RowLine[],
  at: number,
): ReturnType<typeof mergesOf> =>
  mergesOf(
    base.map((b) => {
      const line = paired.find((e) => e.base?.anchor === b.anchor)?.line as RowLine | undefined;
      return line === undefined ? null : mergeAt(rows, rows.indexOf(line), at);
    }),
  );
