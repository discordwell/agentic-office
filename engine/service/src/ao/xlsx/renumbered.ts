// A row line written with the number the file's inserts and deletes give its row, where the folder keeps the numbers
// it shows: `8 | Moths | T60` under `insert 1 row after 6`, the folder having shown `7 | Moths | T60`. Word for word
// the row's line, it is read as that row's, which the save then moves; read as written, the row would be deleted and
// its words written one row lower, and a name or a rule over the row would lose it.
import { mapped, type Moving } from "./changed.ts";
import { same } from "./diff-ctx.ts";
import type { Parsed } from "./parse.ts";
import type { SheetLayout } from "./sheet.ts";

/** Why a row line standing below one of a later row is not read as its row moved, and what sorts rows. */
export const ROW_MOVED =
  "rows are not moved by moving their lines: this row stays where it is. To sort rows, leave the numbers in their order and move what stands after each number, a formula of a cell's own naming its new row's cells";

type Row = Extract<Parsed, { kind: "row" }>;

const sameCells = (a: readonly string[], b: readonly string[]): boolean =>
  Array.from({ length: Math.max(a.length, b.length) }, (_, k) => k).every((k) =>
    same(a[k] ?? "", b[k] ?? ""),
  );

/** The file's insert and delete lines. */
const opsOf = (parsed: readonly Parsed[]): Moving[] =>
  parsed.flatMap((p): Moving[] => {
    if (p.kind !== "structure") return [];
    const o = p.op;
    return [o.verb === "insert" ? { kind: "insert", ...o } : { kind: "delete", ...o }];
  });

/** The layout's row a line renumbers: the one the file's inserts and deletes move to its number, with its words. */
function renumbers(
  p: Row,
  rows: ReadonlyMap<number, readonly string[]>,
  ops: readonly Moving[],
): number | null {
  const own = rows.get(p.row);
  if (own !== undefined && sameCells(own, p.cells)) return null;
  for (const [row, cells] of rows)
    if (row !== p.row && mapped(row, "rows", ops) === p.row && sameCells(cells, p.cells))
      return row;
  return null;
}

/**
 * The file's lines with each renumbered row line read as the line of the row it renumbers, and what the receipt says
 * of each. A row the file names on a line of its own keeps that line; a line that fills an inserted row is none.
 */
export function renumberedBack(
  path: string,
  parsed: readonly Parsed[],
  base: SheetLayout,
  fills: ReadonlyMap<number, unknown>,
): { readonly parsed: Parsed[]; readonly notes: string[] } {
  const ops = opsOf(parsed);
  if (ops.length === 0) return { parsed: [...parsed], notes: [] };
  const rows = new Map(
    [...base.entries.values()].flatMap((e) =>
      e.kind === "row" ? [[e.row, e.cells] as const] : [],
    ),
  );
  const lines = parsed.filter((p): p is Row => p.kind === "row" && !fills.has(p.line));
  const to = new Map(
    lines.flatMap((p) => {
      const row = renumbers(p, rows, ops);
      return row === null ? [] : [[p.line, row] as const];
    }),
  );
  const claimed = new Set(lines.flatMap((p) => (to.has(p.line) ? [] : [p.row])));
  const notes: string[] = [];
  const out = parsed.map((p): Parsed => {
    const row = to.get(p.line);
    if (p.kind !== "row" || row === undefined || claimed.has(row)) return p;
    claimed.add(row);
    const text = `${p.row} | ${p.cells.join(" | ")}`;
    notes.push(
      `${path} line ${p.line}, ${text}, is read as row ${row}'s line, which this save moves to ${p.row}: under an insert or a delete line, write each row by the number the folder shows`,
    );
    return { ...p, row };
  });
  return { parsed: out, notes };
}
