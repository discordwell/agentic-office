// A column named with no table before it, [@Rate] or [Rate], is one of the table its cell stands in. Excel's file holds
// the table's name before every such reference, so a formula takes it when it is written. This row of a table,
// Prices[@Rate], is one of the table's data rows: in a row it does not have, Excel shows #VALUE!.
import type { CellAt, RangeAt } from "@agentic-office/types";
import type { Token, Tokens } from "../formula/index.ts";
import { readStructured } from "../formula/structured.ts";
import type { WorkbookModel } from "../sml/index.ts";

/** The tables a batch makes, by name, folded: each name as given, and the range it is made on. */
export type TablesComing = ReadonlyMap<string, { readonly name: string; readonly range: RangeAt }>;

/** Whether a token names columns with no table before them. */
export const nameless = (k: Token): boolean =>
  k.kind === "ref" && k.target.kind === "structured" && k.target.table === "";

/** The name of the table a cell stands in, one the same batch makes among them; null in none. */
function tableAt(model: WorkbookModel, at: CellAt, coming: TablesComing): string | null {
  const tables = [...model.sheets.flatMap((s) => s.tables), ...coming.values()];
  const own = tables.find(
    ({ range: r }) =>
      r.sheet === at.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right,
  );
  return own?.name ?? null;
}

/** The formula with its own table's name before each column named with none; as it is in a cell of no table. */
export function withOwnTable(t: Tokens, model: WorkbookModel, at: CellAt, coming: TablesComing): string {
  const places = t.list.filter(nameless);
  const name = places.length === 0 ? null : tableAt(model, at, coming);
  if (name === null) return t.text;
  let out = "";
  let from = 0;
  for (const k of places) {
    out += t.text.slice(from, k.start) + name;
    from = k.start;
  }
  return out + t.text.slice(from);
}

/** The first token that reads this row of a table in a row of `rows` the table has no data in; null for none. */
export function offItsRows(
  t: Tokens,
  model: WorkbookModel,
  rows: readonly [number, number],
  coming: TablesComing,
): Token | null {
  const dataOf = (table: string): readonly [number, number] | null => {
    const n = table.toLowerCase();
    const made = coming.get(n);
    if (made !== undefined) return [made.range.top + 1, made.range.bottom];
    const own = model.sheets.flatMap((s) => s.tables).find((x) => x.name.toLowerCase() === n);
    return own === undefined
      ? null
      : [own.range.top + (own.header ? 1 : 0), own.range.bottom - (own.totals ? 1 : 0)];
  };
  const off = t.list.find((k) => {
    if (k.kind !== "ref" || k.target.kind !== "structured") return false;
    if (readStructured(k.target.body)?.item !== "this_row") return false;
    const data = dataOf(k.target.table);
    return data !== null && (rows[0] < data[0] || rows[1] > data[1]);
  });
  return off ?? null;
}
