// What a typed formula names of the workbook's tables, in the words a file holds: the name of the table a cell stands
// in before a column named with none, [@Rate], and each column as its header spells it. A column the table does not
// have is refused, and so is this row of a table, Prices[@Rate], in a row it has no data in, where Excel shows #VALUE!.
import type { RefusalReason } from "@agentic-office/contracts";
import type { CellAt, RangeAt } from "@agentic-office/types";
import { byNearness } from "../constructs/bookmarks.ts";
import type { Token, Tokens } from "../formula/index.ts";
import { printStructured, readStructured } from "../formula/structured.ts";
import type { TableModel, WorkbookModel } from "../sml/index.ts";

/** A table a formula may read, of the workbook or one the same batch makes. */
export interface NamedTable {
  readonly name: string;
  readonly range: RangeAt;
  /** Its first and last row of data. */
  readonly data: readonly [number, number];
  /** Its headers; null for one the batch has yet to work out. */
  readonly columns: readonly (string | null)[];
}
/** The tables a batch makes, by name, folded. */
export type TablesComing = ReadonlyMap<string, NamedTable>;

type Structured = Extract<Token, { kind: "ref" }> & {
  readonly target: Extract<Extract<Token, { kind: "ref" }>["target"], { kind: "structured" }>;
};
const isStructured = (k: Token): k is Structured => k.kind === "ref" && k.target.kind === "structured";

/** A table part writes a header's line break as _x000a_. */
const headerOf = (name: string): string =>
  name.replace(/_x([\da-f]{4})_/giu, (_m, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)));

const ofModel = (t: TableModel): NamedTable => ({
  name: t.name,
  range: t.range,
  data: [t.range.top + (t.header ? 1 : 0), t.range.bottom - (t.totals ? 1 : 0)],
  columns: t.columns.map((c) => headerOf(c.name)),
});

const holds = ({ range: r }: NamedTable, at: CellAt): boolean =>
  r.sheet === at.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right;

/** The tables of the workbook and those the batch makes, as a formula names them. */
export class Tables {
  readonly #all: readonly NamedTable[];

  constructor(model: WorkbookModel, coming: TablesComing) {
    this.#all = [...model.sheets.flatMap((s) => s.tables.map(ofModel)), ...coming.values()];
  }

  #named(name: string): NamedTable | undefined {
    const n = name.toLowerCase();
    return this.#all.find((t) => t.name.toLowerCase() === n);
  }

  /** The formula in the file's words. What no table has stays as typed. */
  spelled(t: Tokens, at: CellAt): string {
    let out = "";
    let from = 0;
    for (const k of t.list) {
      if (!isStructured(k)) continue;
      const { table, body } = k.target;
      const own = table === "" ? this.#all.find((x) => holds(x, at)) : this.#named(table);
      const read = readStructured(body);
      if (own === undefined || read === null) continue;
      const as = (name: string | null): string | null => (name === null ? null : (headerLike(own, name) ?? name));
      const brackets = printStructured({ item: read.item, column: as(read.column), toColumn: as(read.toColumn) });
      out += t.text.slice(from, k.end - table.length - body.length) + own.name + brackets;
      from = k.end;
    }
    return out + t.text.slice(from);
  }

  /** Why a reference to a table there is cannot be written at `at`, or down to the row `last`; null where it can. */
  refused(k: Token, formula: string, at: CellAt, last: number, address: string): RefusalReason | null {
    if (!isStructured(k)) return null;
    const { table, body } = k.target;
    const invalid = (problem: string): RefusalReason => ({
      code: "formula_invalid",
      at: address,
      formula,
      position: k.start + 1,
      problem,
    });
    if (table === "") return invalid("column_of_no_table");
    const own = this.#named(table);
    if (own === undefined) return null;
    const read = readStructured(body);
    if (read === null) return invalid("part_of_a_table");
    const lacked = [read.column, read.toColumn].find((c) => c !== null && lacks(own, c));
    if (lacked != null) {
      const headers = own.columns.flatMap((c) => c ?? []);
      const near = headers.length > MANY ? byNearness(lacked, headers) : headers;
      return { code: "column_not_found", key: `${own.name}[${lacked}]`, headers: near, at: address };
    }
    const off = read.item === "this_row" && (at.row < own.data[0] || last > own.data[1]);
    return off ? invalid("row_the_table_has_not") : null;
  }
}

/** More headers than this are named nearest first. */
const MANY = 12;

const folded = (name: string): string => name.trim().replace(/\s+/gu, " ").toLowerCase();

/** The table's header a typed column name spells, whatever its case and spaces. */
function headerLike(t: NamedTable, name: string): string | undefined {
  const headers = t.columns.flatMap((c) => c ?? []);
  return headers.find((h) => h === name) ?? headers.find((h) => folded(h) === folded(name));
}

const lacks = (t: NamedTable, name: string): boolean =>
  headerLike(t, name) === undefined && !t.columns.includes(null);
