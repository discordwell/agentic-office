// Rows of a list that are the same row: by the values under some of its headings, compared as Excel's Remove Duplicates
// compares them, words with no regard to capitals.
import { dateSerial } from "@agentic-office/service/core/sheet-ops";
import { shownText } from "@agentic-office/service/core/regions";
import type { CellModel, WorkbookModel } from "@agentic-office/service/core/sml";
import type { ValueInput } from "@agentic-office/types";
import type { List } from "./lists.ts";

/** A value by what it is; "" for none. */
type Told = string;

export function ofCell(c: CellModel | undefined): Told {
  const v = c === undefined ? null : c.formula !== null || c.role !== "own" ? c.cached : c.input;
  switch (v?.kind) {
    case "number":
      return `n${v.n}`;
    case "text":
      return v.s.trim() === "" ? "" : `t${v.s.trim().toLowerCase()}`;
    case "bool":
      return `b${v.b}`;
    case "error":
      return `e${v.e}`;
    default:
      return "";
  }
}

export function ofGiven(v: ValueInput | undefined, date1904: boolean): Told {
  if (v === null || v === undefined) return "";
  if (typeof v === "number") return `n${v}`;
  if (typeof v === "boolean") return `b${v}`;
  if (typeof v === "string") return `t${v.trim().toLowerCase()}`;
  if ("text" in v) return v.text.trim() === "" ? "" : `t${v.text.trim().toLowerCase()}`;
  const day = "date" in v ? dateSerial(v.date, date1904) : null;
  return day === null ? "" : `n${day}`;
}

/** The rows of a list by what they hold under some headings; one with nothing under them is like no other. */
export class RowsBy {
  readonly #list: List;
  readonly #model: WorkbookModel;
  readonly #cols: readonly number[];
  readonly #rows = new Map<string, number>();
  /** Each row that is one before it again, with that one. */
  readonly again: { readonly row: number; readonly first: number }[] = [];

  constructor(model: WorkbookModel, list: List, cols: readonly number[]) {
    [this.#model, this.#list, this.#cols] = [model, list, cols];
    for (let row = list.first; row <= list.last; row++) {
      const key = this.#keyOf((col) => ofCell(list.at.cells.get(row, col)));
      const first = key === null ? undefined : this.#rows.get(key);
      if (first !== undefined) this.again.push({ row, first });
      else if (key !== null) this.#rows.set(key, row);
    }
  }

  #keyOf(told: (col: number) => Told): string | null {
    const all = this.#cols.map(told);
    return all.every((x) => x === "") ? null : JSON.stringify(all);
  }

  /** The row that holds what a given one does under the headings, or undefined; from then on the given one is `as`. */
  has(values: ReadonlyMap<number, ValueInput>, as: number): number | undefined {
    const key = this.#keyOf((col) => ofGiven(values.get(col), this.#model.date1904));
    const had = key === null ? undefined : this.#rows.get(key);
    if (key !== null && had === undefined) this.#rows.set(key, as);
    return had;
  }

  shown(row: number, col: number): string {
    const c = this.#list.at.cells.get(row, col);
    return c === undefined ? "" : shownText(c, this.#model).shown;
  }

  /** What a row holds under each other heading that the row kept does not, "Fee: 30 (27 there)". */
  only(row: number, kept: number): string[] {
    const { at, left, headings } = this.#list;
    return headings.flatMap((h, k) => {
      const col = left + k;
      const [a, b] = [at.cells.get(row, col), at.cells.get(kept, col)];
      if (ofCell(a) === "" || ofCell(a) === ofCell(b) || (a?.formula != null && a.formula.relative === b?.formula?.relative)) return [];
      const there = this.shown(kept, col);
      return [`${h.text === "" ? h.column : h.text}: ${this.shown(row, col)} (${there === "" ? "nothing" : there} in row ${kept})`];
    });
  }
}
