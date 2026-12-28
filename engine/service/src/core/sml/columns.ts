// The cells of a piece of a sheet's rows as columns of plain numbers: what a cell holds takes some twenty bytes, and a
// sheet of two million cells is read without an object for each. store.ts makes the cells asked for out of them.
import type { RawFormula } from "./formulas.ts";
import type { LineProps } from "./model.ts";

/** What the low bits of a cell's kind say it holds: nothing, a number, a shared string by its index, a text, a truth value or an error. */
export const HOLDS = { nothing: 0, number: 1, shared: 2, text: 3, bool: 4, error: 5 } as const;
export const HOLDS_BITS = 7;
export const FORMULA = 8;
/** An inline text with runs of their own fonts. */
export const RICH = 16;
/** It names cell metadata or value metadata. */
export const META = 32;

export interface Meta {
  readonly cm: number | null;
  readonly vm: number | null;
}

interface Held {
  /** Its rows and cells are written in order, each with its address. */
  readonly isInOrder: boolean;
  /** The first and the last row there is, with cells or none; 0 for no row. */
  readonly top: number;
  readonly bottom: number;
  /** The rows that hold a cell, in order, and where each one's cells begin: one more at the end. */
  readonly rows: Uint32Array;
  readonly first: Uint32Array;
  /** By cell, in order: its column, its xf, its kind and its value, and where its element stands in the piece. */
  readonly cols: Uint16Array;
  readonly xfs: Int32Array;
  readonly kinds: Uint8Array;
  /** The number, 1 or 0, or an index: of a shared string, in `texts`, or in ERROR_VALUES. */
  readonly values: Float64Array;
  readonly starts: Uint32Array;
  readonly ends: Uint32Array;
  readonly texts: readonly string[];
  readonly formulas: ReadonlyMap<number, RawFormula>;
  readonly metas: ReadonlyMap<number, Meta>;
  readonly props: readonly (readonly [row: number, props: LineProps])[];
  readonly byHand: readonly number[];
}

export class Columns {
  readonly isInOrder: boolean;
  readonly top: number;
  readonly bottom: number;
  readonly rows: Uint32Array;
  readonly first: Uint32Array;
  readonly cols: Uint16Array;
  readonly xfs: Int32Array;
  readonly kinds: Uint8Array;
  readonly values: Float64Array;
  readonly starts: Uint32Array;
  readonly ends: Uint32Array;
  readonly texts: readonly string[];
  readonly formulas: ReadonlyMap<number, RawFormula>;
  readonly metas: ReadonlyMap<number, Meta>;
  readonly props: Held["props"];
  readonly byHand: readonly number[];
  #said: ReadonlyMap<number, LineProps> | null = null;

  constructor(held: Held) {
    this.isInOrder = held.isInOrder;
    this.top = held.top;
    this.bottom = held.bottom;
    this.rows = held.rows;
    this.first = held.first;
    this.cols = held.cols;
    this.xfs = held.xfs;
    this.kinds = held.kinds;
    this.values = held.values;
    this.starts = held.starts;
    this.ends = held.ends;
    this.texts = held.texts;
    this.formulas = held.formulas;
    this.metas = held.metas;
    this.props = held.props;
    this.byHand = held.byHand;
  }

  get count(): number {
    return this.cols.length;
  }

  /** The place of a row among those that hold a cell; -1 for another. */
  rowAt(row: number): number {
    let [low, high] = [0, this.rows.length - 1];
    while (low <= high) {
      const mid = (low + high) >> 1;
      const r = this.rows[mid] ?? 0;
      if (r === row) return mid;
      if (r < row) low = mid + 1;
      else high = mid - 1;
    }
    return -1;
  }

  /** What a row says of itself, its height and its look; null for one like any other. */
  saidOf(row: number): readonly [LineProps, isByHand: boolean] | null {
    if (this.props.length === 0) return null;
    this.#said ??= new Map(this.props);
    const own = this.#said.get(row);
    return own === undefined ? null : [own, this.byHand.includes(row)];
  }

  /** The place of a cell among all; -1 for one the piece does not hold. */
  cellAt(row: number, col: number): number {
    const k = this.rowAt(row);
    return k < 0 ? -1 : this.cellIn(k, col);
  }

  /** The place of a cell of the row at place `k` among those that hold one; -1 for one it does not hold. */
  cellIn(k: number, col: number): number {
    let [low, high] = [this.first[k] ?? 0, (this.first[k + 1] ?? 0) - 1];
    while (low <= high) {
      const mid = (low + high) >> 1;
      const c = this.cols[mid] ?? 0;
      if (c === col) return mid;
      if (c < col) low = mid + 1;
      else high = mid - 1;
    }
    return -1;
  }
}
