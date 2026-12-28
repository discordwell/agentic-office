// The properties of a sheet's rows, each piece's (columns.ts) by itself: a sheet may give every one of its rows a height.
import type { Columns } from "./columns.ts";
import type { LineProps } from "./model.ts";
import { once } from "./once.ts";

const mapOf = (c: Columns): ReadonlyMap<number, LineProps> => once(c, "props", [], () => new Map(c.props));

class RowProps implements ReadonlyMap<number, LineProps> {
  readonly #pieces: readonly Columns[];
  readonly size: number;

  constructor(pieces: readonly Columns[]) {
    this.#pieces = pieces;
    this.size = pieces.reduce((n, c) => n + mapOf(c).size, 0);
  }

  get(row: number): LineProps | undefined {
    let [low, high] = [0, this.#pieces.length - 1];
    while (low < high) {
      const mid = (low + high) >> 1;
      if ((this.#pieces[mid]?.bottom ?? 0) < row) low = mid + 1;
      else high = mid;
    }
    const piece = this.#pieces[low];
    return piece === undefined ? undefined : mapOf(piece).get(row);
  }

  has(row: number): boolean {
    return this.get(row) !== undefined;
  }

  *entries(): MapIterator<[number, LineProps]> {
    for (const c of this.#pieces) yield* mapOf(c).entries();
  }

  *keys(): MapIterator<number> {
    for (const c of this.#pieces) yield* mapOf(c).keys();
  }

  *values(): MapIterator<LineProps> {
    for (const c of this.#pieces) yield* mapOf(c).values();
  }

  [Symbol.iterator](): MapIterator<[number, LineProps]> {
    return this.entries();
  }

  forEach(each: (value: LineProps, key: number, map: ReadonlyMap<number, LineProps>) => void): void {
    for (const [row, props] of this.entries()) each(props, row, this);
  }
}

const NONE: ReadonlyMap<number, LineProps> = new Map();

export function rowProps(pieces: readonly Columns[]): ReadonlyMap<number, LineProps> {
  const own = pieces.filter((c) => c.props.length > 0);
  const [only] = own;
  return only === undefined ? NONE : own.length === 1 ? mapOf(only) : new RowProps(pieces);
}
