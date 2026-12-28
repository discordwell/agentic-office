// The rows of a piece of a sheet as its text has them: where each row's element and its number stand, and those of its
// cells and formulas. For a piece that every program writes so (scan.ts), whose cells' places are known; any other is gone
// through by its tokens.
import type { Columns } from "../sml/index.ts";

export interface Place {
  readonly from: number;
  readonly to: number;
}
export interface RowPlace extends Place {
  readonly row: number;
  /** Where its number stands. */
  readonly number: Place;
  /** Its cells, by their places in the columns: from the first to the one behind the last. */
  readonly first: number;
  readonly end: number;
}
interface Tag {
  /** Behind its ">". */
  readonly end: number;
  readonly isClosed: boolean;
  /** The value of the attribute asked for. */
  readonly value: Place | null;
}

const [GT, SLASH, SPACE, EQ] = [0x3e, 0x2f, 0x20, 0x3d];
const isSpace = (c: number): boolean => c === SPACE || c === 0x0a || c === 0x0d || c === 0x09;

/** The tag that begins at `from`, and where the attribute `name` of it has its value. */
function tagAt(s: string, from: number, name: string): Tag {
  let at = from + 1;
  for (let c = s.charCodeAt(at); !isSpace(c) && c !== GT && c !== SLASH; c = s.charCodeAt(at)) at++;
  let value: Place | null = null;
  for (;;) {
    while (isSpace(s.charCodeAt(at))) at++;
    const c = s.charCodeAt(at);
    if (c === GT) return { end: at + 1, isClosed: false, value };
    if (c === SLASH) return { end: at + 2, isClosed: true, value };
    const equals = s.indexOf("=", at);
    const to = s.indexOf(s.charAt(equals + 1), equals + 2);
    if (equals < 0 || to < 0) throw new RangeError("a piece of rows is not as it was read");
    if (s.slice(at, equals) === name) value = { from: equals + 2, to };
    at = to + 1;
  }
}

/** A piece's text with the places of what its columns hold. */
export class PieceText {
  readonly text: string;
  readonly columns: Columns;
  readonly #row: string;
  /** From a cell's start to the name of its first attribute. */
  readonly #toName: number;

  constructor(text: string, columns: Columns) {
    this.text = text;
    this.columns = columns;
    this.#row = /<(?:[A-Za-z_][\w.-]*:)?row/u.exec(text)?.[0] ?? "<row";
    this.#toName = this.#row.length - 1;
  }

  *rows(): Generator<RowPlace> {
    const { text, columns } = this;
    let k = 0;
    for (let from = text.indexOf(this.#row); from >= 0; ) {
      const tag = tagAt(text, from, "r");
      const number = tag.value;
      if (number === null) throw new RangeError("a row has no number");
      const row = Number(text.slice(number.from, number.to));
      const holds = columns.rows[k] === row;
      const [first, end] = holds ? [columns.first[k] ?? 0, columns.first[k + 1] ?? 0] : [0, 0];
      if (holds) k++;
      const inside = holds ? (columns.ends[end - 1] ?? tag.end) : tag.end;
      const to = tag.isClosed ? tag.end : text.indexOf(">", text.indexOf("</", inside)) + 1;
      yield { row, from, to, number, first, end };
      from = text.indexOf(this.#row, to);
    }
  }

  /** Where a cell's address stands. */
  address(n: number): Place {
    const { text } = this;
    const start = this.columns.starts[n] ?? 0;
    const at = start + this.#toName;
    if (text.charCodeAt(at) === 0x72 && text.charCodeAt(at + 1) === EQ) return { from: at + 3, to: text.indexOf(text.charAt(at + 2), at + 3) };
    const { value } = tagAt(text, start, "r");
    if (value === null) throw new RangeError("a cell has no address");
    return value;
  }

  /** What an attribute of the cell says; null where it has none of the name. */
  said(n: number, name: string): string | null {
    const { value } = tagAt(this.text, this.columns.starts[n] ?? 0, name);
    return value === null ? null : this.text.slice(value.from, value.to);
  }

  #formula(n: number, name: string): Tag {
    let at = tagAt(this.text, this.columns.starts[n] ?? 0, "").end;
    while (isSpace(this.text.charCodeAt(at))) at++;
    return tagAt(this.text, at, name);
  }

  /** Where the text of a cell's formula stands, one that has a text. */
  formula(n: number): Place {
    const { end } = this.#formula(n, "");
    return { from: end, to: this.text.indexOf("<", end) };
  }

  /** Where an attribute of the cell's formula has its value. */
  ofFormula(n: number, name: string): Place | null {
    return this.#formula(n, name).value;
  }
}
