// The shape of a formula's result, read from its expression over the shapes of the cells it reads.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { rangeOf } from "../../calc/ranges.ts";
import {
  expressionOf,
  functionName,
  tokenizeFormula,
  type FormulaNode,
  type SheetNames,
  type Tokens,
} from "../../formula/index.ts";
import type { FormulaInfo, WorkbookModel } from "../../sml/index.ts";
import { FUNCTIONS, type Arg, type Reads } from "./functions.ts";
import { added, MIXED, NONE, over, PLAIN, times, TYPED, type Shape } from "./shape.ts";

export interface Book {
  readonly model: WorkbookModel;
  readonly sheets: SheetNames;
  /** The shape of the numbers a range holds. */
  readonly inRange: (r: RangeAt) => Shape;
}

const COMPARES: ReadonlySet<string> = new Set(["=", "<>", "<", ">", "<=", ">="]);

class Reader implements Reads {
  readonly #book: Book;
  readonly #at: CellAt;
  readonly #tokens: Tokens;
  readonly #refs: FormulaInfo["refs"];

  constructor(book: Book, at: CellAt, tokens: Tokens, refs: FormulaInfo["refs"]) {
    this.#book = book;
    this.#at = at;
    this.#tokens = tokens;
    this.#refs = refs;
  }

  shape(n: Arg): Shape {
    if (n === null || n === undefined) return NONE;
    switch (n.kind) {
      case "leaf":
        return this.#leaf(n);
      case "array":
        return TYPED;
      case "group":
        return this.shape(n.inner);
      case "prefix":
        return this.shape(n.arg);
      case "postfix":
        return n.op === "%" ? TYPED : MIXED;
      case "binary":
        return this.#binary(n);
      case "call":
        return FUNCTIONS.get(functionName(n.name))?.(n.args, this) ?? MIXED;
    }
  }

  line(n: Arg, k: Arg, by: "col" | "row"): Shape {
    const r = n?.kind === "leaf" ? this.#range(n) : null;
    if (r === null) return MIXED;
    const line = this.typed(k);
    if (line === null || line === 0) return this.#book.inRange(r);
    const [col, row] = [r.left + line - 1, r.top + line - 1];
    return this.#book.inRange(
      by === "col" ? { ...r, left: col, right: col } : { ...r, top: row, bottom: row },
    );
  }

  typed(n: Arg): number | null {
    const t = n?.kind === "leaf" ? this.#tokens.list[n.from] : undefined;
    return t?.kind === "number" ? Number(this.#tokens.text.slice(t.start, t.end)) : null;
  }

  #leaf(n: FormulaNode): Shape {
    const kind = this.#tokens.list[n.from]?.kind;
    if (kind === "number") return TYPED;
    if (kind !== "ref") return NONE;
    const r = this.#range(n);
    return r === null ? MIXED : this.#book.inRange(r);
  }

  #range(n: FormulaNode): RangeAt | null {
    const start = this.#tokens.list[n.from]?.start;
    const ref = this.#refs.find((f) => f.span[0] === start);
    return ref === undefined
      ? null
      : rangeOf(this.#book.model, this.#book.sheets, ref, this.#at);
  }

  #binary(n: Extract<FormulaNode, { kind: "binary" }>): Shape {
    if (COMPARES.has(n.op)) return TYPED;
    if (n.op === "&") return NONE;
    const [a, b] = [this.shape(n.left), this.shape(n.right)];
    switch (n.op) {
      case "+":
        return added(a, b, false);
      case "-":
        return added(a, b, true);
      case "*":
        return times(a, b);
      case "/":
        return over(a, b);
      case "^":
        return a.is === "mixed" || (a.is === "form" && a.form.kind === "unit") ? MIXED : PLAIN;
      default:
        return MIXED;
    }
  }
}

export function resultShape(book: Book, at: CellAt, f: FormulaInfo): Shape {
  const t = f.parsed ? tokenizeFormula(f.stored) : null;
  const root = t?.ok === true ? expressionOf(t.tokens) : null;
  return t?.ok === true && root !== null
    ? new Reader(book, at, t.tokens, f.refs).shape(root)
    : MIXED;
}
