// A formula's expression tree over its tokens, for a rule that needs an operator's operands or a call's arguments
// (core/calc/reading-sites.ts). Excel's precedence, highest first: the range operator ":", negation and "@", "%" and
// the spill "#", "^", "*" and "/", "+" and "-", "&", then comparison. A union or an intersection gives no tree:
// core/calc already leaves a formula with either for Excel to work out. Nor does a formula whose parts stand too many
// one inside the other, as a sum of a thousand cells typed with plus signs: the rules that walk the tree, and the
// engine, would run out of stack, and with it the save.
import type { Token, Tokens } from "./syntax.ts";

/** Each node spans the tokens [from, to) of the list, with no space at either end. */
export type FormulaNode =
  | { readonly kind: "leaf"; readonly from: number; readonly to: number }
  | { readonly kind: "array"; readonly from: number; readonly to: number }
  | { readonly kind: "group"; readonly from: number; readonly to: number; readonly inner: Node }
  | {
      readonly kind: "call";
      readonly from: number;
      readonly to: number;
      /** As written, prefixes included. */
      readonly name: string;
      /** An argument left out, as in IF(A1,,2), is null. */
      readonly args: readonly (Node | null)[];
    }
  | {
      readonly kind: "prefix" | "postfix";
      readonly from: number;
      readonly to: number;
      readonly op: string;
      readonly arg: Node;
    }
  | {
      readonly kind: "binary";
      readonly from: number;
      readonly to: number;
      readonly op: string;
      readonly left: Node;
      readonly right: Node;
    };

type Node = FormulaNode;

const BINARY: Readonly<Record<string, number>> = {
  ":": 8,
  "^": 5,
  "*": 4,
  "/": 4,
  "+": 3,
  "-": 3,
  "&": 2,
  "=": 1,
  "<>": 1,
  "<": 1,
  ">": 1,
  "<=": 1,
  ">=": 1,
};
const PREFIX = 7;
const POSTFIX = 6;
const LEAVES: ReadonlySet<Token["kind"]> = new Set(["number", "string", "bool", "error", "ref"]);

/** Parts one inside the other that a tree holds, a call as four: past it there is none. */
const DEEPEST = 500;
const CALL = 4;

class Reader {
  #p = 0;
  #within = 0;
  /** How deep each node goes, kept where the formula is long enough to pass the limit. */
  readonly #depths: Map<Node, number> | null;
  /** Whether the formula was left for its depth. */
  deep = false;
  readonly #t: Tokens;
  /** The list's indexes of every token that is not a space. */
  readonly #at: readonly number[];

  constructor(t: Tokens) {
    this.#t = t;
    this.#at = t.list.flatMap((k, i) => (k.kind === "space" ? [] : [i]));
    this.#depths = this.#at.length * CALL > DEEPEST ? new Map() : null;
  }

  /** The node made over `parts`, or null where it is too deep. */
  #made(node: Node, parts: readonly (Node | null)[], weight = 1): Node | null {
    const depths = this.#depths;
    if (depths === null) return node;
    const depth = weight + parts.reduce((n, x) => Math.max(n, x === null ? 0 : (depths.get(x) ?? 0)), 0);
    depths.set(node, depth);
    this.deep ||= depth > DEEPEST;
    return this.deep ? null : node;
  }

  done(): boolean {
    return this.#p === this.#at.length;
  }

  #peek(): Token | undefined {
    const i = this.#at[this.#p];
    return i === undefined ? undefined : this.#t.list[i];
  }

  #op(k: Token | undefined): string | null {
    return k?.kind === "op" ? this.#t.text.slice(k.start, k.end) : null;
  }

  /** The list index of the token just read, and one past it. */
  #last(): number {
    return (this.#at[this.#p - 1] ?? 0) + 1;
  }

  expression(min: number): Node | null {
    this.deep ||= this.#within > DEEPEST;
    if (this.deep) return null;
    this.#within++;
    const node = this.#operators(min);
    this.#within--;
    return node;
  }

  #operators(min: number): Node | null {
    let left = this.#operand();
    while (left !== null) {
      const op = this.#op(this.#peek());
      if (op === null) break;
      if (op === "%" || op === "#") {
        if (POSTFIX < min) break;
        this.#p++;
        left = this.#made({ kind: "postfix", from: left.from, to: this.#last(), op, arg: left }, [left]);
        continue;
      }
      const prec = BINARY[op];
      if (prec === undefined || prec < min) break;
      this.#p++;
      const right = this.expression(prec + 1);
      if (right === null) return null;
      left = this.#made({ kind: "binary", from: left.from, to: right.to, op, left, right }, [left, right]);
    }
    return left;
  }

  #operand(): Node | null {
    const k = this.#peek();
    const from = this.#at[this.#p] ?? 0;
    this.#p++;
    if (k === undefined) return null;
    if (LEAVES.has(k.kind)) return { kind: "leaf", from, to: from + 1 };
    const op = this.#op(k);
    if (op === "-" || op === "+" || op === "@") {
      const arg = this.expression(PREFIX);
      return arg === null ? null : this.#made({ kind: "prefix", from, to: arg.to, op, arg }, [arg]);
    }
    if (k.kind === "open") {
      const inner = this.expression(0);
      if (inner === null || this.#peek()?.kind !== "close") return null;
      this.#p++;
      return this.#made({ kind: "group", from, to: this.#last(), inner }, [inner]);
    }
    if (k.kind === "brace_open") {
      while (this.#peek() !== undefined && this.#peek()?.kind !== "brace_close") this.#p++;
      this.#p++;
      return { kind: "array", from, to: this.#last() };
    }
    return k.kind === "func" ? this.#call(k, from) : null;
  }

  #call(k: Extract<Token, { kind: "func" }>, from: number): Node | null {
    if (this.#peek()?.kind !== "open") return null;
    this.#p++;
    const args: (Node | null)[] = [];
    if (this.#peek()?.kind === "close") {
      this.#p++;
      return { kind: "call", from, to: this.#last(), name: k.name, args };
    }
    for (;;) {
      const next = this.#peek()?.kind;
      const arg = next === "comma" || next === "close" ? null : this.expression(0);
      if (arg === null && next !== "comma" && next !== "close") return null;
      args.push(arg);
      const end = this.#peek()?.kind;
      this.#p++;
      if (end === "close")
        return this.#made({ kind: "call", from, to: this.#last(), name: k.name, args }, args, CALL);
      if (end !== "comma") return null;
    }
  }
}

/** Whether the formula's parts stand too many one inside the other for a tree, or for the engine to work it out. */
export function tooDeep(t: Tokens): boolean {
  if (t.list.length * CALL <= DEEPEST) return false;
  const r = new Reader(t);
  r.expression(0);
  return r.deep;
}

/** The formula's tree, or null where it is no expression this reads: a union, an intersection, a fault, or too deep. */
export function expressionOf(t: Tokens): FormulaNode | null {
  const r = new Reader(t);
  const node = r.expression(0);
  return node !== null && r.done() ? node : null;
}
