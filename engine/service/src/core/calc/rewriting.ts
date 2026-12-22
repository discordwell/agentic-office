// A formula written anew for the engine: each call a rule knows, as the engine computes what Excel shows for it, and
// everything about it as it stands, the arguments of a call by the same rules.
import type { CellValue } from "@agentic-office/contracts";
import { columnLetters, quoteSheet, type CellAt, type RangeAt } from "@agentic-office/types";
import {
  expressionOf,
  functionName,
  tokenizeFormula,
  type FormulaNode,
  type Tokens,
} from "../formula/index.ts";
import { lifted, liftsOf, type Lifts, type Takes } from "./lift-engine.ts";
import { childrenOf, literalValue, Places, type CallNode, type Source } from "./sources.ts";

/** A call as the engine is handed it, or null for the call as it stands. */
export type Rule = (call: CallNode, r: Rewriting) => string | null;
export type OperatorNode = Exclude<FormulaNode, { readonly kind: "leaf" | "array" | "group" | "call" }>;
/** An operator and its sides as the engine is handed them, or null for them as they stand. */
export type OperatorRule = (n: OperatorNode, r: Rewriting) => string | null;
export interface Rules {
  readonly calls: ReadonlyMap<string, Rule>;
  readonly operator: OperatorRule;
  /** The formula's last operation, in a cell where it leaves a crumb. */
  readonly last: OperatorRule;
}
/** Stands in the engine's formula for a value left for Excel. */
export const LEFT = "#NULL!";
/** The functions that give another value for an error of their first argument. */
export const HIDES: ReadonlySet<string> = new Set(
  "IFERROR ISERROR ISERR ISNA ISNUMBER ISTEXT ISNONTEXT ISLOGICAL".split(" "),
);
/** `other` of a value by its name, but the error LEFT where that value is it. */
export const pastLeft = (value: string, other: string): string =>
  `IF(IFERROR(ERROR.TYPE(${value}),0)=1,${value},${other})`;
/** The operators that give TRUE or FALSE. */
export const COMPARES: ReadonlySet<string> = new Set(["=", "<>", "<", ">", "<=", ">="]);

const inBraces = (v: CellValue): string => {
  if (v.kind === "number") return String(v.n).toUpperCase();
  if (v.kind === "text") return `"${v.s.replaceAll('"', '""')}"`;
  return v.kind === "bool" ? String(v.b).toUpperCase() : v.e;
};

export class Rewriting {
  readonly places: Places;
  readonly t: Tokens;
  readonly at: CellAt;
  /** Whether the formula is a dynamic array, in which a function of one value takes each of several. */
  readonly array: boolean;
  readonly #rules: Rules;
  #names = 0;
  readonly #prefix: string;
  /** The calls that take several values one by one. */
  #lifts: Lifts = { calls: new Map(), lists: new Set() };
  #refused: string | null = null;
  #leaves: string | null = null;

  constructor(
    places: Places,
    t: Tokens,
    at: CellAt,
    array: boolean,
    rules: Rules,
    prefix = "ao_v",
  ) {
    this.places = places;
    this.t = t;
    this.at = at;
    this.array = array;
    this.#prefix = prefix;
    this.#rules = rules;
  }

  /**
   * The formula's text as the engine is handed it, at a place that takes `at` of several values; `crumb`: its last
   * operation leaves one (last-sum.ts).
   */
  whole(root: FormulaNode, at: Takes, crumb = false): string {
    this.#lifts = liftsOf(root, this, at);
    const last = crumb && root.kind === "binary" ? this.#rules.last(root, this) : null;
    return last ?? this.text(root);
  }

  /** Another formula's text as the engine is handed it, in place of a call of this one. */
  #again(text: string, at: Takes): string {
    const tokenized = tokenizeFormula(text);
    const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
    if (!tokenized.ok || root === null) return text;
    const r = new Rewriting(this.places, tokenized.tokens, this.at, this.array, this.#rules, `${this.name()}_`);
    const out = r.whole(root, at);
    this.#refused ??= r.refused;
    this.#leaves ??= r.leaves;
    return out;
  }

  /** The node's text, each call in it as the engine is handed it. */
  text(n: FormulaNode): string {
    const own = this.#own(n);
    if (own != null) return own;
    let out = "";
    let at = this.#start(n);
    for (const c of childrenOf(n)) {
      out += this.t.text.slice(at, this.#start(c)) + this.text(c);
      at = this.#end(c);
    }
    return out + this.t.text.slice(at, this.#end(n));
  }

  /** The node's text as the formula has it, each of some nodes in it as `other` writes it. */
  written(n: FormulaNode, other: ReadonlyMap<FormulaNode, string>): string {
    const own = other.get(n);
    if (own !== undefined) return own;
    let out = "";
    let at = this.#start(n);
    for (const c of childrenOf(n)) {
      out += this.t.text.slice(at, this.#start(c)) + this.written(c, other);
      at = this.#end(c);
    }
    return out + this.t.text.slice(at, this.#end(n));
  }

  #own(n: FormulaNode): string | null | undefined {
    const lift = n.kind === "call" ? this.#lifts.calls.get(n) : undefined;
    if (n.kind === "call" && lift !== undefined)
      return lifted(n, lift, this, (text, value, list) => {
        const one = this.#again(text, lift.takes);
        const hides = HIDES.has(functionName(n.name)) && lift.each[0] === n.args[0] && list.includes(LEFT);
        return hides ? pastLeft(value, one) : one;
      });
    if (n.kind === "call") return this.#rules.calls.get(functionName(n.name))?.(n, this);
    const operator = n.kind === "binary" || n.kind === "postfix" || n.kind === "prefix";
    return operator ? this.#rules.operator(n, this) : null;
  }

  #start(n: FormulaNode): number {
    return this.t.list[n.from]?.start ?? 0;
  }

  #end(n: FormulaNode): number {
    return this.t.list[n.to - 1]?.end ?? 0;
  }

  /** Why this formula's value is left for Excel, or null. */
  get refused(): string | null {
    return this.#refused;
  }

  /** The call as it stands, in a formula whose value is left for Excel: no form of the engine's gives it. */
  refuse(why: string): null {
    this.#refused ??= why;
    return null;
  }

  /**
   * The error a formula gives in place of a value the engine works out otherwise than Excel, where only the values it
   * reads tell: a cell that holds it is left for Excel (readings.ts). No other formula ao hands the engine gives it.
   */
  leave(why: string): string {
    this.#leaves ??= why;
    return LEFT;
  }

  /** Why this formula's value is left for Excel where it is the error LEFT. */
  get leaves(): string | null {
    return this.#leaves;
  }

  /** The value written out or typed into the one cell an expression names; null for one worked out. */
  typed(n: FormulaNode): CellValue | null {
    const written = literalValue(n, this.t);
    if (written !== null) return written;
    const s = this.source(n);
    if (s?.kind !== "cells" || s.range.top !== s.range.bottom || s.range.left !== s.range.right) return null;
    const c = this.places.cell(s.range);
    if (c === null) return { kind: "text", s: "" };
    return c.role === "own" && c.formula === null ? (c.cached ?? { kind: "text", s: "" }) : null;
  }

  /** The cells or the braces an expression of this formula names. */
  source(n: FormulaNode): Source | null {
    return this.places.source(n, this.t, this.at);
  }

  /** Whether an expression of this formula is several values. */
  many(n: FormulaNode): boolean {
    return this.places.many(n, this.t, this.at);
  }

  /** Whether an argument of a call is several values the formula works out, or a list in braces, taken as several. */
  listed(arg: FormulaNode): boolean {
    return this.#lifts.lists.has(arg);
  }

  /** A list as the engine is handed it: its cells, or its values in braces. */
  list(s: Source): string {
    return s.kind === "cells"
      ? this.area(s.range)
      : `{${s.rows.map((r) => r.map(inBraces).join(",")).join(";")}}`;
  }

  area(r: RangeAt): string {
    const sheet = this.places.model.sheets.find((s) => s.key === r.sheet)?.name ?? "";
    return `${quoteSheet(sheet)}!$${columnLetters(r.left)}$${r.top}:$${columnLetters(r.right)}$${r.bottom}`;
  }

  /** A name of the engine's formula alone, used for one value of it. */
  name(): string {
    this.#names++;
    return `${this.#prefix}${this.#names}`;
  }
}
