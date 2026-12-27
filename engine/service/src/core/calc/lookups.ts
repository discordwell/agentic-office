// What each MATCH, LOOKUP, VLOOKUP and HLOOKUP of a formula searches: the value it looks for, whether it takes the
// nearest value or the value itself, and the one line of cells it runs along, down to the last filled cell of the
// sheet. lookup-engine.ts hands the engine a search of that line that answers as Excel's does, and lookup-order.ts
// tells where Excel's own answer is not settled by the cells.
import type { CellAt } from "@agentic-office/types";
import {
  expressionOf,
  functionName,
  tokenizeFormula,
  type FormulaNode,
  type Tokens,
} from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { takes, type Takes } from "./lift-engine.ts";
import type { Guard } from "./reading-sites.ts";
import {
  childrenOf,
  edgeOf,
  heightOf,
  inner,
  isLine,
  lengthOf,
  literalValue,
  Places,
  widthOf,
  type Axis,
  type CallNode,
  type Source,
} from "./sources.ts";

/** The nearest value below or above, or the value itself. */
export type Way = "below" | "above" | "exact";
export type LookupFunction = "MATCH" | "LOOKUP" | "VLOOKUP" | "HLOOKUP";

export interface Lookup {
  readonly node: CallNode;
  readonly fn: LookupFunction;
  readonly key: FormulaNode;
  /** The value to look for is several cells, which Excel reads as the one in the formula's own row or column. */
  readonly many: boolean;
  /** It stands in SUMPRODUCT or another function that has Excel take each of them (lift-engine.ts). */
  readonly each: boolean;
  /** It is a list in braces. */
  readonly listed: boolean;
  /** null where a last argument the formula works out says it. */
  readonly way: Way | null;
  /** The table or list named, whole; null for one the formula works out, or that ao cannot place. */
  readonly source: Source | null;
  readonly axis: Axis;
  /** The line searched, cut after the sheet's last filled cell where it is cells; null where there is none. */
  readonly line: Source | null;
  /** LOOKUP's list to answer from, where it names one: null for one that is no line as long as the searched one. */
  readonly gives: Source | null;
  /** The conditions of LOOKUP(2,1/((A2:A9=E1)*(B2:B9<=F1)),C2:C9), whose last row that holds them it answers from; null for any other. */
  readonly last: FormulaNode | null;
  /** Each IF around the call, outermost first, with the truth of it that reaches the call. */
  readonly guards: readonly Guard[];
}

export interface LookupPlan {
  readonly tokens: Tokens;
  readonly root: FormulaNode;
  readonly lookups: readonly Lookup[];
}

const LOOKUPS = /MATCH|LOOKUP/iu;
const FUNCTIONS: ReadonlySet<string> = new Set(["MATCH", "LOOKUP", "VLOOKUP", "HLOOKUP"]);

/** How a last argument reads: V and H's TRUE or FALSE, or MATCH's 1, 0 or -1; undefined where it is left out. */
function wayOf(fn: LookupFunction, last: FormulaNode | null | undefined, t: Tokens): Way | null {
  if (fn === "LOOKUP" || last === undefined) return "below";
  if (last === null) return "exact";
  const v = literalValue(last, t);
  if (v === null || v.kind === "text" || v.kind === "error") return null;
  const n = v.kind === "number" ? v.n : Number(v.b);
  if (n === 0) return "exact";
  return n < 0 && fn === "MATCH" ? "above" : "below";
}

/** Cells past which each formula of a column would take too long over its list. */
const MOST = 2000;
/** Whether these are conditions over lines that lie as `along` does, joined by "and" and "or": 0 where a row does not hold them, and else 1 or more. */
function conditions(n: FormulaNode, along: Source, lineOf: (n: FormulaNode) => Source | null, isMany: (n: FormulaNode) => boolean): boolean {
  const x = inner(n);
  if (x.kind !== "binary") return false;
  if (x.op === "*" || x.op === "+") return [x.left, x.right].every((side) => conditions(side, along, lineOf, isMany));
  if (!COMPARING.has(x.op)) return false;
  const sides = [x.left, x.right].map((side) => ({ line: lineOf(side), isMany: isMany(side) }));
  return (
    sides.some((s) => s.isMany) &&
    sides.every(({ line, isMany: several }) => !several || (line?.kind === "cells" && heightOf(line) === heightOf(along) && widthOf(line) === widthOf(along)))
  );
}
const COMPARING: ReadonlySet<string> = new Set(["=", "<>", "<", ">", "<=", ">="]);

/** Reads the lookups of one workbook's formulas. */
export class LookupReader {
  readonly #places: Places;

  constructor(model: WorkbookModel | Places) {
    this.#places = model instanceof Places ? model : new Places(model);
  }

  /** The lookups of a formula that stands at `at`, or null where it has none or gives no tree. */
  read(stored: string, at: CellAt): LookupPlan | null {
    if (!LOOKUPS.test(stored)) return null;
    const tokenized = tokenizeFormula(stored);
    const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
    if (!tokenized.ok || root === null) return null;
    const lookups: Lookup[] = [];
    const walk = (n: FormulaNode, guards: readonly Guard[], here: Takes): void => {
      const name = n.kind === "call" ? functionName(n.name) : "";
      if (n.kind === "call" && FUNCTIONS.has(name)) {
        const found = this.lookup(n, name as LookupFunction, tokenized.tokens, at, guards);
        if (found !== null) lookups.push({ ...found, each: here === "whole" || (here === "lists" && found.listed) });
      }
      const test = n.kind === "call" && name === "IF" ? (n.args[0] ?? null) : null;
      const taken = n.kind === "call" ? (n.args[1] ?? null) : null;
      for (const c of childrenOf(n)) {
        const held = test === null || c === test ? guards : [...guards, { node: test, want: c === taken }];
        walk(c, held, n.kind === "call" ? takes(n, c, here) : here);
      }
    };
    walk(root, [], "one");
    return lookups.length === 0 ? null : { tokens: tokenized.tokens, root, lookups };
  }

  /** The lookup a call is, or null where its arguments are not the function's. */
  lookup(
    node: CallNode,
    fn: LookupFunction,
    t: Tokens,
    at: CellAt,
    guards: readonly Guard[] = [],
  ): Lookup | null {
    const [key, table, third, fourth] = node.args;
    const table2 = fn === "VLOOKUP" || fn === "HLOOKUP";
    const count = node.args.length;
    const counted = table2 ? count === 3 || count === 4 : count === 2 || count === 3;
    // An argument too many or left out is the engine's to answer, as Excel would not take the formula.
    if (key == null || table == null || !counted) return null;
    if ((table2 || (fn === "LOOKUP" && count === 3)) && third == null) return null;
    const source = this.#places.source(table, t, at);
    const vector = fn === "MATCH" || (fn === "LOOKUP" && count === 3);
    const down = source === null || heightOf(source) >= widthOf(source);
    const axis: Axis = fn === "VLOOKUP" || (fn !== "HLOOKUP" && down) ? "down" : "across";
    const searched =
      source === null || (vector && !isLine(source)) ? null : edgeOf(source, axis, "first");
    const line = searched === null ? null : this.#places.cut(searched, axis);
    const named = vector && fn === "LOOKUP" && third != null ? this.#places.source(third, t, at) : null;
    const long = named !== null && isLine(named) && searched !== null && lengthOf(named) >= lengthOf(searched);
    const own = named !== null && isLine(named) && source === null ? this.#lastOf(key, table, named, t, at) : null;
    const last = source === null || fn !== "LOOKUP" || vector ? null : edgeOf(source, axis, "last");
    return {
      node,
      fn,
      key,
      many: this.#places.many(key, t, at),
      each: false,
      listed: inner(key).kind === "array",
      way: wayOf(fn, table2 ? fourth : fn === "MATCH" ? third : undefined, t),
      source,
      axis,
      line,
      gives: long || own !== null ? named : last,
      last: own,
      guards,
    };
  }

  /** The conditions of 1/(…) where the value looked for is past all that it gives: Excel comes to the last row that holds them. */
  #lastOf(key: FormulaNode, list: FormulaNode, gives: Source, t: Tokens, at: CellAt): FormulaNode | null {
    const [k, over] = [literalValue(key, t), inner(list)];
    if (k?.kind !== "number" || k.n <= 1 || over.kind !== "binary" || over.op !== "/" || lengthOf(gives) > MOST) return null;
    const one = literalValue(over.left, t);
    const holds = conditions(over.right, gives, (n) => this.#places.source(n, t, at), (n) => this.#places.many(n, t, at));
    return one?.kind === "number" && one.n === 1 && holds ? over.right : null;
  }
}
