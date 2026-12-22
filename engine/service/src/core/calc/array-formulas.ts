// The answer of an array formula, one that Excel works out over every cell of its ranges: SUM(IF(A2:A9="x",C2:C9))
// entered with Ctrl+Shift+Enter, or stored so by a version whose answers spill. Each part of it takes several values as
// an argument of SUMPRODUCT does (lift-engine.ts), and here stands what IronCalc 0.9.1 works out otherwise there: the
// values IF gives, the functions that pass over TRUE and FALSE in a list, and the cells the answer fills.
import type { RangeAt } from "@agentic-office/types";
import { functionName, type FormulaNode } from "../formula/index.ts";
import type { Several } from "./lift-engine.ts";
import type { Rewriting, Rule } from "./rewriting.ts";

const manyIn = (n: FormulaNode, r: Rewriting): boolean => r.listed(n) || r.many(n);

/**
 * IF over several values: an empty cell it gives is 0 in the list, as Excel's is, which MIN and AVERAGE count, where
 * the engine hands on the empty cell. IF of one value gives the range itself, empty cells and all, in both.
 */
const chosen: Rule = (call, r) => {
  const [test, ...given] = call.args;
  if (test == null || !manyIn(test, r)) return null;
  const filled = given.map((n) => {
    if (n === null) return "";
    const text = r.text(n);
    const from = r.source(n);
    if (from?.kind !== "cells" || r.places.full(from.range)) return text;
    const v = r.name();
    return r.many(n)
      ? `_xlfn.MAP(${text},_xlfn.LAMBDA(${v},IF(ISBLANK(${v}),0,${v})))`
      : `IF(ISBLANK(${text}),0,${text})`;
  });
  return `IF(${[r.text(test), ...filled].join(",")})`;
};

/** Functions that pass over the TRUE and FALSE of a list, as IF gives FALSE for a row left out, and the engine counts. */
const PASSES = ["AVERAGE", "MEDIAN", "GEOMEAN", "HARMEAN", "SKEW", "KURT"];

const numbers: Rule = (call, r) => {
  if (!call.args.some((a) => a !== null && r.listed(a))) return null;
  const args = call.args.map((a) => {
    if (a === null || !r.listed(a)) return a === null ? "" : r.text(a);
    const v = r.name();
    return `_xlfn.MAP(${r.text(a)},_xlfn.LAMBDA(${v},IF(ISLOGICAL(${v}),"",${v})))`;
  });
  return `${call.name}(${args.join(",")})`;
};

/** PRODUCT of a list, which the engine does not work out: its numbers alone, 0 for none, an error for one in it. */
export function productOf(text: string, r: Rewriting): string {
  const [all, so, one] = [r.name(), r.name(), r.name()];
  const next = `IF(ISNUMBER(${one}),IF(${so}="",${one},${so}*${one}),IF(ISERROR(${one}),${one},${so}))`;
  return `_xlfn.LET(${all},_xlfn.REDUCE("",${text},_xlfn.LAMBDA(${so},${one},${next})),IF(${all}="",0,${all}))`;
}

const product: Rule = (call, r) => {
  const [of, ...more] = call.args;
  return of == null || more.length > 0 || !r.listed(of) ? null : productOf(r.text(of), r);
};

/** Functions that count the TRUE and FALSE of a list as 1 and 0, which the engine passes over. */
const COUNTS = ["STDEVA", "STDEVPA", "VARA", "VARPA", "MINA", "MAXA"];

const counted: Rule = (call, r) =>
  call.args.some((a) => a !== null && r.listed(a))
    ? r.refuse(`${functionName(call.name)} of a list the formula works out, whose TRUE and FALSE IronCalc passes over`)
    : null;

/** The rules of these, which hold in an array formula alone. */
export const arrayRules: ReadonlyMap<string, Rule> = new Map(
  [["IF", chosen] as const, ["PRODUCT", product] as const, ...PASSES.map((fn) => [fn, numbers] as const), ...COUNTS.map((fn) => [fn, counted] as const)].map(
    ([fn, rule]): readonly [string, Rule] => [fn, (call, r) => (r.array ? rule(call, r) : null)],
  ),
);

/** Why the cells an array formula was entered over are left for Excel: `answer` tells what they would show. */
const unfit = (answer: string): string =>
  `it is an array formula entered over cells that ${answer}, which ao does not work out`;

/**
 * What the engine is handed for the cells an array formula was entered over, from its answer's text and shape: one
 * value in each of them, the first of several in one cell, or a list of their own size, which the engine lays there.
 */
export function overCells(text: string, answer: Several, r: Rewriting, over: RangeAt): string {
  const [height, width] = [over.bottom - over.top + 1, over.right - over.left + 1];
  const one = height * width === 1;
  if (answer === null) {
    if (one) return text;
    const [v, row, col] = [r.name(), r.name(), r.name()];
    return `_xlfn.LET(${v},${text},_xlfn.MAKEARRAY(${height},${width},_xlfn.LAMBDA(${row},${col},${v})))`;
  }
  if (answer === "unknown") {
    if (one) r.refuse(unfit("may show the first of several values"));
    return text;
  }
  if (one) return `INDEX(${text},1,1)`;
  if (answer[0] !== height || answer[1] !== width)
    r.refuse(unfit(`are ${height} rows by ${width} columns, its answer ${answer[0]} by ${answer[1]}`));
  return text;
}
