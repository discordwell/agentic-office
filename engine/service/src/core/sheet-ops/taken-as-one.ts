// The first range of a formula that Excel, unless the formula is entered as an array formula, takes one cell of, its own
// row's, or gives #VALUE! for: at the formula's top, in an argument that takes one value, beside an operator. Which
// argument takes what is the class each has in Excel's file formats: a value, a reference, or an array, whose own
// arguments and operators are worked out over every cell too (OpenOffice's documentation of the Excel file format, 3.2;
// LibreOffice sc/source/filter/excel/xlformula.cxx, whose table names each function's).
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
import { literalValue } from "../calc/sources.ts";
import { expressionOf, functionName, type FormulaNode, type Token, type Tokens } from "../formula/index.ts";

type CallNode = Extract<FormulaNode, { readonly kind: "call" }>;

const named = (names: string, args: readonly number[] | null): (readonly [string, readonly number[] | null])[] =>
  names.split(/\s+/u).map((name) => [name, args] as const);

/** The arguments of the array class; null for every one. */
const ARRAYS: ReadonlyMap<string, readonly number[] | null> = new Map([
  ...named(
    `SUMPRODUCT MMULT MDETERM MINVERSE FREQUENCY MODE SUMXMY2 SUMX2MY2 SUMX2PY2 CORREL PEARSON COVAR COVARIANCE.P
    COVARIANCE.S SLOPE INTERCEPT RSQ STEYX CHITEST CHISQ.TEST FTEST F.TEST`,
    null,
  ),
  ...named("LINEST LOGEST TTEST T.TEST PROB", [0, 1]),
  ...named("TREND GROWTH", [0, 1, 2]),
  ...named("LOOKUP FORECAST FORECAST.LINEAR", [1, 2]),
  ...named("INDEX IRR MIRR", [0]),
]);

/**
 * Functions whose arguments are worked out as in a formula of their own, though the function stands in an argument of the
 * array class: SUMPRODUCT(IFERROR(A2:A9,0)) takes one cell of A2:A9.
 */
const APART: ReadonlyMap<string, readonly number[] | null> = new Map([
  ...named("IF IFERROR IFNA IFS SWITCH CHOOSE TRANSPOSE T N CELL HYPERLINK", null),
  ...named("VLOOKUP HLOOKUP", [0, 3]),
  ...named("INDEX", [1, 2, 3]),
]);

const holds = (of: ReadonlyMap<string, readonly number[] | null>, fn: string, i: number): boolean => {
  const args = of.get(fn);
  return args === null || args?.includes(i) === true;
};

/** AGGREGATE of a function from 14 on, LARGE to QUARTILE.EXC, takes an array where one of 1 to 13 takes cells. */
function ofAnArray(call: CallNode, t: Tokens): boolean {
  const n = call.args[0] == null ? null : literalValue(call.args[0], t);
  return n?.kind === "number" && n.n >= 14;
}

/** A call that gives a reference as wide as its arguments say: INDIRECT("1:"&B2), OFFSET(A2,0,0,B2). */
function refersWide(n: FormulaNode, t: Tokens): boolean {
  if (n.kind === "group") return refersWide(n.inner, t);
  if (n.kind !== "call") return n.kind === "binary" && n.op === ":";
  const fn = functionName(n.name);
  if (fn === "OFFSET") return n.args.length > 3;
  const [of] = n.args;
  return fn === "INDIRECT" && of != null && t.list.slice(of.from, of.to).some((k) => k.kind === "string" && t.text.slice(k.start, k.end).includes(":"));
}

/** What a place takes: one value, the cells a range names, or every value worked out. */
type Place = "one" | "cells" | "every";

/** `many`: whether a token names more than one cell; `single`: the calls that give one value, though theirs may give more. */
export function takenAsOne(t: Tokens, many: (k: Token) => boolean, single: ReadonlySet<Token>): Token | null {
  const root = expressionOf(t);
  return root === null ? null : find(root, "one");

  function first(nodes: readonly (readonly [FormulaNode | null, Place])[]): Token | null {
    for (const [n, place] of nodes) {
      const k = n === null ? null : find(n, place);
      if (k !== null) return k;
    }
    return null;
  }

  function find(n: FormulaNode, place: Place): Token | null {
    const token = t.list[n.from];
    switch (n.kind) {
      case "leaf":
        return place === "one" && token !== undefined && many(token) ? token : null;
      case "array":
        return null;
      case "group":
        return find(n.inner, place);
      case "prefix":
        return n.op === "@" ? null : find(n.arg, place === "every" ? place : "one");
      case "postfix":
        // Every cell an answer lies over, E2#.
        if (n.op === "#") return place === "one" ? (token ?? null) : null;
        return n.op === "%" ? find(n.arg, place === "every" ? place : "one") : null;
      case "binary": {
        const side = place === "every" ? place : "one";
        return n.op === ":" ? null : first([[n.left, side], [n.right, side]]);
      }
      case "call": {
        const entry = FUNCTION_CATALOG.functions.get(functionName(n.name));
        const several = entry?.result === "array" ? token !== undefined && !single.has(token) : numbersCells(n);
        if (place === "one" && several && token !== undefined) return token;
        return first(n.args.map((a, i) => [a, placeIn(n, i, place)] as const));
      }
    }
  }

  /** ROW or COLUMN of several cells, a number for each. */
  function numbersCells(call: CallNode): boolean {
    const [of] = call.args;
    if (of == null || !/^(?:ROW|COLUMN)$/u.test(functionName(call.name))) return false;
    const k = of.kind === "leaf" ? t.list[of.from] : undefined;
    return (k !== undefined && many(k)) || refersWide(of, t);
  }

  function placeIn(call: CallNode, i: number, place: Place): Place {
    const fn = functionName(call.name);
    if (holds(ARRAYS, fn, i) || (fn === "AGGREGATE" && i === 2 && ofAnArray(call, t))) return "every";
    if (place === "every" && !holds(APART, fn, i)) return "every";
    const entry = FUNCTION_CATALOG.functions.get(fn);
    // TRANSPOSE is of the value class, though it is of no use but over several.
    return fn === "TRANSPOSE" || (entry !== undefined && argKind(entry, i) === "value") ? "one" : "cells";
  }
}
