// A range a formula reckons with, as in SUM(B2:B9*C2:C9) or MAX((A2:A9="x")*B2:B9). In a plain formula Excel takes one
// cell of such a range, its own row's, or gives #VALUE!, but inside a function that works its arguments out as arrays.
import { expressionOf, functionName, type FormulaNode, type Token, type Tokens } from "../formula/index.ts";

/** The arguments each function works out as arrays, whatever sits inside them; null for every argument. */
const WHOLE: ReadonlyMap<string, readonly number[] | null> = new Map<string, readonly number[] | null>([
  ...(
    "SUMPRODUCT MMULT MDETERM MINVERSE CORREL PEARSON SLOPE INTERCEPT RSQ STEYX FORECAST FORECAST.LINEAR COVAR " +
    "COVARIANCE.P COVARIANCE.S SUMX2MY2 SUMX2PY2 SUMXMY2 LINEST LOGEST TREND GROWTH PROB TTEST T.TEST FTEST F.TEST"
  )
    .split(" ")
    .map((name) => [name, null] as const),
  ["INDEX", [0]],
  ["LOOKUP", [1, 2]],
]);

const inside = (n: FormulaNode): FormulaNode => (n.kind === "group" ? inside(n.inner) : n);

/** The first range under an operator outside those arguments; null where the formula has none. */
export function reckonedRange(t: Tokens, many: (k: Token) => boolean): Token | null {
  const root = expressionOf(t);
  return root === null ? null : find(root, false);

  function first(nodes: readonly FormulaNode[], whole: boolean): Token | null {
    for (const n of nodes) {
      const k = find(n, whole);
      if (k !== null) return k;
    }
    return null;
  }

  /** The sides of an operator: a range among them, or one further in. */
  function sides(nodes: readonly FormulaNode[], whole: boolean): Token | null {
    if (!whole)
      for (const n of nodes) {
        const x = inside(n);
        const k = x.kind === "leaf" ? t.list[x.from] : undefined;
        if (k !== undefined && many(k)) return k;
      }
    return first(nodes, whole);
  }

  function find(n: FormulaNode, whole: boolean): Token | null {
    switch (n.kind) {
      case "leaf":
      case "array":
        return null;
      case "group":
        return find(n.inner, whole);
      case "prefix":
        return n.op === "@" ? null : sides([n.arg], whole);
      case "postfix":
        return n.op === "%" ? sides([n.arg], whole) : null;
      case "binary":
        return n.op === ":" ? null : sides([n.left, n.right], whole);
      case "call": {
        const taken = WHOLE.get(functionName(n.name));
        for (const [i, a] of n.args.entries()) {
          const k = a === null ? null : find(a, whole || taken === null || taken?.includes(i) === true);
          if (k !== null) return k;
        }
        return null;
      }
    }
  }
}
