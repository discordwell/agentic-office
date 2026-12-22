// A range a formula reckons with, as in SUM(B2:B9*C2:C9) or MAX((A2:A9="x")*B2:B9). In a plain formula Excel takes one
// cell of such a range, its own row's, or gives #VALUE!, but inside a function that works its arguments out as arrays.
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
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

/** The nodes right under one, no call's own arguments. */
const under = (n: FormulaNode): readonly FormulaNode[] => {
  if (n.kind === "group") return [n.inner];
  if (n.kind === "prefix" || n.kind === "postfix") return [n.arg];
  return n.kind === "binary" ? [n.left, n.right] : [];
};

/**
 * The first range an IF inside SUMPRODUCT takes cell by cell in its condition, as in SUMPRODUCT(IF(A2:A9="x",B2:B9,0)):
 * Excel does so in an array formula alone (exceljet.net/formulas/sumproduct-with-if).
 */
export function conditionOverRange(t: Tokens, many: (k: Token) => boolean): Token | null {
  const root = expressionOf(t);
  return root === null ? null : find(root, false);

  function first(nodes: readonly (FormulaNode | null)[], look: (n: FormulaNode) => Token | null): Token | null {
    for (const n of nodes) {
      const k = n === null ? null : look(n);
      if (k !== null) return k;
    }
    return null;
  }

  function find(n: FormulaNode, whole: boolean): Token | null {
    if (n.kind !== "call") return first(under(n), (x) => find(x, whole));
    const name = functionName(n.name);
    const condition = whole && name === "IF" ? (n.args[0] ?? null) : null;
    return first([condition], taken) ?? first(n.args, (a) => find(a, whole || WHOLE.get(name) === null));
  }

  /** A range among the values an expression is worked out from, one cell at a time. */
  function taken(n: FormulaNode): Token | null {
    if (n.kind === "leaf") {
      const k = t.list[n.from];
      return k !== undefined && many(k) ? k : null;
    }
    if (n.kind !== "call") return first(under(n), taken);
    const entry = FUNCTION_CATALOG.functions.get(functionName(n.name));
    return entry === undefined
      ? null
      : first(
          n.args.filter((_, i) => argKind(entry, i) === "value"),
          taken,
        );
  }
}
