// Whether a formula's result is a count: a whole number by what its functions do, whatever the cells they read hold.
import { functionName } from "./prefixes.ts";
import type { Tokens } from "./syntax.ts";
import { tokenizeFormula } from "./tokens.ts";
import { expressionOf, type FormulaNode } from "./tree.ts";

const COUNTS = new Set("COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS ROWS COLUMNS DCOUNT DCOUNTA".split(" "));
/** Functions whose result is one of their arguments, or a sum of them. */
const OF_THEIRS = new Set(["SUM", "MAX", "MIN", "ABS", "IFERROR"]);
/** What SUBTOTAL and AGGREGATE count by as their first argument. */
const COUNTED_BY = /^(?:10)?[23]$/u;

/** A count, a whole number typed, or null: any other figure. */
type Kind = "count" | "whole" | null;

/** Of figures added, multiplied or chosen from: a count where all are whole and one is a count. */
function together(kinds: readonly Kind[]): Kind {
  if (kinds.length === 0 || kinds.includes(null)) return null;
  return kinds.includes("count") ? "count" : "whole";
}

function callKind(n: Extract<FormulaNode, { kind: "call" }>, t: Tokens): Kind {
  const name = functionName(n.name);
  const [first, ...rest] = n.args;
  if (COUNTS.has(name)) return "count";
  if (name === "SUBTOTAL" || name === "AGGREGATE") return COUNTED_BY.test(first == null ? "" : textOf(first, t)) ? "count" : null;
  // The words an IF shows in a count's place, as "" does, are no figure.
  if (name === "IF") return together(rest.filter((a) => a !== null && !textOf(a, t).startsWith('"')).map((a) => kindOf(a, t)));
  return OF_THEIRS.has(name) ? together(n.args.map((a) => kindOf(a, t))) : null;
}

const textOf = (n: FormulaNode, t: Tokens): string => t.text.slice(t.list[n.from]?.start, t.list[n.to - 1]?.end);

function kindOf(n: FormulaNode | null, t: Tokens): Kind {
  if (n === null) return null;
  switch (n.kind) {
    case "leaf":
      return /^\d+$/u.test(textOf(n, t)) ? "whole" : null;
    case "group":
      return kindOf(n.inner, t);
    case "prefix":
      return kindOf(n.arg, t);
    case "binary":
      return "+-*".includes(n.op) ? together([kindOf(n.left, t), kindOf(n.right, t)]) : null;
    case "call":
      return callKind(n, t);
    default:
      return null;
  }
}

/** Whether `stored`, a formula with no "=", gives a count: COUNTA(A2:A9), ROWS(A2:A9)-COUNTIF(B2:B9,"x"), not half of one. */
export function givesCount(stored: string): boolean {
  const t = tokenizeFormula(stored);
  return t.ok && kindOf(expressionOf(t.tokens), t.tokens) === "count";
}
