// Functions of a number that has no answer, or one too large, as ACOS(2) or EXP(1000). Excel gives #NUM!, which IFERROR
// and ISERROR see, where IronCalc 0.9.1 reckons on with a number that is none and gives the error at the cell alone.
import type { FormulaNode } from "../formula/index.ts";
import type { Rule } from "./rewriting.ts";

/** Such a number less itself is no 0. */
const finite: Rule = (call, r) => {
  const v = r.name();
  const args = call.args.map((a: FormulaNode | null) => (a === null ? "" : r.text(a))).join(",");
  return `_xlfn.LET(${v},${call.name}(${args}),IF(${v}-${v}=0,${v},#NUM!))`;
};

export const finiteRules: ReadonlyMap<string, Rule> = new Map(
  ["ACOS", "ASIN", "ACOSH", "ATANH", "ACOTH", "EXP", "SINH", "COSH", "FACT"].map((name) => [name, finite] as const),
);
