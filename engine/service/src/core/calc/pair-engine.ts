// Functions that take two lists value by value, as COVARIANCE.P(B2:B9,C2:C9). Excel passes over a pair one of whose
// cells is empty or holds a text, where IronCalc 0.9.1 gives #N/A or counts it as 0; over such lists no value is given.
import { functionName } from "../formula/index.ts";
import type { Rule } from "./rewriting.ts";

const PAIRS = ["COVAR", "COVARIANCE.P", "COVARIANCE.S", "SUMX2MY2", "SUMX2PY2"];

const whole: Rule = (call, r) => {
  const [a, b] = call.args;
  if (a == null || b == null) return null;
  if (r.listed(a) && r.listed(b)) return null;
  const [x, y] = [r.text(a), r.text(b)];
  const left = r.leave(
    `${functionName(call.name)} over a list with an empty cell or a text in it, whose pair Excel passes over and IronCalc does not: fill the cell, or name only the rows that hold two numbers`,
  );
  return `IF(COUNT(${x})+COUNT(${y})<ROWS(${x})*COLUMNS(${x})*2,${left},${call.name}(${x},${y}))`;
};

export const pairRules: ReadonlyMap<string, Rule> = new Map(PAIRS.map((name) => [name, whole] as const));
