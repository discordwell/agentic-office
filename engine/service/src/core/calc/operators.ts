// The operators of a formula as the engine is handed them. IronCalc 0.9.1 keeps no brackets around a & b under
// arithmetic, (A2&B2)*1 being A2&(B2*1) to it, around a comparison under & or another comparison, or around anything
// before %: 2+3% for (2+3)%. So what stands in such brackets is handed in a form that holds without them.
import type { FormulaNode } from "../formula/index.ts";
import { joined } from "./join-engine.ts";
import { between } from "./place-engine.ts";
import { COMPARES, type OperatorRule, type Rewriting } from "./rewriting.ts";
import { inner } from "./sources.ts";

const ARITHMETIC: ReadonlySet<string> = new Set(["+", "-", "*", "/", "^"]);
const opOf = (n: FormulaNode): string | null => {
  const x = inner(n);
  return x.kind === "binary" ? x.op : null;
};

/** A side of arithmetic: two texts joined in brackets as the number they make. */
const side = (n: FormulaNode, r: Rewriting): string =>
  n.kind === "group" && opOf(n) === "&" ? `(--(${r.text(inner(n))}))` : r.text(n);

/** A side that is a comparison in brackets as the TRUE or FALSE it gives. */
const truth = (n: FormulaNode, r: Rewriting): string | null =>
  n.kind === "group" && COMPARES.has(opOf(n) ?? "") ? `IF(${r.text(inner(n))},TRUE,FALSE)` : null;

export const operator: OperatorRule = (n, r) => {
  if (n.kind !== "binary") {
    const held = n.arg.kind === "group" || n.arg.kind === "postfix";
    return n.op === "%" && held ? `(${side(n.arg, r)}/100)` : null;
  }
  const { op, left, right } = n;
  if (op === ":") return between(left, right, r);
  if (op === "&") return `${truth(left, r) ?? joined(left, r)}&${truth(right, r) ?? joined(right, r)}`;
  if (ARITHMETIC.has(op)) return `${side(left, r)}${op}${side(right, r)}`;
  if (!COMPARES.has(op)) return null;
  return `${truth(left, r) ?? r.text(left)}${op}${truth(right, r) ?? r.text(right)}`;
};
