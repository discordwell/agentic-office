// The operators of a formula as the engine is handed them. IronCalc 0.9.1 keeps no brackets around a & b under
// arithmetic, (A2&B2)*1 being A2&(B2*1) to it, around a comparison under & or another comparison, around anything
// before %: 2+3% for (2+3)%, or around a product, a quotient or a power after a minus: -(A2^2*B2) is (-A2)^2*B2 to it,
// 12 for -12. So what stands in such brackets is handed in a form that holds without them.
import type { FormulaNode } from "../formula/index.ts";
import { joined } from "./join-engine.ts";
import { between } from "./place-engine.ts";
import { COMPARES, type OperatorRule, type Rewriting } from "./rewriting.ts";

const ARITHMETIC: ReadonlySet<string> = new Set(["+", "-", "*", "/", "^"]);
/** The operators whose brackets the engine keeps after a minus. */
const KEPT: ReadonlySet<string> = new Set(["+", "-", "&", ...COMPARES]);

/** An expression without the brackets around it and a plus before it, which is nothing to the engine. */
const bare = (n: FormulaNode): FormulaNode => {
  if (n.kind === "group") return bare(n.inner);
  return n.kind === "prefix" && n.op === "+" ? bare(n.arg) : n;
};
const opOf = (n: FormulaNode): string => {
  const x = bare(n);
  return x.kind === "binary" ? x.op : "";
};

/** A side of arithmetic: two texts joined in brackets as the number they make. */
export const side = (n: FormulaNode, r: Rewriting): string =>
  opOf(n) === "&" ? `(--(${r.text(bare(n))}))` : r.text(n);

/** A side that is a comparison in brackets as the TRUE or FALSE it gives. */
const truth = (n: FormulaNode, r: Rewriting): string | null =>
  n.kind !== "binary" && COMPARES.has(opOf(n)) ? `IF(${r.text(bare(n))},TRUE,FALSE)` : null;

/** What a minus stands before: brackets, or a call handed as a quotient in them, are taken from 0. */
function negative(of: FormulaNode, r: Rewriting): string {
  const text = r.text(of);
  return /^[+\s]*\(/u.test(text) && !KEPT.has(opOf(of)) ? `(0-${text})` : `-${text}`;
}

export const operator: OperatorRule = (n, r) => {
  if (n.kind !== "binary") {
    if (n.kind === "prefix") return n.op === "-" ? negative(n.arg, r) : null;
    return n.op === "%" && n.arg.kind !== "leaf" ? `(${side(n.arg, r)}/100)` : null;
  }
  const { op, left, right } = n;
  if (op === ":") return between(left, right, r);
  if (op === "&") return `${truth(left, r) ?? joined(left, r)}&${truth(right, r) ?? joined(right, r)}`;
  if (ARITHMETIC.has(op)) return `${side(left, r)}${op}${side(right, r)}`;
  if (!COMPARES.has(op)) return null;
  return `${truth(left, r) ?? r.text(left)}${op}${truth(right, r) ?? r.text(right)}`;
};
