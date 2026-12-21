// A function of one value handed several inside SUMPRODUCT or another function that works its arguments out as arrays,
// as MOD(ROW(B2:B9),2) or COUNTIF(A2:A9,A2:A9). Excel works it out for each; IronCalc 0.9.1 takes one of them, or 0. So
// it is handed MAP over the several values, the call of one of them inside. A function handed cells of a range by
// themselves is left with no value (array-args.ts).
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
import { functionName, type FormulaNode } from "../formula/index.ts";
import type { Rewriting } from "./rewriting.ts";
import { childrenOf, inner, literalValue, type CallNode } from "./sources.ts";

/** Functions that work every argument out as arrays, and INDEX its first. */
export const WHOLE: ReadonlySet<string> = new Set(["SUMPRODUCT", "MMULT", "MDETERM", "MINVERSE"]);
/** Functions the engine works out over several values itself, and IF, which takes one cell of a range in Excel too. */
const OWN: ReadonlySet<string> = new Set(
  "INT MONTH YEAR DAY WEEKDAY EXP IF IFERROR INDEX OFFSET INDIRECT ROW COLUMN".split(" "),
);
/** Functions of several values that no source shows Excel's answer of there, and the engine gives #VALUE! for. */
const UNSHOWN: ReadonlySet<string> = new Set(["N", "T", "CHOOSE", "IFS", "SWITCH", "IFNA"]);
/** Functions that take each of the places OFFSET gives for several rows. */
const PLACES: ReadonlySet<string> = new Set(["SUBTOTAL", "COUNTIF", "SUMIF", "COUNTBLANK", "AVERAGEIF"]);

const ROWS = "work the rows out in a column of their own";

type Shape = readonly [number, number];
/** How many values an expression is: its shape, "unknown" for several ao cannot count, null for one. */
type Several = Shape | "unknown" | null;

const same = (a: Several, b: Several): boolean =>
  a !== null && b !== null && a !== "unknown" && b !== "unknown" && a[0] === b[0] && a[1] === b[1];

function joint(all: readonly Several[]): Several {
  const many = all.filter((s) => s !== null);
  const [first] = many;
  if (first === undefined) return null;
  return many.every((s) => same(s, first)) || many.length === 1 ? first : "unknown";
}

const valueArgs = (call: CallNode): readonly FormulaNode[] => {
  const entry = FUNCTION_CATALOG.functions.get(functionName(call.name));
  if (entry === undefined) return [];
  return call.args.filter((a, i) => a !== null && argKind(entry, i) === "value") as FormulaNode[];
};

const isZero = (n: FormulaNode | null | undefined, r: Rewriting): boolean => {
  const v = n == null ? null : literalValue(n, r.t);
  return n === null || (v?.kind === "number" && v.n === 0);
};

function severalOfCall(call: CallNode, r: Rewriting): Several {
  const fn = functionName(call.name);
  if (fn === "ROW" || fn === "COLUMN") {
    const of = call.args[0] == null ? null : severalOf(call.args[0], r);
    if (of === null || of === "unknown") return of;
    return fn === "ROW" ? [of[0], 1] : [1, of[1]];
  }
  if (fn === "INDEX") return isZero(call.args[1], r) || isZero(call.args[2], r) ? "unknown" : null;
  if (FUNCTION_CATALOG.functions.get(fn)?.result === "array") return "unknown";
  return joint(valueArgs(call).map((a) => severalOf(a, r)));
}

function severalOf(n: FormulaNode, r: Rewriting): Several {
  const x = inner(n);
  if (x.kind === "call") return severalOfCall(x, r);
  const s = r.source(x);
  if (s?.kind === "cells") {
    const shape: Shape = [s.range.bottom - s.range.top + 1, s.range.right - s.range.left + 1];
    return shape[0] * shape[1] === 1 ? null : shape;
  }
  if (s?.kind === "braces") return [s.rows.length, s.rows[0]?.length ?? 0];
  if (x.kind === "array" || (x.kind === "binary" && x.op === ":")) return "unknown";
  return joint(childrenOf(x).map((c) => severalOf(c, r)));
}

/** The expressions of several values a call takes one of: its own arguments, or those of an OFFSET it looks at. */
function takenOneByOne(call: CallNode, r: Rewriting): readonly FormulaNode[] {
  const fn = functionName(call.name);
  if (OWN.has(fn)) return [];
  if (UNSHOWN.has(fn)) {
    const [first] = call.args;
    if (first != null && severalOf(first, r) !== null) r.refuse(`${fn} of several values at once: ${ROWS}`);
    return [];
  }
  const own = valueArgs(call).filter((a) => severalOf(a, r) !== null);
  if (!PLACES.has(fn)) return own;
  const offsets = call.args.flatMap((a) => {
    const x = a === null ? null : inner(a);
    return x?.kind === "call" && functionName(x.name) === "OFFSET" ? x.args.slice(1) : [];
  });
  return [...own, ...offsets.flatMap((a) => (a !== null && severalOf(a, r) !== null ? [a] : []))];
}

/** Each call of a formula that takes several values one by one, with those values' expressions. */
export function liftsOf(
  root: FormulaNode,
  r: Rewriting,
  arrays: boolean,
): ReadonlyMap<CallNode, readonly FormulaNode[]> {
  const out = new Map<CallNode, readonly FormulaNode[]>();
  const walk = (n: FormulaNode, whole: boolean): void => {
    if (n.kind !== "call") {
      for (const c of childrenOf(n)) walk(c, whole);
      return;
    }
    const fn = functionName(n.name);
    const each = whole ? takenOneByOne(n, r) : [];
    if (each.length > 0) out.set(n, each);
    n.args.forEach((a, i) => {
      if (a !== null) walk(a, whole || WHOLE.has(fn) || (fn === "INDEX" && i === 0));
    });
  };
  walk(root, arrays);
  return out;
}

const UNEVEN = `a function of one value for several at once whose counts ao does not tell to be alike: ${ROWS}`;

/** A call worked out for each of the values, by a name for the one at hand; `write` hands on the call by its text. */
export function lifted(
  call: CallNode,
  each: readonly FormulaNode[],
  r: Rewriting,
  write: (text: string) => string,
): string | null {
  if (each.length > 1 && joint(each.map((n) => severalOf(n, r))) === "unknown") return r.refuse(UNEVEN);
  const names = each.map(() => r.name());
  const one = r.written(call, new Map(each.map((n, i) => [n, names[i] ?? ""])));
  const over = each.map((n) => r.text(n)).join(",");
  return `_xlfn.MAP(${over},_xlfn.LAMBDA(${names.join(",")},${write(one)}))`;
}
