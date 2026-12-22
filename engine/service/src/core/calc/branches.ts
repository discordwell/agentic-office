// A formula with a branch ao leaves for Excel, as TEXT with a code it does not work out, CELL or a function the engine
// lacks. Excel's value hangs on that branch only where the formula takes it, so the engine is handed the error LEFT
// (rewriting.ts) in its place: where the branch is taken that error comes out of the formula and the cell is left for
// Excel, and any other value is Excel's own.
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Token } from "../formula/index.ts";
import { HIDES, LEFT } from "./rewriting.ts";
import { childrenOf } from "./sources.ts";

/** Characters of a stored formula, first to one past the last, and what the engine is handed in their place. */
export interface Written {
  readonly span: Span;
  readonly literal: string;
}
/** A branch the engine is handed LEFT for, and why ao leaves it for Excel. */
export interface Cut extends Written {
  readonly why: string;
}
/** Such a branch by its tokens, first to one past the last, which are the same in every formula of one R1C1 form. */
export interface FormCut {
  readonly from: number;
  readonly to: number;
  readonly why: string;
}

/** The arguments of a function that gives one of them as it is: which, of how many. */
const CHOICES: ReadonlyMap<string, (i: number, count: number) => boolean> = new Map([
  ["IF", (i) => i > 0],
  ["IFERROR", (i) => i > 0],
  ["IFNA", (i) => i > 0],
  ["CHOOSE", (i) => i > 0],
  ["IFS", (i) => i % 2 === 1],
  ["SWITCH", (i, count) => i > 1 && (i % 2 === 0 || i === count - 1)],
]);
/** Functions that give the error of an argument that is one, whatever their others are, in Excel and in the engine. */
const CARRIES: ReadonlySet<string> = new Set(
  (
    "ROUND ROUNDUP ROUNDDOWN INT ABS SUM PRODUCT AVERAGE MAX MIN CONCATENATE CONCAT TEXTJOIN TRIM CLEAN UPPER LOWER " +
    "PROPER LEFT RIGHT MID LEN SUBSTITUTE VALUE TEXT NOT"
  ).split(" "),
);

/** Whether the formula calls a function that chooses between its arguments. */
export const chooses = (functions: readonly string[]): boolean => functions.some((fn) => CHOICES.has(fn));

/** The formula with each span written over; of two, one inside the other, the outer one. */
export function writtenOver(stored: string, all: readonly Written[]): string {
  let out = "";
  let at = 0;
  for (const s of all.toSorted((a, z) => a.span[0] - z.span[0] || z.span[1] - a.span[1])) {
    if (s.span[0] < at) continue;
    out += stored.slice(at, s.span[0]) + s.literal;
    at = s.span[1];
  }
  return out + stored.slice(at);
}

type Span = readonly [number, number];
const spanOf = (list: readonly Token[], n: { readonly from: number; readonly to: number }): Span => [
  list[n.from]?.start ?? 0,
  list[n.to - 1]?.end ?? 0,
];

/** The cuts of a form in one formula of it. */
export function placed(stored: string, cuts: readonly FormCut[]): readonly Cut[] {
  const t = cuts.length === 0 ? null : tokenizeFormula(stored);
  return t?.ok !== true ? [] : cuts.map((k) => ({ span: spanOf(t.tokens.list, k), literal: LEFT, why: k.why }));
}

/** Whether what stands in a node lies in a branch cut from its formula. */
export const isCut = (cuts: readonly Cut[], [from, to]: Span): boolean =>
  cuts.some((k) => k.span[0] <= from && to <= k.span[1]);

/** A node's parts, and whether it gives each as it is; null for one out of which an error of a part may not come. */
function partsOf(n: FormulaNode): readonly { readonly node: FormulaNode; readonly choice: boolean }[] | null {
  if (n.kind !== "call")
    return n.kind === "leaf" || n.kind === "array" || (n.kind === "binary" && n.op === ":")
      ? null
      : childrenOf(n).map((node) => ({ node, choice: false }));
  const fn = functionName(n.name);
  const choice = CHOICES.get(fn);
  if (choice === undefined && !CARRIES.has(fn) && !HIDES.has(fn)) return null;
  return n.args.flatMap((node, i) =>
    node === null ? [] : [{ node, choice: choice?.(i, n.args.length) ?? false }],
  );
}

/**
 * The branches to cut, as few and as small as leave a formula the engine works out as Excel does; null where ao leaves
 * more of it for Excel than branches. `why` says why ao leaves an expression for Excel, null where it does not.
 */
export function cutsOf(stored: string, why: (text: string) => string | null): readonly FormCut[] | null {
  const tokenized = tokenizeFormula(stored);
  const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
  if (!tokenized.ok || root === null) return null;
  const { list } = tokenized.tokens;
  const cutsIn = (n: FormulaNode): readonly FormCut[] | null => {
    const [from, to] = spanOf(list, n);
    const own = why(stored.slice(from, to));
    if (own === null) return [];
    const cuts: FormCut[] = [];
    for (const { node, choice } of partsOf(n) ?? []) {
      const inside = cutsIn(node);
      if (inside === null && !choice) return null;
      cuts.push(...(inside ?? [{ from: node.from, to: node.to, why: why(stored.slice(...spanOf(list, node))) ?? own }]));
    }
    const there = cuts.map((k): Written => {
      const [first, last] = spanOf(list, k);
      return { span: [first - from, last - from], literal: LEFT };
    });
    return cuts.length > 0 && why(writtenOver(stored.slice(from, to), there)) === null ? cuts : null;
  };
  return cutsIn(root);
}
