// A formula whose last operation adds or subtracts. Where what it leaves is as small beside the numbers taken from each
// other as the crumb binary fractions leave, 0.5-0.4-0.1 being -2.8E-17, Excel's answer is 0, where IronCalc 0.9.1
// gives the crumb, which a format shows as ($0) or -0.00. Excel does so for the last operation alone: =1*(0.5-0.4-0.1)
// and =(0.5-0.4-0.1) keep it. Excel's own page names no measure; this is LibreOffice's, a part in 2^48 of both numbers,
// and what is left of whole numbers, 1 or more, stays.
import type { EngineValue } from "@agentic-office/contracts";
import type { WorkbookModel } from "../sml/index.ts";
import { formulaCells, keyOf } from "./cells.ts";
import { side } from "./operators.ts";
import type { OperatorRule } from "./rewriting.ts";

const PART = 2 ** -48;
const SUMS: ReadonlySet<string> = new Set(["+", "-"]);

/** Whether a plus or a minus stands outside every bracket and quote of a formula's text. */
function sums(stored: string): boolean {
  let depth = 0;
  for (let i = 0; i < stored.length; i++) {
    const c = stored[i] ?? "";
    if (c === '"' || c === "'") {
      const end = stored.indexOf(c, i + 1);
      if (end < 0) return false;
      i = end;
    } else if ("([{".includes(c)) depth++;
    else if (")]}".includes(c)) depth--;
    else if (depth === 0 && SUMS.has(c)) return true;
  }
  return false;
}

/** The most a crumb of numbers under 2^40, a million million, comes to. */
const MOST = 2 ** 40 * PART;
/**
 * Whether a value could be such a crumb: a few units of the last binary place of the numbers it is left of, so a whole
 * number under 64 times a power of 2.
 */
function crumb(v: EngineValue | undefined): boolean {
  if (v?.kind !== "number" || v.n === 0 || Math.abs(v.n) >= MOST) return false;
  const top = 2 ** Math.floor(Math.log2(Math.abs(v.n)));
  return Number.isInteger((v.n / top) * 32);
}

/** The cells whose formula may end in a sum that leaves a crumb, by the values the book was worked out to. */
export function crumbsOf(model: WorkbookModel, values: ReadonlyMap<string, EngineValue>): string[] {
  const out: string[] = [];
  for (const c of formulaCells(model)) {
    const f = c.formula;
    if (f === null || f.storage === "array" || f.storage === "dynamic_array") continue;
    const key = keyOf(c.at);
    if (crumb(values.get(key)) && sums(f.stored)) out.push(key);
  }
  return out;
}

/** The formula's last operation with 0 for the crumb it leaves; null where it is no sum of two values. */
export const lastSum: OperatorRule = (root, r) => {
  if (root.kind !== "binary" || !SUMS.has(root.op) || r.many(root.left) || r.many(root.right)) return null;
  const [a, b, left] = [r.name(), r.name(), r.name()];
  const small = ["1", ...[a, b].map((x) => `ABS(${x})*${String(PART).toUpperCase()}`)];
  const is = `AND(${small.map((x) => `ABS(${left})<${x}`).join(",")})`;
  return `_xlfn.LET(${a},${side(root.left, r)},${b},${side(root.right, r)},${left},${a}${root.op}${b},IF(${is},0,${left}))`;
};
