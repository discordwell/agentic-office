// Functions of a list handed one the formula works out, or one in braces, where IronCalc 0.9.1 takes neither: COUNT
// gives 0, NPV counts none of it, and LINEST and its kind give #REF! over lists in braces.
import { functionName, type FormulaNode } from "../formula/index.ts";
import type { Rule } from "./rewriting.ts";

/** COUNT, the numbers of each such list counted one by one. */
const count: Rule = (call, r) => {
  if (!call.args.some((a) => a !== null && r.listed(a))) return null;
  const parts = call.args.map((a) => {
    if (a === null || !r.listed(a)) return `COUNT(${a === null ? "" : r.text(a)})`;
    const v = r.name();
    return `SUM(_xlfn.MAP(${r.text(a)},_xlfn.LAMBDA(${v},IF(ISNUMBER(${v}),1,0))))`;
  });
  return `(${parts.join("+")})`;
};

/** NPV, the numbers of a list in braces as arguments of their own. */
const npv: Rule = (call, r) => {
  const [rate, ...flows] = call.args;
  if (rate == null || !flows.some((a) => a !== null && r.listed(a))) return null;
  const written = (a: FormulaNode | null): string | null => {
    if (a === null || !r.listed(a)) return a === null ? "" : r.text(a);
    const s = r.source(a);
    const items = s?.kind === "braces" ? s.rows.flat() : [];
    if (items.length === 0 || items.some((v) => v.kind !== "number")) return null;
    return items.map((v) => (v.kind === "number" ? String(v.n).toUpperCase() : "")).join(",");
  };
  const args = flows.map(written);
  if (args.includes(null)) return r.refuse("NPV of a list the formula works out: put the amounts in cells and name them");
  return `NPV(${[r.text(rate), ...args].join(",")})`;
};

const fitted: Rule = (call, r) =>
  call.args.some((a) => a !== null && r.source(a)?.kind === "braces")
    ? r.refuse(`${functionName(call.name)} of a list in braces: put the numbers in cells and name them`)
    : null;

export const listRules: ReadonlyMap<string, Rule> = new Map<string, Rule>([
  ["COUNT", count],
  ["NPV", npv],
  ...["LINEST", "LOGEST", "TREND", "GROWTH"].map((name) => [name, fitted] as const),
]);
