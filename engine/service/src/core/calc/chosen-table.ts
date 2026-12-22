// A lookup over a table a formula puts together from columns, VLOOKUP("Elm",CHOOSE({1,2},C2:C9,A2:A9),2,FALSE), which
// finds a value to the left of the one looked for, and its older form over IF({1,0},C2:C9,A2:A9). Excel hands VLOOKUP
// those columns side by side. IronCalc 0.9.1 takes one cell of each, so a value that is there was not found. Such a
// lookup of the value itself is INDEX of the column it answers from at the MATCH in the first.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Tokens } from "../formula/index.ts";
import { childrenOf, inner, literalValue, numberOf, type CallNode, type Places } from "./sources.ts";

const MAY_HOLD = /[VH]LOOKUP\s*\((?=.*\b(?:CHOOSE|IF)\s*\(\s*\{)/isu;
/** Formulas nested deeper than this keep the rest as they stand, which the engine is not handed (lift-engine.ts). */
const MOST = 64;

/** The arguments a CHOOSE or an IF over a list in braces gives, in the list's order; null for any other. */
function chosen(table: FormulaNode, fn: string, t: Tokens, places: Places, at: CellAt): FormulaNode[] | null {
  const call = inner(table);
  const name = call.kind === "call" ? functionName(call.name) : "";
  if (call.kind !== "call" || (name !== "CHOOSE" && name !== "IF")) return null;
  const [index, ...options] = call.args;
  const list = index == null ? null : places.source(index, t, at);
  if (list?.kind !== "braces") return null;
  const line = fn === "VLOOKUP" ? list.rows[0] : list.rows.map((r) => r[0]);
  if (line === undefined || (fn === "VLOOKUP" ? list.rows.length : (list.rows[0]?.length ?? 0)) !== 1) return null;
  const out = line.map((v) => {
    const n = v?.kind === "number" ? v.n : v?.kind === "bool" ? Number(v.b) : 0.5;
    return options[name === "CHOOSE" ? n - 1 : n === 0 ? 1 : n === 1 ? 0 : -1] ?? null;
  });
  return out.every((o) => o !== null) ? out : null;
}

/** Whether every option is one column of cells, or one row for HLOOKUP, each as long as the first. */
function alike(ranges: readonly (RangeAt | null)[], fn: string): boolean {
  const long = (r: RangeAt): number => (fn === "VLOOKUP" ? r.bottom - r.top : r.right - r.left);
  const first = ranges[0];
  return ranges.every(
    (r) => r != null && first != null && long(r) === long(first) && (fn === "VLOOKUP" ? r.left === r.right : r.top === r.bottom),
  );
}

/** The call as INDEX and MATCH, or null where it is no such lookup of the value itself. */
function asIndex(call: CallNode, t: Tokens, places: Places, at: CellAt): string | null {
  const fn = functionName(call.name);
  if (fn !== "VLOOKUP" && fn !== "HLOOKUP") return null;
  const [key, table, nth, last] = call.args;
  if (key == null || table == null || nth == null || call.args.length !== 4) return null;
  const way = last == null ? null : literalValue(last, t);
  const exact = last === null || (way?.kind === "number" && way.n === 0) || (way?.kind === "bool" && !way.b);
  const columns = exact && !places.many(key, t, at) ? chosen(table, fn, t, places, at) : null;
  const [first, gives] = [columns?.[0], columns?.[(numberOf(nth, t) ?? 0) - 1]];
  if (columns === null || first === undefined || gives === undefined) return null;
  if (!alike(columns.map((c) => places.range(c, t, at)), fn)) return null;
  const text = (n: FormulaNode): string => t.text.slice(t.list[n.from]?.start ?? 0, t.list[n.to - 1]?.end ?? 0);
  return `INDEX(${text(gives)},MATCH(${text(key)},${text(first)},0))`;
}

/** The formula with each such lookup as INDEX and MATCH, which Excel works out to the same value. */
export function withoutChosenTables(stored: string, places: Places, at: CellAt): string {
  let formula = stored;
  for (let k = 0; k < MOST && MAY_HOLD.test(formula); k++) {
    const tokenized = tokenizeFormula(formula);
    const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
    if (!tokenized.ok || root === null) return formula;
    const t = tokenized.tokens;
    const find = (n: FormulaNode): { readonly n: FormulaNode; readonly text: string } | null => {
      const text = n.kind === "call" ? asIndex(n, t, places, at) : null;
      if (text !== null) return { n, text };
      for (const c of childrenOf(n)) {
        const inside = find(c);
        if (inside !== null) return inside;
      }
      return null;
    };
    const found = find(root);
    if (found === null) return formula;
    const [from, to] = [t.list[found.n.from]?.start ?? 0, t.list[found.n.to - 1]?.end ?? 0];
    formula = formula.slice(0, from) + found.text + formula.slice(to);
  }
  return formula;
}
