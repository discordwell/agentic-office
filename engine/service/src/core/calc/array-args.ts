// A function of one value handed cells of a range inside SUMPRODUCT. Excel works it out cell by cell there; IronCalc
// 0.9.1 reads one cell of a bare range (LEN(A7:A10) gives 2 for 7), and ISNUMBER, NOT, ROUND and VALUE do not take an
// array, so SUMPRODUCT((A>=x)*ISNUMBER(B)) gives 0. IF and ABS over an expression of a range agree with Excel, so they
// are not counted.
import { FUNCTION_CATALOG, type RiskyFeature } from "@agentic-office/contracts";
import { functionName, type Call, type Token, type Tokens } from "../formula/index.ts";

const LIFTS: ReadonlySet<string> = new Set(["SUMPRODUCT", "IF", "ABS"]);

/** A reference to more than one cell: an area, whole columns or whole rows. */
function manyCells(tok: Token | undefined): boolean {
  if (tok?.kind !== "ref") return false;
  const g = tok.target;
  if (g.kind === "cols" || g.kind === "rows") return true;
  return g.kind === "area" && (g.a.row.n !== g.b.row.n || g.a.col.n !== g.b.col.n);
}

/** The argument's own tokens hold such a reference; one inside a call nested in it is that call's to judge. */
function holdsMany(
  t: Tokens,
  calls: readonly Call[],
  [from, to]: readonly [number, number],
): boolean {
  const nested = calls.filter((n) => n.func >= from && n.close < to);
  for (let i = from; i < to; i++)
    if (!nested.some((n) => i >= n.func && i <= n.close) && manyCells(t.list[i])) return true;
  return false;
}

function argKind(fn: string, i: number): "value" | "array" | null {
  const entry = FUNCTION_CATALOG.functions.get(fn);
  if (entry === undefined) return null;
  const r = entry.repeat;
  const at = r === null || i < r.from ? i : r.from + ((i - r.from) % r.size);
  return entry.args[at]?.kind ?? null;
}

export function rangeAsOne(
  t: Tokens,
  calls: readonly Call[],
): { readonly feature: RiskyFeature; readonly what: string } | null {
  const name = (c: Call): string => {
    const tok = t.list[c.func];
    return tok?.kind === "func" ? functionName(tok.name) : "";
  };
  const sums = calls.filter((c) => name(c) === "SUMPRODUCT");
  for (const c of calls) {
    const fn = name(c);
    if (LIFTS.has(fn) || !sums.some((s) => c.func > s.open && c.close < s.close)) continue;
    if (c.args.some((arg, i) => argKind(fn, i) === "value" && holdsMany(t, calls, arg)))
      return {
        feature: "range_as_one_value",
        what: `${fn} of cells of a range inside SUMPRODUCT, which IronCalc works out as one value`,
      };
  }
  return null;
}
