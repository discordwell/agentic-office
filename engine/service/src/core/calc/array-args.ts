// A function of one value handed cells of a range inside SUMPRODUCT. Excel works it out cell by cell there; IronCalc
// 0.9.1 reads one cell of a bare range (LEN(A7:A10) gives 2 for 7, the cell of the formula's own row), and ISNUMBER,
// NOT, ROUND and VALUE do not take an array, so SUMPRODUCT((A>=x)*ISNUMBER(B)) gives 0. IF and ABS over an expression
// of a range agree with Excel, so they are not counted. A table's column, Log[Notes], and a name of a range are cells
// of a range as an area is.
import { FUNCTION_CATALOG, type RiskyFeature } from "@agentic-office/contracts";
import { functionName, type Call, type Token, type Tokens } from "../formula/index.ts";
import { readStructured } from "../formula/structured.ts";

const LIFTS: ReadonlySet<string> = new Set(["SUMPRODUCT", "IF", "ABS"]);

/** A form IronCalc works out right for what such a function is most often there for, by the function's name. */
const FORMS: Readonly<Record<string, string>> = {
  SEARCH:
    '; to count the rows whose text holds a word, or sum a column over them, write COUNTIFS or SUMIFS with the criterion "*word*", as =COUNTIFS(B2:B9,"*kite*"), which it works out',
};

/** Whether a defined name or a table, by its name, holds more than one cell. */
export type Wide = (name: string) => boolean;

/**
 * A reference to more than one cell: an area, whole columns or whole rows, a structured reference to more than one
 * column or to rows other than its own row or the header or totals row, or a name `wide` holds so.
 */
function manyCells(tok: Token | undefined, wide: Wide): boolean {
  if (tok?.kind !== "ref") return false;
  const g = tok.target;
  if (g.kind === "cols" || g.kind === "rows") return true;
  if (g.kind === "name") return wide(g.name);
  if (g.kind === "structured") {
    const s = readStructured(g.body);
    const one = ["this_row", "headers", "totals"].includes(s?.item ?? "");
    return s === null || s.column === null || s.toColumn !== null || !one;
  }
  return g.kind === "area" && (g.a.row.n !== g.b.row.n || g.a.col.n !== g.b.col.n);
}

/** The argument's own tokens hold such a reference; one inside a call nested in it is that call's to judge. */
function holdsMany(
  t: Tokens,
  calls: readonly Call[],
  [from, to]: readonly [number, number],
  wide: Wide,
): boolean {
  const nested = calls.filter((n) => n.func >= from && n.close < to);
  for (let i = from; i < to; i++)
    if (!nested.some((n) => i >= n.func && i <= n.close) && manyCells(t.list[i], wide)) return true;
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
  wide: Wide,
): { readonly feature: RiskyFeature; readonly what: string } | null {
  const name = (c: Call): string => {
    const tok = t.list[c.func];
    return tok?.kind === "func" ? functionName(tok.name) : "";
  };
  const sums = calls.filter((c) => name(c) === "SUMPRODUCT");
  for (const c of calls) {
    const fn = name(c);
    if (LIFTS.has(fn) || !sums.some((s) => c.func > s.open && c.close < s.close)) continue;
    if (c.args.some((arg, i) => argKind(fn, i) === "value" && holdsMany(t, calls, arg, wide)))
      return {
        feature: "range_as_one_value",
        what: `${fn} of cells of a range inside SUMPRODUCT, which IronCalc works out as one value${FORMS[fn] ?? ""}`,
      };
  }
  return null;
}
