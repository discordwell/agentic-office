// A function of one value handed cells of a range inside SUMPRODUCT. Excel works it out cell by cell there; IronCalc
// 0.9.1 reads one cell of a bare range (LEN(A7:A10) gives 2 for 7, the cell of the formula's own row), and ISNUMBER,
// NOT, ROUND and VALUE do not take an array, so SUMPRODUCT((A>=x)*ISNUMBER(B)) gives 0. IF and ABS over an expression
// of a range agree with Excel, so they are not counted. A table's column, Log[Notes], and a name of a range are cells
// of a range as an area is. And IF giving a range whole, which IronCalc does not (rangeFromIf), and a list in braces
// where COUNTIFS, SUMIFS or a lookup takes the value to match, which it matches as one value (listAsOne).
import { FUNCTION_CATALOG, type RiskyFeature } from "@agentic-office/contracts";
import { soleToken } from "../formula/calls.ts";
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

/** A call's function name, upper case with no prefix. */
const nameOf = (t: Tokens, c: Call): string => {
  const tok = t.list[c.func];
  return tok?.kind === "func" ? functionName(tok.name) : "";
};

type Risk = { readonly feature: RiskyFeature; readonly what: string } | null;

export function rangeAsOne(t: Tokens, calls: readonly Call[], wide: Wide): Risk {
  const name = (c: Call): string => nameOf(t, c);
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

/** Functions whose arguments that take a range take a reference there, even to one cell, as OFFSET's start. */
const REFS: ReadonlySet<string> = new Set([
  "INDEX",
  "OFFSET",
  "SUMIF",
  "COUNTIF",
  "AVERAGEIF",
  "SUMIFS",
  "COUNTIFS",
  "AVERAGEIFS",
  "MAXIFS",
  "MINIFS",
]);

/** Where each function takes the value to match: a list in braces there is matched item by item in Excel. */
const MATCHED: Readonly<Record<string, (i: number) => boolean>> = {
  COUNTIF: (i) => i === 1,
  SUMIF: (i) => i === 1,
  AVERAGEIF: (i) => i === 1,
  COUNTIFS: (i) => i % 2 === 1,
  SUMIFS: (i) => i >= 2 && i % 2 === 0,
  AVERAGEIFS: (i) => i >= 2 && i % 2 === 0,
  MAXIFS: (i) => i >= 2 && i % 2 === 0,
  MINIFS: (i) => i >= 2 && i % 2 === 0,
  MATCH: (i) => i === 0,
  XMATCH: (i) => i === 0,
  VLOOKUP: (i) => i === 0,
  HLOOKUP: (i) => i === 0,
  LOOKUP: (i) => i === 0,
  XLOOKUP: (i) => i === 0,
};

/**
 * A list in braces where a function takes the value to match, as SUM(COUNTIFS(A2:A9,{"a","b"},B2:B9,"x")): Excel
 * matches each item and gives a list, where IronCalc 0.9.1 matches the list as one value (0, #N/A or #DIV/0!). A list
 * inside a call nested there is that call's: INDEX({"a","b"},2) gives one value.
 */
export function listAsOne(t: Tokens, calls: readonly Call[]): Risk {
  for (const c of calls) {
    const fn = nameOf(t, c);
    const at = MATCHED[fn];
    if (at === undefined) continue;
    const nested = calls.filter((n) => n.func > c.func && n.close < c.close);
    const listed = ([from, to]: readonly [number, number]): boolean => {
      for (let i = from; i < to; i++)
        if (t.list[i]?.kind === "brace_open" && !nested.some((n) => i >= n.func && i <= n.close))
          return true;
      return false;
    };
    if (c.args.some((arg, i) => at(i) && listed(arg)))
      return {
        feature: "range_as_one_value",
        what: `${fn} with a list in braces where it takes the value to match, which IronCalc works out as one value: write one ${fn} for each item of the list, joined as the formula joins their results, as =${fn}(…,"a",…)+${fn}(…,"b",…) for a SUM, which it works out`,
      };
  }
  return null;
}

/**
 * LOOKUP whose list to search is worked out, as LOOKUP(2,1/(A2:A9="x"),B2:B9): Excel passes over that list's errors
 * and gives the last row that matches, where IronCalc 0.9.1 searches the list as sorted and does not pass over them
 * (#N/A, or another row's value). Cells, and a list in braces, are handed to it as Excel searches them
 * (lookup-engine.ts).
 */
export function lookupWorkedOut(t: Tokens, calls: readonly Call[]): Risk {
  for (const c of calls) {
    const list = c.args[1];
    if (nameOf(t, c) !== "LOOKUP" || list === undefined) continue;
    const first = t.list.slice(list[0], list[1]).find((tok) => tok.kind !== "space");
    if (first === undefined || first.kind === "brace_open" || soleToken(t.list, list) !== null) continue;
    return {
      feature: "range_as_one_value",
      what: 'LOOKUP over a list the formula works out, as 1/(A2:A9="x"): Excel passes over that list\'s errors, IronCalc does not; =INDEX(B2:B9,MATCH(1,INDEX((A2:A9="x")*1,0),0)) gives the first row that matches and is worked out',
    };
  }
  return null;
}

/**
 * IF whose result is a range given whole, as INDEX(IF(E1="x",B2:B9,C2:C9),3) or SUM(IF(E1="x",B2:B9,C2:C9)), in an
 * argument that takes a range, or a cell given where a reference is taken (REFS): Excel hands the reference on, as IF's
 * results are references, where IronCalc 0.9.1 reads one cell of a range, the formula's own row's, or gives #VALUE!.
 * CHOOSE hands a reference on in both. An IF at the top of a formula is read as one cell in both, so it is not counted.
 */
export function rangeFromIf(t: Tokens, calls: readonly Call[], wide: Wide): Risk {
  const gives = (c: Call, ok: (tok: Token | undefined) => boolean): boolean =>
    nameOf(t, c) === "IF" && c.args.slice(1).some((arg) => ok(t.list[soleToken(t.list, arg) ?? -1]));
  const handed = (c: Call, p: Call, i: number): boolean => {
    const fn = nameOf(t, p);
    const ref = (tok: Token | undefined): boolean => REFS.has(fn) && tok?.kind === "ref";
    return argKind(fn, i) === "array" && gives(c, (tok) => manyCells(tok, wide) || ref(tok));
  };
  const risky = calls.some((c) =>
    calls.some((p) => p.args.some(([from, to], i) => from <= c.func && c.close < to && handed(c, p, i))),
  );
  if (!risky) return null;
  return {
    feature: "range_from_if",
    what: 'IF giving a range whole, which IronCalc works out as one cell or #VALUE!; CHOOSE(IF(E1="x",1,2),B2:B9,C2:C9) gives the same range and is worked out',
  };
}
