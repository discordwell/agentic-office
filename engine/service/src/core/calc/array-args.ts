// What IronCalc 0.9.1 works out otherwise than Excel where a function takes a range or a list: LOOKUP over a list the
// formula works out (lookupWorkedOut), and IF giving a range whole (rangeFromIf). A table's column, Log[Notes], and a
// name of a range are cells of a range as an area is.
import { FUNCTION_CATALOG, type RiskyFeature } from "@agentic-office/contracts";
import { soleToken } from "../formula/calls.ts";
import { functionName, type Call, type Token, type Tokens } from "../formula/index.ts";
import { readStructured } from "../formula/structured.ts";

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

/** Functions that give one day, whatever is asked of a list by it. */
const DAY: ReadonlySet<string> = new Set(["DATE", "TODAY", "EDATE", "EOMONTH"]);
/** Whether an argument is 1/(…) with no function in it but those of a day, whose conditions lookups.ts reads. */
function isInverse(t: Tokens, [from, to]: Call["args"][number]): boolean {
  const [one, over, open, ...rest] = t.list.slice(from, to).filter((k) => k.kind !== "space");
  const text = (k: Token | undefined): string => (k === undefined ? "" : t.text.slice(k.start, k.end));
  return text(one) === "1" && text(over) === "/" && text(open) === "(" && rest.every((k) => k.kind !== "func" || DAY.has(functionName(k.name)));
}

/**
 * LOOKUP whose list to search is worked out, as LOOKUP(2,1/(A2:A9="x"),B2:B9): Excel passes over that list's errors
 * and gives the last row that matches, where IronCalc 0.9.1 searches the list as sorted and does not pass over them
 * (#N/A, or another row's value). Cells, and a list in braces, are handed to it as Excel searches them
 * (lookup-engine.ts), and so are conditions over cells, but in an array formula.
 */
export function lookupWorkedOut(t: Tokens, calls: readonly Call[], array = false): Risk {
  for (const c of calls) {
    const list = c.args[1];
    if (nameOf(t, c) !== "LOOKUP" || list === undefined) continue;
    const first = t.list.slice(list[0], list[1]).find((tok) => tok.kind !== "space");
    if (first === undefined || first.kind === "brace_open" || soleToken(t.list, list) !== null || (!array && c.args.length === 3 && isInverse(t, list))) continue;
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
  // IF({1,0},C2:C9,A2:A9) puts two columns side by side: chosen-table.ts and lift-engine.ts tell it.
  const listed = (c: Call): boolean => t.list.slice(...(c.args[0] ?? [0, 0])).find((k) => k.kind !== "space")?.kind === "brace_open";
  const gives = (c: Call, ok: (tok: Token | undefined) => boolean): boolean =>
    nameOf(t, c) === "IF" && !listed(c) && c.args.slice(1).some((arg) => ok(t.list[soleToken(t.list, arg) ?? -1]));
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
