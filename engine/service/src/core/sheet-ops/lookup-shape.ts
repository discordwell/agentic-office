// Whether an XLOOKUP or XMATCH a save writes gives one value, as a plain formula holds one: one value looked for in a
// line of cells, or of values in braces, and, for XLOOKUP, given from a line as long that lies the same way. Another
// gives several cells, or searches a list it works out itself, which Excel does in an array formula alone.
import type { CellAt } from "@agentic-office/types";
import { childrenOf, heightOf, inner, Places, widthOf, type CallNode } from "../calc/sources.ts";
import { expressionOf, functionName, type FormulaNode, type Token, type Tokens } from "../formula/index.ts";
import { readStructured } from "../formula/structured.ts";
import type { WorkbookModel } from "../sml/index.ts";

/** Why a lookup is not written; ao/xlsx/refusals.ts says what to write for each. */
type Problem =
  | "lookup_gives_several_cells"
  | "lookup_of_several_values"
  | "lookup_in_a_worked_out_list"
  | "lookup_ranges_differ"
  | "lookup_without_its_ranges";
export interface Lookups {
  /** The names of its calls. */
  readonly calls: ReadonlySet<Token>;
  /** The first of them that does not give one value. */
  readonly refused: { readonly at: Token; readonly problem: Problem } | null;
}

const LOOKUPS: ReadonlySet<string> = new Set(["XLOOKUP", "XMATCH"]);

/** How many rows and columns a list has; a word for as many as a table's that the save makes after the formula. */
interface Extent {
  readonly down: number | string;
  readonly across: number | string;
}

function extentOf(n: FormulaNode, t: Tokens, places: Places, at: CellAt): Extent | null {
  const s = places.source(n, t, at);
  if (s !== null) return { down: heightOf(s), across: widthOf(s) };
  const x = inner(n);
  const k = x.kind === "leaf" ? t.list[x.from] : undefined;
  const target = k?.kind === "ref" && k.target.kind === "structured" ? k.target : null;
  const read = target === null ? null : readStructured(target.body);
  if (target === null || read === null) return null;
  const one = ["this_row", "headers", "totals"].includes(read.item);
  const column = read.column !== null && read.toColumn === null;
  return { down: one ? 1 : `${target.table} ${read.item}`, across: column ? 1 : `${target.table} columns` };
}

export function lookupsOf(t: Tokens, model: WorkbookModel, at: CellAt): Lookups {
  const calls = new Set(t.list.filter((k) => k.kind === "func" && LOOKUPS.has(functionName(k.name))));
  const [first] = calls;
  if (first === undefined) return { calls, refused: null };
  const places = new Places(model);
  let refused: Lookups["refused"] = null;

  function problemOf(call: CallNode, gives: boolean): Problem | null {
    const [key, table, result] = call.args;
    if (key == null || table == null || (gives && result == null)) return "lookup_without_its_ranges";
    if (places.many(key, t, at)) return "lookup_of_several_values";
    const list = extentOf(table, t, places, at);
    if (list === null) return "lookup_in_a_worked_out_list";
    if (list.down !== 1 && list.across !== 1) return "lookup_ranges_differ";
    if (!gives || result == null) return null;
    const from = extentOf(result, t, places, at);
    if (from === null) return "lookup_in_a_worked_out_list";
    const [down, across] = [from.down === list.down, from.across === list.across];
    if (down && across) return null;
    return (down && list.across === 1) || (across && list.down === 1)
      ? "lookup_gives_several_cells"
      : "lookup_ranges_differ";
  }

  /** The calls inside first: a lookup in another's argument is the one that gives several cells. */
  function walk(n: FormulaNode, inRange: boolean): void {
    for (const c of childrenOf(n)) walk(c, n.kind === "binary" && n.op === ":");
    const at = t.list[n.from];
    if (n.kind !== "call" || at === undefined || !calls.has(at)) return;
    const problem = inRange ? "lookup_gives_several_cells" : problemOf(n, functionName(n.name) === "XLOOKUP");
    if (problem !== null) refused ??= { at, problem };
  }

  const root = expressionOf(t);
  if (root === null) return { calls, refused: { at: first, problem: "lookup_in_a_worked_out_list" } };
  walk(root, false);
  return { calls, refused };
}
