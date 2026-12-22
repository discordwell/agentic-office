// COUNTIFS, SUMIFS and their like take a range of cells before each test, and Excel takes nothing else there: no words,
// no number and no list a formula works out, though a function that gives cells, as INDEX and OFFSET, stands for them.
import { argKind, FUNCTION_CATALOG } from "@agentic-office/contracts";
import { childrenOf, inner, type CallNode } from "../calc/sources.ts";
import { expressionOf, functionName, type FormulaNode, type Tokens } from "../formula/index.ts";

const TESTING: ReadonlySet<string> = new Set(
  "COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF AVERAGEIFS MAXIFS MINIFS".split(" "),
);
/** The functions that give the cells themselves, not what they hold. */
const GIVE_CELLS: ReadonlySet<string> = new Set(
  "INDEX OFFSET INDIRECT CHOOSE IF IFS SWITCH XLOOKUP LET LAMBDA SINGLE ANCHORARRAY".split(" "),
);

/** The argument that stands where a range goes and is none; `given` is empty where nothing stands there. */
export interface NoRange {
  /** Where it starts in the formula's text, its call's start where nothing stands there. */
  readonly start: number;
  readonly argument: { readonly of: string; readonly number: number; readonly given: string };
}

function givesCells(n: FormulaNode, t: Tokens): boolean {
  const x = inner(n);
  switch (x.kind) {
    case "leaf": {
      const kind = t.list[x.from]?.kind;
      return kind === "ref" || kind === "error";
    }
    case "call":
      return GIVE_CELLS.has(functionName(x.name));
    case "prefix":
      return x.op === "@";
    case "postfix":
      return x.op === "#";
    case "binary":
      return x.op === ":";
    case "array":
    case "group":
      return false;
  }
}

/** The first such argument, in reading order, of a call inside before the call it stands in; null where there is none. */
export function noRange(t: Tokens): NoRange | null {
  if (!t.list.some((k) => k.kind === "func" && TESTING.has(functionName(k.name)))) return null;
  const root = expressionOf(t);
  return root === null ? null : walk(root);

  function walk(n: FormulaNode): NoRange | null {
    for (const c of childrenOf(n)) {
      const found = walk(c);
      if (found !== null) return found;
    }
    return n.kind === "call" ? of(n) : null;
  }

  function of(call: CallNode): NoRange | null {
    const name = functionName(call.name);
    const entry = TESTING.has(name) ? FUNCTION_CATALOG.functions.get(name) : undefined;
    if (entry === undefined) return null;
    for (const [i, arg] of call.args.entries()) {
      if (argKind(entry, i) !== "array") continue;
      const leftOut = arg === null && entry.repeat === null && entry.args[i]?.optional === true;
      if (leftOut || (arg !== null && givesCells(arg, t))) continue;
      const [from, to] = [t.list[(arg ?? call).from]?.start ?? 0, t.list[(arg?.to ?? 0) - 1]?.end ?? 0];
      const given = arg === null ? "" : t.text.slice(from, to);
      return { start: from, argument: { of: name, number: i + 1, given } };
    }
    return null;
  }
}
