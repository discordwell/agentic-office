// A function given fewer or more arguments than it takes, =ROUND(B2), or a range with no test after it, as in
// =COUNTIFS(A2:A9,"x",B2:B9). Excel takes no such formula typed in a cell, and the engine works out none of a save's
// formulas where a few of its functions meet one. Only functions the engine has are counted: there the catalogue's
// arguments were held against what the engine takes.
import { FUNCTION_CATALOG, type FunctionEntry } from "@agentic-office/contracts";
import { childrenOf, type CallNode } from "../calc/sources.ts";
import { expressionOf, functionName, type FormulaNode, type Tokens } from "../formula/index.ts";

/** A call whose arguments are not as many as its function takes; `most` is null where it takes any number. */
export interface Miscounted {
  /** Where the call starts in the formula's text. */
  readonly start: number;
  readonly count: {
    readonly of: string;
    readonly sent: number;
    readonly least: number;
    readonly most: number | null;
    /** The arguments that repeat together, a range and its test, where the last of them is not whole. */
    readonly together: number | null;
  };
}

/** The functions whose arguments past the first come in pairs, each whole: SWITCH takes a last one alone. */
const PAIRED: ReadonlySet<string> = new Set("COUNTIFS SUMIFS AVERAGEIFS MAXIFS MINIFS IFS".split(" "));

/** The engine takes it without its par, which Microsoft's page calls required and then gives a value for if left out. */
const UNSURE: ReadonlySet<string> = new Set(["ACCRINTM"]);

function countOf(entry: FunctionEntry, sent: number): Miscounted["count"] | null {
  const least = entry.args.filter((a) => !a.optional).length;
  const most = entry.repeat === null ? entry.args.length : null;
  const { from = 0, size = 1 } = entry.repeat ?? {};
  const uneven = PAIRED.has(entry.name) && (sent - from) % size !== 0;
  const together = uneven && sent > 0 ? size : null;
  return sent < least || (most !== null && sent > most) || together !== null
    ? { of: entry.name, sent, least, most, together }
    : null;
}

/** The first such call, one inside before the one it stands in; null where every call has its arguments. */
export function miscounted(t: Tokens): Miscounted | null {
  const root = expressionOf(t);
  return root === null ? null : walk(root);

  function walk(n: FormulaNode): Miscounted | null {
    for (const c of childrenOf(n)) {
      const found = walk(c);
      if (found !== null) return found;
    }
    return n.kind === "call" ? of(n) : null;
  }

  function of(call: CallNode): Miscounted | null {
    const entry = FUNCTION_CATALOG.functions.get(functionName(call.name));
    const counted = entry?.engine === true && !UNSURE.has(entry.name);
    const count = counted ? countOf(entry, call.args.length) : null;
    return count === null ? null : { start: t.list[call.from]?.start ?? 0, count };
  }
}
