// Whether a formula of ranges gives one value where Excel works it out as an array formula: SUM(IF(A2:A9="x",C2:C9))
// does, A2:A9*2 gives one a row.
import type { CellAt } from "@agentic-office/types";
import { severalOf } from "../calc/lift-engine.ts";
import { childrenOf } from "../calc/sources.ts";
import { Places } from "../calc/sources.ts";
import { spelledText } from "../calc/spelled-names.ts";
import { expressionOf, functionName, tokenizeFormula, type FormulaNode, type Token, type Tokens } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";

/** `many`: whether a token names more than one cell; one whose cells the workbook does not have yet cannot be told. */
export function givesOneValue(t: Tokens, model: WorkbookModel, at: CellAt, many: (k: Token) => boolean): boolean {
  const root = expressionOf(t);
  if (root === null) return false;
  const places = new Places(model);
  const unknown = t.list.some(
    (k, i) => many(k) && places.source({ kind: "leaf", from: i, to: i + 1 }, t, at) === null,
  );
  return !unknown && severalOf(root, { t, array: true, source: (n) => places.source(n, t, at) }, true) === null;
}

/** Functions that give one of their arguments as it is. */
const GIVES: ReadonlySet<string> = new Set(["IF", "IFS", "IFERROR", "IFNA", "CHOOSE", "SWITCH"]);

/** Whether an expression gives the cells that a text or numbers name, or an answer lies over, E2#: only values tell how many. */
function refersByValue(n: FormulaNode): boolean {
  if (n.kind !== "call") return (n.kind === "postfix" && n.op === "#") || childrenOf(n).some(refersByValue);
  const fn = functionName(n.name);
  return fn === "INDIRECT" || (fn === "OFFSET" && n.args.length > 3) || (GIVES.has(fn) && n.args.some((a) => a !== null && refersByValue(a)));
}

/** Whether a formula's answer fills several cells; "maybe" where only the values it reads tell. */
export function fillsSeveral(t: Tokens, model: WorkbookModel, at: CellAt): boolean | "maybe" {
  // A name may stand for a formula whose answer fills several cells.
  const spelled = t.list.some((k) => k.kind === "ref" && k.target.kind === "name") ? spelledText(t.text, at, model) : null;
  const own = spelled === null ? null : tokenizeFormula(spelled);
  if (own?.ok === true) return fillsSeveral(own.tokens, model, at);
  const root = expressionOf(t);
  if (root === null) return false;
  const places = new Places(model);
  if (severalOf(root, { t, array: true, source: (n) => places.source(n, t, at) }, true) !== null) return true;
  return refersByValue(root) ? "maybe" : false;
}

/** Functions that give as many cells as they are handed. */
const KEEPS_SIZE: ReadonlySet<string> = new Set(["SORT", "SORTBY", "TRANSPOSE", "TAKE", "DROP", "VSTACK", "HSTACK", "TOCOL", "TOROW", "CHOOSECOLS", "CHOOSEROWS"]);

/**
 * A whole column or row that a formula's answer is as long as, =A:A*2 or =SORT(A:A): a million cells, most of them
 * empty. Null where none is, as in =FILTER(A:A,C:C>200).
 */
export function wholeLineGiven(t: Tokens): Token | null {
  const root = expressionOf(t);
  const find = (n: FormulaNode): Token | null => {
    const token = t.list[n.from];
    if (n.kind === "leaf") return token?.kind === "ref" && (token.target.kind === "cols" || token.target.kind === "rows") ? token : null;
    if (n.kind === "call" && !KEEPS_SIZE.has(functionName(n.name)) && !GIVES.has(functionName(n.name))) return null;
    for (const c of childrenOf(n)) {
      const found = find(c);
      if (found !== null) return found;
    }
    return null;
  };
  return root === null ? null : find(root);
}
