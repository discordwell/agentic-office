// Whether a formula of ranges gives one value where Excel works it out as an array formula: SUM(IF(A2:A9="x",C2:C9))
// does, A2:A9*2 gives one a row.
import type { CellAt } from "@agentic-office/types";
import { severalOf } from "../calc/lift-engine.ts";
import { Places } from "../calc/sources.ts";
import { expressionOf, type Token, type Tokens } from "../formula/index.ts";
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
