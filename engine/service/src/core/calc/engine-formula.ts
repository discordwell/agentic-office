// The formulas of one workbook as the engine computes them, where IronCalc 0.9.1 works a function out otherwise than
// Excel and a formula of others gives what Excel shows.
import type { CellAt } from "@agentic-office/types";
import { expressionOf, tokenizeFormula } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { keyOf } from "./cells.ts";
import { withoutChosenTables } from "./chosen-table.ts";
import { criteriaRules } from "./criteria-engine.ts";
import { dateRules } from "./date-engine.ts";
import { DEEP, deepFormula } from "./features.ts";
import { finiteRules } from "./finite-engine.ts";
import { hiddenRules } from "./hidden-errors.ts";
import { textRules } from "./join-engine.ts";
import { lastSum } from "./last-sum.ts";
import { WHOLE } from "./lift-engine.ts";
import type { HiddenRows } from "./hidden-rows.ts";
import { listRules } from "./list-engine.ts";
import { LookupRules } from "./lookup-engine.ts";
import { LookupReader } from "./lookups.ts";
import { xlookup, xmatch } from "./next-lookup.ts";
import { operator } from "./operators.ts";
import { pairRules } from "./pair-engine.ts";
import { placeRules } from "./place-engine.ts";
import { PlainColumns } from "./plain-columns.ts";
import { HIDES, LEFT, Rewriting, type Rule, type Rules } from "./rewriting.ts";
import { Places } from "./sources.ts";
import { subtotalRule } from "./subtotal-engine.ts";

/** An operator that a bracket beside it, or a number it joins, may be handed otherwise for, and a list in braces. */
const OPERATORS = String.raw`[&%{]|(?:^|[-+*/^=<>&(,;])\s*-[+\s]*\(|\)\s*:|:\s*[A-Z.]+\(|\)\s*[<>=]|[<>=][+\s]*\(`;

export class EngineFormulas {
  readonly #places: Places;
  /** The columns the engine names otherwise. */
  readonly columns: PlainColumns;
  readonly #rules: Rules;
  /** Only a formula whose text could hold what a rule knows is read. */
  readonly #mayHold: RegExp;
  /** The cells whose value is left for Excel, each with why. */
  readonly refused: Map<string, string> = new Map();
  /** The cells whose value is left for Excel where it is the error LEFT, each with why. */
  readonly leaves: Map<string, string> = new Map();

  constructor(model: WorkbookModel, hidden: HiddenRows) {
    this.#places = new Places(model);
    this.columns = new PlainColumns(model);
    const lookup = new LookupRules(new LookupReader(this.#places)).rule;
    const calls = new Map<string, Rule>([
      ...criteriaRules(new Date().getUTCFullYear(), model.date1904),
      ["MATCH", lookup],
      ["LOOKUP", lookup],
      ["VLOOKUP", lookup],
      ["HLOOKUP", lookup],
      ["XMATCH", xmatch],
      ["XLOOKUP", xlookup],
      ...textRules,
      ...placeRules,
      ...dateRules,
      ...pairRules,
      ...listRules,
      ...finiteRules,
      ["SUBTOTAL", subtotalRule(model, hidden)],
      ...hiddenRules,
    ]);
    this.#rules = { calls, operator, last: lastSum };
    const names = [...calls.keys(), ...WHOLE, "INDEX", "CHOOSE"].filter((fn) => !HIDES.has(fn)).join("|");
    // A function that hides an error is read for the error LEFT alone, which stands in the text or comes of another rule.
    const hides = `(?=.*${LEFT})(?:.*\\b(?:${[...HIDES].join("|")})\\s*\\()`;
    this.#mayHold = new RegExp(`${OPERATORS}|\\b(?:${names})\\s*\\(|^${hides}`, "isu");
  }

  /**
   * The formula the engine computes for this one, which stands at `at`, as a dynamic array or as one value; `crumb`: its
   * last operation left one when the book was worked out before.
   */
  formula(given: string, at: CellAt, array = false, crumb = false): string {
    if (deepFormula(given)) {
      this.refused.set(keyOf(at), DEEP);
      return "NA()";
    }
    return this.columns.formula(this.#worked(withoutChosenTables(given, this.#places, at), at, array, crumb));
  }

  /** The formula with what the rules give for its functions and operators. */
  #worked(stored: string, at: CellAt, array: boolean, crumb: boolean): string {
    if (!crumb && !this.#mayHold.test(stored)) return stored;
    const tokenized = tokenizeFormula(stored);
    const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
    if (!tokenized.ok || root === null) return stored;
    const r = new Rewriting(this.#places, tokenized.tokens, at, array, this.#rules);
    const text = r.whole(root, array ? "spill" : "one", crumb);
    if (r.refused !== null) this.refused.set(keyOf(at), r.refused);
    if (r.leaves !== null) this.leaves.set(keyOf(at), r.leaves);
    return text;
  }
}
