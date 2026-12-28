// The formulas of one workbook as the engine computes them, where IronCalc 0.9.1 works a function out otherwise than
// Excel and a formula of others gives what Excel shows.
import type { CellAt, RangeAt } from "@agentic-office/types";
import { callsOf, expressionOf, tokenizeFormula, type FormulaNode, type Tokens } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { aggregateRule } from "./aggregate-engine.ts";
import { rangeFromIf } from "./array-args.ts";
import { arrayRules, overCells } from "./array-formulas.ts";
import { keyOf } from "./cells.ts";
import { withoutChosenTables } from "./chosen-table.ts";
import { withoutNamedRows } from "./named-rows.ts";
import { criteriaRules } from "./criteria-engine.ts";
import { dateRules } from "./date-engine.ts";
import { DEEP, deepFormula, wideOf } from "./features.ts";
import { FilledRows } from "./filled-rows.ts";
import { finiteRules } from "./finite-engine.ts";
import { hiddenRules } from "./hidden-errors.ts";
import { textRules } from "./join-engine.ts";
import { lastSum } from "./last-sum.ts";
import { severalOf, takesOneOfSeveral, WHOLE } from "./lift-engine.ts";
import type { HiddenRows } from "./hidden-rows.ts";
import { leftOutRules } from "./left-out.ts";
import { listRules } from "./list-engine.ts";
import { LookupRules } from "./lookup-engine.ts";
import { LookupReader } from "./lookups.ts";
import { xlookup, xmatch } from "./next-lookup.ts";
import { operator } from "./operators.ts";
import { pairRules } from "./pair-engine.ts";
import { placeRules } from "./place-engine.ts";
import { literalOf } from "./number-literal.ts";
import { PlainColumns } from "./plain-columns.ts";
import { AMERICAN, yearOf, type Whose } from "./region.ts";
import { HIDES, LEFT, Rewriting, type Rule, type Rules } from "./rewriting.ts";
import { Places } from "./sources.ts";
import { subtotalRule } from "./subtotal-engine.ts";
import { engineText } from "./text-round.ts";

/** An operator that a bracket beside it, or a number it joins, may be handed otherwise for, and a list in braces. */
const OPERATORS = String.raw`[&%{]|(?:^|[-+*/^=<>&(,;])\s*-[+\s]*\(|\)\s*:|:\s*[A-Z.]+\(|\)\s*[<>=]|[<>=][+\s]*\(`;

interface Parsed {
  readonly t: Tokens;
  readonly root: FormulaNode;
}
function parsed(stored: string): Parsed | null {
  const tokenized = tokenizeFormula(stored);
  const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
  return tokenized.ok && root !== null ? { t: tokenized.tokens, root } : null;
}

/** TODAY and NOW by the clock given; none where the engine's own is to go. */
const clockRules = (now: number | null): readonly (readonly [string, Rule])[] =>
  now === null
    ? []
    : [
        ["TODAY", () => String(Math.floor(now))],
        ["NOW", () => literalOf(now)],
      ];

export class EngineFormulas {
  readonly #places: Places;
  /** The columns the engine names otherwise. */
  readonly columns: PlainColumns;
  /** The rows of whole columns that it is to look at. */
  readonly rows: FilledRows;
  readonly #rules: Rules;
  /** Only a formula whose text could hold what a rule knows is read. */
  readonly #mayHold: RegExp;
  /** The cells whose value is left for Excel, each with why. */
  readonly refused: Map<string, string> = new Map();
  /** The cells whose value is left for Excel where it is the error LEFT, each with why. */
  readonly leaves: Map<string, string> = new Map();

  constructor(model: WorkbookModel, hidden: HiddenRows, whose: Whose = AMERICAN) {
    this.#places = new Places(model);
    this.columns = new PlainColumns(model);
    this.rows = new FilledRows(model);
    const lookup = new LookupRules(new LookupReader(this.#places)).rule;
    const calls = new Map<string, Rule>([
      ...criteriaRules({ year: yearOf(whose, model.date1904), date1904: model.date1904, region: whose.region }),
      ...clockRules(whose.now),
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
      ...leftOutRules(whose.region !== null),
      ...finiteRules,
      ["SUBTOTAL", subtotalRule(model, hidden)],
      ["AGGREGATE", aggregateRule(model, hidden)],
      ...hiddenRules,
      ...arrayRules,
    ]);
    this.#rules = { calls, operator, last: lastSum };
    const names = [...calls.keys(), ...WHOLE, "INDEX", "CHOOSE"].filter((fn) => !HIDES.has(fn) && !arrayRules.has(fn)).join("|");
    // A function that hides an error is read for the error LEFT alone, which stands in the text or comes of another rule.
    const hides = `(?=.*${LEFT})(?:.*\\b(?:${[...HIDES].join("|")})\\s*\\()`;
    this.#mayHold = new RegExp(`${OPERATORS}|\\b(?:${names})\\s*\\(|^${hides}`, "isu");
  }

  /**
   * The formula the engine computes for this one, which stands at `at` and gives one value; `crumb`: its last operation
   * left one when the book was worked out before.
   */
  formula(given: string, at: CellAt, crumb = false): string {
    if (deepFormula(given)) return this.#deep(at);
    const stored = withoutNamedRows(withoutChosenTables(given, this.#places, at));
    const read = crumb || this.#mayHold.test(stored) ? parsed(stored) : null;
    if (read === null) return this.rows.formula(engineText(this.columns.formula(stored)), at.sheet);
    const r = this.#rewriting(read, at, false);
    return this.#settled(this.rows.formula(engineText(this.columns.formula(r.whole(read.root, "one", crumb))), at.sheet), r, at);
  }

  /**
   * The formula the engine computes for an array formula at `at`: one entered over the cells `over`, or one whose answer
   * spills (null). It is worked out as an argument of SUMPRODUCT is, each part of it over all its values. One of several
   * that ao does not tell how to work out so is the engine's own, but for an IF that gives a range, and for a function of
   * one value handed several, of which the engine takes the first alone. `isProbe`: a formula ao makes to learn a part of
   * another one, in a form the engine works out.
   */
  array(given: string, at: CellAt, over: RangeAt | null, isProbe = false): string {
    if (deepFormula(given)) return this.#deep(at);
    const stored = withoutNamedRows(withoutChosenTables(given, this.#places, at));
    const read = parsed(stored);
    if (read === null) {
      this.refused.set(keyOf(at), "it is an array formula whose text could not be read");
      return stored;
    }
    const r = this.#rewriting(read, at, true);
    const answer = severalOf(read.root, r, true);
    const text = engineText(this.columns.formula(r.whole(read.root, "whole")));
    if (over !== null) return this.#settled(overCells(text, answer, r, over), r, at);
    const branch = rangeFromIf(read.t, callsOf(read.t.list), wideOf(this.#places.model));
    if (r.refused === null ? answer === null || (branch === null && !isProbe) : answer === null && branch !== null) return this.#settled(text, r, at);
    const spilling = this.#rewriting(read, at, true);
    if (branch !== null) spilling.refuse(`it uses ${branch.what}`);
    if (!isProbe && r.refused !== null && takesOneOfSeveral(read.root, r)) spilling.refuse(r.refused);
    return this.#settled(this.columns.formula(spilling.whole(read.root, "spill")), spilling, at);
  }

  #deep(at: CellAt): string {
    this.refused.set(keyOf(at), DEEP);
    return "NA()";
  }

  #rewriting({ t }: Parsed, at: CellAt, array: boolean): Rewriting {
    return new Rewriting(this.#places, t, at, array, this.#rules);
  }

  #settled(text: string, r: Rewriting, at: CellAt): string {
    if (r.refused !== null) this.refused.set(keyOf(at), r.refused);
    if (r.leaves !== null) this.leaves.set(keyOf(at), r.leaves);
    return text;
  }
}
