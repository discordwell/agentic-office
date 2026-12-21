// The formulas of one workbook as the engine computes them, where IronCalc 0.9.1 works a function out otherwise than
// Excel and a formula of others gives what Excel shows.
import type { CellAt } from "@agentic-office/types";
import { expressionOf, tokenizeFormula } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { keyOf } from "./cells.ts";
import { criteriaRules } from "./criteria-engine.ts";
import { LookupRules } from "./lookup-engine.ts";
import { LookupReader } from "./lookups.ts";
import { xlookup, xmatch } from "./next-lookup.ts";
import { Rewriting, type Rule } from "./rewriting.ts";
import { Places } from "./sources.ts";

/** Only a formula whose text could hold a call of a rule is read. */
const MAY_HOLD = /MATCH|LOOKUP|IFS?\s*\(/iu;

export class EngineFormulas {
  readonly #places: Places;
  readonly #rules: ReadonlyMap<string, Rule>;
  /** The cells whose value is left for Excel, each with why. */
  readonly refused: Map<string, string> = new Map();

  constructor(model: WorkbookModel) {
    this.#places = new Places(model);
    const lookup = new LookupRules(new LookupReader(this.#places)).rule;
    this.#rules = new Map<string, Rule>([
      ...criteriaRules(new Date().getUTCFullYear(), model.date1904),
      ["MATCH", lookup],
      ["LOOKUP", lookup],
      ["VLOOKUP", lookup],
      ["HLOOKUP", lookup],
      ["XMATCH", xmatch],
      ["XLOOKUP", xlookup],
    ]);
  }

  /** The formula the engine computes for this one, which stands at `at`, as a dynamic array or as one value. */
  formula(stored: string, at: CellAt, array = false): string {
    if (!MAY_HOLD.test(stored)) return stored;
    const tokenized = tokenizeFormula(stored);
    const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
    if (!tokenized.ok || root === null) return stored;
    const r = new Rewriting(this.#places, tokenized.tokens, at, array, this.#rules);
    const text = r.text(root);
    if (r.refused !== null) this.refused.set(keyOf(at), r.refused);
    return text;
  }
}
