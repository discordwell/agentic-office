// The formulas of one workbook as the engine computes them, where IronCalc 0.9.1 works a function out otherwise than
// Excel and a formula of others gives what Excel shows.
import type { CellAt } from "@agentic-office/types";
import { expressionOf, tokenizeFormula } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { LookupRules } from "./lookup-engine.ts";
import { LookupReader } from "./lookups.ts";
import { xlookup, xmatch } from "./next-lookup.ts";
import { Rewriting, type Rule } from "./rewriting.ts";
import { Places } from "./sources.ts";

/** Only a formula whose text could hold a call of a rule is read. */
const MAY_HOLD = /MATCH|LOOKUP/iu;

export class EngineFormulas {
  readonly #places: Places;
  readonly #rules: ReadonlyMap<string, Rule>;

  constructor(model: WorkbookModel) {
    this.#places = new Places(model);
    const lookup = new LookupRules(new LookupReader(this.#places)).rule;
    this.#rules = new Map<string, Rule>([
      ["MATCH", lookup],
      ["LOOKUP", lookup],
      ["VLOOKUP", lookup],
      ["HLOOKUP", lookup],
      ["XMATCH", xmatch],
      ["XLOOKUP", xlookup],
    ]);
  }

  /** The formula the engine computes for this one, which stands at `at`. */
  formula(stored: string, at: CellAt): string {
    if (!MAY_HOLD.test(stored)) return stored;
    const tokenized = tokenizeFormula(stored);
    const root = tokenized.ok ? expressionOf(tokenized.tokens) : null;
    if (!tokenized.ok || root === null) return stored;
    return new Rewriting(this.#places, tokenized.tokens, at, this.#rules).text(root);
  }
}
