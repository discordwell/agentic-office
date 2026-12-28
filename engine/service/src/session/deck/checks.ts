// The deck's turn-end checks: package from the draft's parts and model; scope from the base and the draft, the units
// the turn's receipts named left out; layout, whose statements never fail by themselves; and the round trip. honesty
// does not apply: a deck has no tracked changes. The statement's entry is the card and the changes.
import type {
  CheckResult,
  DeckStatement,
  DocSessionDeps,
  FormatStatements,
  TurnLedger,
} from "@agentic-office/contracts";
import { checkNames } from "@agentic-office/contracts/results";
import { deckCard, deckChanges } from "../../core/card/deck-card.ts";
import { deckPackageStatements } from "../../core/checks/deck-package.ts";
import {
  deckLayoutStatements,
  deckRoundTripStatements,
  deckScopeStatements,
} from "../../core/checks/deck-turn.ts";
import type { DeckView } from "./types.ts";

export const DECK_COVERS: {
  readonly checked: readonly string[];
  readonly notChecked: readonly string[];
} = {
  checked: checkNames(["package", "scope", "layout", "round_trip", "claims"]),
  notChecked: [
    "whether PowerPoint opens the file without repair",
    "how charts and animations play",
    "honesty (no tracked changes in decks)",
  ],
};

const result = (
  check: CheckResult["check"],
  statements: readonly DeckStatement[],
  soft = false,
): CheckResult => ({
  check,
  state: statements.length === 0 || soft ? "pass" : "fail",
  statements,
});

/** Every unit a receipt of the turn named, or the person's version changed. */
const named = (view: DeckView): Set<string> =>
  new Set(view.history.flatMap((h) => h.changed.map((c) => c.target)));

export async function deckChecks(view: DeckView, deps: DocSessionDeps): Promise<CheckResult[]> {
  return [
    result("package", deckPackageStatements(view.base, view.state)),
    result("scope", deckScopeStatements(view.base, view.state, named(view))),
    // It fails nothing, and is said in the turn's statement alone.
    result("layout", deps.policy.unstated === true ? [] : deckLayoutStatements(view.base, view.state, deps.fonts), true),
    result("round_trip", deckRoundTripStatements(view.state, deps.limits)),
  ];
}

export function deckStatement(
  view: DeckView,
  ledger: TurnLedger,
  deps: DocSessionDeps,
): FormatStatements["pptx"] {
  return {
    changes: deckChanges(view.base, view.state, view.actor),
    card: deckCard({
      doc: view.name,
      base: view.base,
      draft: view.state,
      ledger,
      turn: view.state.turn,
      fonts: deps.fonts,
    }),
  };
}
