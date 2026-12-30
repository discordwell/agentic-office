// The deck arms: an arm file's [domain.deck] table and the switches it gives DocPolicy.deckView and
// DocPolicy.deckArm. DECK_TABLE is the engine's table.
import type { ToolManifest } from "@agentic-office/tools";
import { DECK_CREATE } from "../tools/create.ts";
import {
  DECK_CHECK,
  DECK_FINISH,
  DECK_REVERT,
  DECK_SHARED,
  DECK_TOOLS,
} from "../tools/deck-tools.ts";
import type { DeckViewSwitches } from "./projection.ts";

/** What DocPolicy.deckArm returns, from the arm file. View, classes and geometry are DeckViewSwitches. */
export interface DeckArmSwitches {
  /** pa-text. */
  readonly targets: "anchor" | "anchor_or_text";
  /** pa-expect-optional. */
  readonly expect: "required" | "optional";
  /** pa-finish. */
  readonly finishWithWrites: boolean;
  /** pa-batch. */
  readonly batchSentence: boolean;
  readonly script: boolean;
  readonly renderInline: boolean;
}
/** An arm file's [domain.deck] table as smol-toml parses it. A missing key takes pa's value. */
export interface DeckArmTable {
  readonly view: "p_a" | "plain";
  readonly classes: "on" | "off";
  readonly geometry: "flags" | "boxes" | "coarse";
  readonly targets: DeckArmSwitches["targets"];
  readonly expect: DeckArmSwitches["expect"];
  readonly finishWithWrites: boolean;
  readonly batchSentence: boolean;
  readonly script: boolean;
  readonly renderInline: boolean;
}

/** pa's: what every caller that names no arm gets. */
export const CONTROL_DECK_TABLE: DeckArmTable = {
  view: "p_a",
  classes: "on",
  geometry: "flags",
  targets: "anchor",
  expect: "required",
  finishWithWrites: false,
  batchSentence: false,
  script: false,
  renderInline: false,
};
export function deckSwitchesOf(t: DeckArmTable): {
  readonly view: DeckViewSwitches;
  readonly arm: DeckArmSwitches;
} {
  return {
    view: { view: t.view, classes: t.classes === "on", geometry: t.geometry },
    arm: {
      targets: t.targets,
      expect: t.expect,
      finishWithWrites: t.finishWithWrites,
      batchSentence: t.batchSentence,
      script: t.script,
      renderInline: t.renderInline,
    },
  };
}

/** The engine's table of a deck session: the deck tools, the five text tools, doc.revert, doc.check, doc.finish and doc.create. */
export const DECK_TABLE: readonly ToolManifest[] = [
  ...DECK_TOOLS,
  ...DECK_SHARED,
  DECK_REVERT,
  DECK_CHECK,
  DECK_FINISH,
  DECK_CREATE,
];
