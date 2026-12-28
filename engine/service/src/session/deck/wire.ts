// A deck write tool's raw input repaired and parsed by the wire schema its arm serves: pa-text's doc.edit may leave
// out its anchor, pa-expect-optional's place and picture targets their expect, and the arms with classes off take no
// class target or match in deck.style. The kernel's repairs keep v1's input_repaired notes.
import {
  DeckBulletsInputSchema,
  DeckChartInputSchema,
  DeckDeleteInputSchema,
  DeckEditInputByTextSchema,
  DeckEditInputSchema,
  DeckFormatInputSchema,
  DeckInsertInputSchema,
  DeckPictureInputExpectOptionalSchema,
  DeckPictureInputSchema,
  DeckPlaceInputExpectOptionalSchema,
  DeckPlaceInputSchema,
  DeckSlidesInputSchema,
  DeckStyleInputNoClassSchema,
  DeckStyleInputSchema,
  DeckShapesInputSchema,
  DeckTableInputSchema,
  RevertInputSchema,
  type DeckArmSwitches,
  type DeckViewSwitches,
  type WireParsed,
} from "@agentic-office/contracts";
import { parseInput, type WireSchema } from "../kernel/input.ts";
import { DECK_FIELDS } from "./fields.ts";

export interface DeckSwitches {
  readonly view: DeckViewSwitches;
  readonly arm: DeckArmSwitches;
  /** The calls come from a save, which says of every look it sets that it departs, whether classes are shown or not. */
  readonly onlyAsked?: true;
}

function schemaOf(tool: string, s: DeckSwitches): WireSchema<unknown> {
  const optional = s.arm.expect === "optional";
  switch (tool) {
    case "doc.edit":
      return s.arm.targets === "anchor_or_text" ? DeckEditInputByTextSchema : DeckEditInputSchema;
    case "doc.insert":
      return DeckInsertInputSchema;
    case "doc.delete":
      return DeckDeleteInputSchema;
    case "doc.format":
      return DeckFormatInputSchema;
    case "doc.revert":
      return RevertInputSchema;
    case "deck.bullets":
      return DeckBulletsInputSchema;
    case "deck.place":
      return optional ? DeckPlaceInputExpectOptionalSchema : DeckPlaceInputSchema;
    case "deck.slides":
      return DeckSlidesInputSchema;
    case "deck.table":
      return DeckTableInputSchema;
    case "deck.shapes":
      return DeckShapesInputSchema;
    case "deck.picture":
      return optional ? DeckPictureInputExpectOptionalSchema : DeckPictureInputSchema;
    case "deck.style":
      return s.view.classes || s.onlyAsked === true ? DeckStyleInputSchema : DeckStyleInputNoClassSchema;
    case "deck.chart":
      return DeckChartInputSchema;
    default:
      throw new TypeError(`${tool} is not a deck write tool`);
  }
}

export async function deckWire(
  tool: string,
  raw: unknown,
  switches: () => Promise<DeckSwitches>,
): Promise<WireParsed<"pptx">> {
  const parsed = parseInput(tool, schemaOf(tool, await switches()), raw, DECK_FIELDS);
  if (!parsed.ok) return parsed;
  return {
    ok: true,
    value: parsed.value as Readonly<Record<string, unknown>>,
    notes: parsed.notes,
  };
}
