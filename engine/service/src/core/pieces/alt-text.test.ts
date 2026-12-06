// A deck read shows a piece's alt text (descr on its p:cNvPr), a group's as it shows a picture's or a
// table's.
import { describe, expect, it } from "vitest";
import { CONTROL_DECK_VIEW } from "@agentic-office/contracts";
import type { DraftRev, FileId } from "@agentic-office/types";
import { packMetrics } from "../fit/index.ts";
import { deckBytes, textBox } from "../pml/deck.fixture.ts";
import { openDeckState } from "../pml/deck-state.fixture.ts";
import { readDeckView } from "./project.ts";
import type { DeckViewContext } from "./state.ts";

const GROUP =
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="6" name="Callout" descr="Arrow to the new fee"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/><a:chOff x="914400" y="914400"/><a:chExt cx="2743200" cy="914400"/></a:xfrm></p:grpSpPr>' +
  `${textBox(7, "Fee")}${textBox(8, "rises")}</p:grpSp>`;

const CTX: DeckViewContext = {
  doc: "deck.pptx",
  file: "f1" as FileId,
  draft: 0 as DraftRev,
  switches: CONTROL_DECK_VIEW,
  fonts: packMetrics(),
  changedSinceBase: [],
  attachments: [],
  budgetChars: 16_000,
  render: {
    surface: "mcp",
    call: (tool, input) => `${tool} ${JSON.stringify(input)}`,
    name: (tool) => tool,
    names: (prose) => prose,
  },
};

describe("alt text on a deck read", () => {
  it("shows a group's alt text as it shows any other piece's", () => {
    const s = openDeckState(deckBytes({ slides: [{ id: 256, part: 1, shapes: GROUP }] }));
    const r = readDeckView(s, {}, CTX);
    if (!r.ok) throw new Error("the read was refused");
    expect(r.projection.slides[0]?.pieces[0]?.alt).toBe("Arrow to the new fee");
    expect(r.text).toContain('alt "Arrow to the new fee"');
  });
});
