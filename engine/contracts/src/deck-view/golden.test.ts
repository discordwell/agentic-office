// The renderers reproduce the hand-written P-A and plain texts of the fixed projection byte for byte, on the MCP
// surface.
import { callRenderer } from "@agentic-office/tools";
import { describe, expect, test } from "vitest";
import { goldenPA, goldenPlain, GOLDEN_DECK_PROJECTION } from "../../fixtures/deck/golden-deck.ts";
import { DECK_TOOLS } from "../tools/deck-tools.ts";
import { renderDeckProjection } from "./index.ts";

const mcp = callRenderer("mcp", DECK_TOOLS);

describe("golden: the deck renderers reproduce the hand-written texts", () => {
  test("P-A of the fixed projection is pa.txt", () => {
    const arm = { view: "p_a", classes: true, geometry: "flags" } as const;
    expect(renderDeckProjection(GOLDEN_DECK_PROJECTION, arm, 16_000, mcp)).toBe(goldenPA());
  });

  test("the plain control of the fixed projection is plain.txt", () => {
    const arm = { view: "plain", classes: false, geometry: "flags" } as const;
    expect(renderDeckProjection(GOLDEN_DECK_PROJECTION, arm, 16_000, mcp)).toBe(goldenPlain());
  });
});
