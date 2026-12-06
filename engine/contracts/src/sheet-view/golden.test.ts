// The renderers reproduce the hand-written X-A and X-B texts of the fixed projection byte for byte, on the MCP
// surface.
import { callRenderer } from "@agentic-office/tools";
import { describe, expect, test } from "vitest";
import { goldenXA, goldenXB, GOLDEN_SHEET_PROJECTION } from "../../fixtures/sheet/golden-sheet.ts";
import { SHEET_TOOLS } from "../tools/sheet-tools.ts";
import { renderSheetProjection } from "./index.ts";

const mcp = callRenderer("mcp", SHEET_TOOLS);

describe("golden: the renderers reproduce the hand-written texts", () => {
  test("X-A of the fixed projection is xa.txt", () => {
    expect(
      renderSheetProjection(GOLDEN_SHEET_PROJECTION, { view: "x_a", classes: true }, 16_000, mcp),
    ).toBe(goldenXA());
  });

  test("X-B of the fixed projection is xb.txt", () => {
    expect(
      renderSheetProjection(GOLDEN_SHEET_PROJECTION, { view: "x_b", classes: true }, 16_000, mcp),
    ).toBe(goldenXB());
  });
});
