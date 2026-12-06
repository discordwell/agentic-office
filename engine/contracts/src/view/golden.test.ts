import { callRenderer } from "@agentic-office/tools";
import { expect, test } from "vitest";
import { GOLDEN_PROJECTION, goldenText } from "../../fixtures/golden-projection.ts";
import { DOC_TOOLS } from "../tools/index.ts";
import { renderProjection } from "./index.ts";

test("renderProjection reproduces the golden read text on the MCP surface", () => {
  expect(renderProjection(GOLDEN_PROJECTION, callRenderer("mcp", DOC_TOOLS))).toBe(goldenText());
});
