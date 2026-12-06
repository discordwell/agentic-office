// A package's contracts declare their tools with defineTool, and a browser may load them, so this index is browser
// code.
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { unsafeReached } from "./testing/index.ts";

const INDEX = resolve(dirname(fileURLToPath(import.meta.url)), "index.ts");

describe("@agentic-office/tools' index", () => {
  it("reaches no package a browser may not load", () => {
    expect(unsafeReached(INDEX)).toEqual([]);
  });
});
