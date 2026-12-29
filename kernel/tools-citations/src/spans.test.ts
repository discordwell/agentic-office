import { describe, expect, test } from "vitest";
import { parseMarkers, splitSentences } from "./index.ts";

function spans(text: string): string[] {
  return parseMarkers(text).map((m) => text.slice(m.span.start, m.span.end));
}

describe("the span rule: a marker binds from the previous sentence end, block start, or marker", () => {
  test("from the previous sentence end up to the marker", () => {
    expect(spans("First claim. Second claim[^S7] continues.")).toEqual(["Second claim"]);
  });

  test("from the previous marker in the same sentence", () => {
    expect(spans("The code says 4 hours[^S7], and the draft says 24 hours[^S9].")).toEqual([
      "The code says 4 hours",
      "and the draft says 24 hours",
    ]);
  });

  test("a marker after the sentence's end binds that sentence", () => {
    expect(spans("Reported within 4 hours.[^S7] Next one.")).toEqual(["Reported within 4 hours."]);
    expect(spans("Reported within 4 hours. [^S7] Next one.")).toEqual(["Reported within 4 hours."]);
  });

  test("a table cell is a block of its own", () => {
    const text = "| Rule | Deadline |\n|---|---|\n| Class A | 4 hours[^S7] |";
    expect(spans(text)).toEqual(["4 hours"]);
  });
});
