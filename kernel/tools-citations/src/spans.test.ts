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

  test("from the block start, for the first marker in a block", () => {
    expect(spans("# Heading\n\nClaim[^S7] rest.")).toEqual(["Claim"]);
    expect(spans("- First item[^S1]\n- Second item[^S2]")).toEqual(["First item", "Second item"]);
  });

  test("a marker after the sentence's end binds that sentence", () => {
    expect(spans("Reported within 4 hours.[^S7] Next one.")).toEqual(["Reported within 4 hours."]);
    expect(spans("Reported within 4 hours. [^S7] Next one.")).toEqual(["Reported within 4 hours."]);
  });

  test("markers side by side bind the same text, as one marker with two handles would", () => {
    const text = "The deadline is 4 hours.[^S7][^S9]";
    expect(spans(text)).toEqual(["The deadline is 4 hours.", "The deadline is 4 hours."]);
    expect(spans("The deadline is 4 hours.[^S7,S9]")).toEqual(["The deadline is 4 hours."]);
  });

  test("a marker at the start of a sentence binds nothing", () => {
    const [m] = parseMarkers("One.\n\n[^S7] The rule applies.");
    expect(m && m.span.end - m.span.start).toBe(0);
  });

  test("a table cell is a block of its own", () => {
    const text = "| Rule | Deadline |\n|---|---|\n| Class A | 4 hours[^S7] |";
    expect(spans(text)).toEqual(["4 hours"]);
  });

  test("a block quote's paragraph is a block, across its lines", () => {
    expect(spans("> The rule applies\n> to Class A.[^S7]")).toEqual([
      "The rule applies\n> to Class A.",
    ]);
  });

  test("every span lies inside the sentence that holds its marker", () => {
    const text =
      "A claim.[^S1] Another claim[^S2], with more[^S3]. Third.[^S4][^S5]\n\n- Item[^S6]\n\n| a | b[^S7] |\n|---|---|";
    const sentences = splitSentences(text);
    for (const m of parseMarkers(text)) {
      const holder = sentences.find((s) => m.offset >= s.start && m.offset < s.end);
      expect(holder).toBeDefined();
      expect(m.span.start).toBeGreaterThanOrEqual(holder?.start ?? Infinity);
      expect(m.span.end).toBeLessThanOrEqual(m.offset);
    }
  });
});
