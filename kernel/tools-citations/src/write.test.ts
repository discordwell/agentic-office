import { describe, expect, test } from "vitest";
import { formatMarker, type Handle, parseMarkers, pendingMarker } from "./index.ts";

describe("formatMarker", () => {
  test("a written marker parses back to its handles and pin quote", () => {
    const cases: [readonly Handle[], string | undefined][] = [
      [["S7"], undefined],
      [["S7", "S9", "S12"], undefined],
      [["S7"], "in no case later than 4 hours"],
      [["S3"], 'the "Class A" list'],
    ];
    for (const [handles, pin] of cases) {
      const [marker] = parseMarkers(`A claim.${formatMarker(handles, pin)}`);
      expect({ handles: marker?.handles, pin: marker?.pinQuote }).toEqual({
        handles,
        pin: pin ?? null,
      });
    }
  });

  test("it refuses what the grammar cannot say", () => {
    expect(() => formatMarker([])).toThrow("at least one handle");
    expect(() => formatMarker(["S0"])).toThrow("not a handle");
    expect(() => formatMarker(["S1", "S2"], "words")).toThrow("one handle");
    expect(() => formatMarker(["S1"], "two\nlines")).toThrow("one line");
    expect(() => formatMarker(["S1"], 'both " and ”')).toThrow("both kinds");
  });
});

describe("pendingMarker", () => {
  test("a marker the stream has not closed yet is held from its bracket", () => {
    for (const tail of [
      "[",
      "[^",
      "[^S",
      "[^S1",
      "[^S12,",
      "[^S12, S",
      '[^S7 "in no ca',
      "[^S7 “in no",
    ]) {
      const text = `The rule says 4 hours.${tail}`;
      expect({ tail, at: pendingMarker(text) }).toEqual({ tail, at: text.indexOf("[") });
    }
  });

  test("a closed marker, ordinary brackets, and brackets in code are not held", () => {
    for (const text of [
      "Closed.[^S7]",
      "A link [here](http://x.gov)",
      "An array [1, 2",
      "Para.\n\n    indented code [^S",
      "```\n[^S1",
      "Earlier line [^S\nnext line",
    ]) {
      expect({ text, at: pendingMarker(text) }).toEqual({ text, at: null });
    }
  });
});
