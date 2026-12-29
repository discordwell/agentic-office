import { describe, expect, test } from "vitest";
import { parseMarkers } from "./index.ts";

function markers(text: string): { handles: readonly string[]; pin: string | null; raw: string }[] {
  return parseMarkers(text).map((m) => ({
    handles: m.handles,
    pin: m.pinQuote,
    raw: text.slice(m.offset, m.end),
  }));
}

describe("the marker grammar", () => {
  test("one handle, several handles, and a pin quote are the three forms", () => {
    expect(markers('A.[^S7] B.[^S7,S9] C.[^S7 "in no case later than 4 hours"]')).toEqual([
      { handles: ["S7"], pin: null, raw: "[^S7]" },
      { handles: ["S7", "S9"], pin: null, raw: "[^S7,S9]" },
      {
        handles: ["S7"],
        pin: "in no case later than 4 hours",
        raw: '[^S7 "in no case later than 4 hours"]',
      },
    ]);
  });

  test("a handle is S and a number from 1 with no leading zero", () => {
    expect(markers("a[^S0] b[^S07] c[^s7] d[^7] e[^S] f[^S7a]")).toEqual([]);
    expect(markers("a[^S1234567890]")).toEqual([]);
    expect(markers("a[^S999999999]")[0]?.handles).toEqual(["S999999999"]);
  });

  test("an escaped bracket is text, and an escaped backslash before it is not an escape", () => {
    expect(markers("Claim.\\[^S7]")).toEqual([]);
    expect(markers("Claim.\\\\[^S7]")[0]?.handles).toEqual(["S7"]);
  });

  test("a marker does not cross a line end and must be closed", () => {
    expect(markers("Claim [^S7\n] next")).toEqual([]);
    expect(markers("Claim [^S7")).toEqual([]);
    expect(markers('Claim [^S7 "words\nmore"]')).toEqual([]);
  });
});

describe("pin quotes from the answer's prose", () => {
  test("a quotation that a one-handle marker follows is its pin quote", () => {
    const text = 'The rule says "in no case later than 4 hours"[^S7].';
    const [m] = parseMarkers(text);
    expect(m?.pinQuote).toBe("in no case later than 4 hours");
    expect(m?.pinRange && text.slice(m.pinRange.start, m.pinRange.end)).toBe(m?.pinQuote);
  });

  test("the marker's own pin quote wins over the prose", () => {
    expect(parseMarkers('It says "within 4 hours"[^S7 "4 hours"].')[0]?.pinQuote).toBe("4 hours");
  });

  test("a quotation in an earlier sentence is not the pin quote", () => {
    expect(parseMarkers('He wrote "x". Then the rule applies"[^S7].')[0]?.pinQuote).toBeNull();
  });
});
