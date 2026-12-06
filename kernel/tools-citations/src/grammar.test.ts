import { describe, expect, test } from "vitest";
import { formatHandle, handleNumber, parseMarkers, resolveMarkers } from "./index.ts";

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

  test("spaces around the commas of a handle list are allowed", () => {
    expect(markers("Claim.[^S7, S9 ,S11]")[0]?.handles).toEqual(["S7", "S9", "S11"]);
  });

  test("a pin quote may be written in curly quotes", () => {
    expect(markers("Claim.[^S7 “exact words”]")[0]?.pin).toBe("exact words");
  });

  test("a pin quote goes with one handle, so a quoted list of handles is text", () => {
    expect(markers('Claim.[^S7,S9 "exact words"]')).toEqual([]);
  });

  test("an empty pin quote asserts nothing and is text", () => {
    expect(markers('Claim.[^S7 ""]')).toEqual([]);
    expect(markers('Claim.[^S7 "   "]')).toEqual([]);
  });

  test("a handle is S and a number from 1 with no leading zero", () => {
    expect(markers("a[^S0] b[^S07] c[^s7] d[^7] e[^S] f[^S7a]")).toEqual([]);
    expect(markers("a[^S1234567890]")).toEqual([]);
    expect(markers("a[^S999999999]")[0]?.handles).toEqual(["S999999999"]);
  });

  test("a handle written twice in one marker is listed once", () => {
    expect(markers("Claim.[^S7,S7,S9]")[0]?.handles).toEqual(["S7", "S9"]);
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

  test("offsets are UTF-16 code units, the unit JavaScript strings index by", () => {
    const text = "Emoji \u{1F4DC} first.[^S2]";
    const [m] = parseMarkers(text);
    expect(m?.offset).toBe(text.indexOf("[^S2]"));
    expect(text.slice(m?.offset, m?.end)).toBe("[^S2]");
  });

  test("a pin quote's range points at its words in the text", () => {
    const text = 'Claim.[^S7 "exact words"]';
    const [m] = parseMarkers(text);
    expect(m?.pinRange && text.slice(m.pinRange.start, m.pinRange.end)).toBe("exact words");
  });
});

describe("pin quotes from the answer's prose", () => {
  test("a quotation that a one-handle marker follows is its pin quote", () => {
    const text = 'The rule says "in no case later than 4 hours"[^S7].';
    const [m] = parseMarkers(text);
    expect(m?.pinQuote).toBe("in no case later than 4 hours");
    expect(m?.pinRange && text.slice(m.pinRange.start, m.pinRange.end)).toBe(m?.pinQuote);
  });

  test("one punctuation mark may sit between the quotation and the marker", () => {
    expect(parseMarkers('It says "within 4 hours".[^S7]')[0]?.pinQuote).toBe("within 4 hours");
    expect(parseMarkers("It says “within 4 hours,” [^S7] and more.")[0]?.pinQuote).toBe(
      "within 4 hours,",
    );
  });

  test("a marker with several handles takes no pin quote from the prose", () => {
    expect(parseMarkers('It says "within 4 hours"[^S7,S9].')[0]?.pinQuote).toBeNull();
  });

  test("the marker's own pin quote wins over the prose", () => {
    expect(parseMarkers('It says "within 4 hours"[^S7 "4 hours"].')[0]?.pinQuote).toBe("4 hours");
  });

  test("a quotation in an earlier sentence is not the pin quote", () => {
    expect(parseMarkers('He wrote "x". Then the rule applies"[^S7].')[0]?.pinQuote).toBeNull();
  });

  test("text that only ends near a quotation is not one", () => {
    expect(parseMarkers("The rule applies to Class A[^S7].")[0]?.pinQuote).toBeNull();
  });
});

describe("handles", () => {
  test("a handle's number round-trips", () => {
    for (const n of [1, 7, 10, 999_999_999]) expect(handleNumber(formatHandle(n))).toBe(n);
  });

  test("handle numbers start at 1 and are whole", () => {
    for (const n of [0, -1, 1.5, 1_000_000_000, Number.NaN])
      expect(() => formatHandle(n)).toThrow("a handle number is a whole number");
  });

  test("only the canonical form of a handle has a number", () => {
    for (const text of ["S0", "S07", "s7", "7", "S", " S7", "S7 "])
      expect(handleNumber(text)).toBeNull();
  });
});

describe("pointers", () => {
  test("a handle the session holds resolves, and one it does not is a failed pointer, not text", () => {
    const [resolved] = resolveMarkers(parseMarkers("Claim.[^S7,S9]"), new Set(["S7"]));
    expect(resolved?.pointers).toEqual([
      { handle: "S7", resolved: true },
      { handle: "S9", resolved: false },
    ]);
  });
});
