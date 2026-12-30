// A citation's marker in a text: its form, the words it stands for, and the quotation that goes with it.
import { expect, test } from "vitest";
import { parseMarkers } from "./index.ts";

/** Each marker of a text: what it names, the quotation it pins, and the words it binds. */
const read = (text: string): (string | null)[][] => parseMarkers(text).map((m) => [m.handles.join(), m.pinQuote, text.slice(m.span.start, m.span.end)]);

test("a marker names one source or several, by S and a number from 1, and may pin a quotation; what is escaped, is not closed or runs over a line is text", () => {
  expect(read('A.[^S7] B.[^S7,S9] C.[^S7 "in no case later than 4 hours"]')).toEqual([["S7", null, "A."], ["S7,S9", null, "B."], ["S7", "in no case later than 4 hours", "C."]]);
  expect(read("a[^S999999999] Claim.\\\\[^S7]").map(([source]) => source)).toEqual(["S999999999", "S7"]);
  for (const text of ["a[^S0] b[^S07] c[^s7] d[^7] e[^S] f[^S7a]", "a[^S1234567890]", "Claim.\\[^S7]", "Claim [^S7\n] next", "Claim [^S7", 'Claim [^S7 "words\nmore"]']) expect(read(text), text).toEqual([]);
});

test("a marker binds from the end of the sentence before it, the start of its block or the marker before it", () => {
  const bound: readonly (readonly [string, readonly string[]])[] = [
    ["First claim. Second claim[^S7] continues.", ["Second claim"]],
    ["The code says 4 hours[^S7], and the draft says 24 hours[^S9].", ["The code says 4 hours", "and the draft says 24 hours"]],
    ["Reported within 4 hours.[^S7] Next one.", ["Reported within 4 hours."]],
    ["Reported within 4 hours. [^S7] Next one.", ["Reported within 4 hours."]],
    ["| Rule | Deadline |\n|---|---|\n| Class A | 4 hours[^S7] |", ["4 hours"]],
  ];
  for (const [text, words] of bound) expect(read(text).map(([, , said]) => said), text).toEqual(words);
});

test("a quotation that a marker of one source follows in its sentence is pinned, but for one that the marker brings itself", () => {
  const said = 'The rule says "in no case later than 4 hours"[^S7].';
  const [m] = parseMarkers(said);
  expect([m?.pinQuote, m?.pinRange && said.slice(m.pinRange.start, m.pinRange.end)]).toEqual(["in no case later than 4 hours", "in no case later than 4 hours"]);
  expect(read('It says "within 4 hours"[^S7 "4 hours"].')[0]?.[1]).toBe("4 hours");
  for (const text of ['He wrote "x". Then the rule applies"[^S7].', 'It says "within 4 hours"[^S7,S9].']) expect(read(text)[0]?.[1]).toBeNull();
});
