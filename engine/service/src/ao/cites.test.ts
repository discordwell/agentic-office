// What a save reads of the citation markers in the lines typed: the sources, the pinned quotation and the words cited, and which markers stay text.
import { expect, test } from "vitest";
import { citesIn } from "./cites.ts";

const BASE = new Map([["body.md", "{abc123} Rent rises in May.\n{def456} The deposit is two months.\n"]]);
const read = (body: string): ReturnType<typeof citesIn> => citesIn(BASE, new Map([["body.md", body]]));
const cited = (body: string): unknown[] => read(body).markers.map((m) => [m.anchor, m.handles.join(), m.pinQuote, m.words, m.occurrence]);

test("a marker in a line typed is taken out of it and cites the words before it in its sentence, or the quotation it follows", () => {
  const r = read("{abc123} Rent rises in June[^S1].\n{def456} The deposit is two months.\n");
  expect(r.texts.get("body.md")).toBe("{abc123} Rent rises in June.\n{def456} The deposit is two months.\n");
  expect(r.markers).toEqual([{ at: { file: "body.md", line: 1 }, anchor: "abc123", clean: "Rent rises in June.", written: "[^S1]", handles: ["S1"], pinQuote: null, words: "Rent rises in June", occurrence: 1 }]);
  const added = "{abc123} Rent rises in May.\nFees rise [^S2]. Deposits stay[^S3,S4].\n";
  expect(read(added).texts.get("body.md")?.split("\n")[1]).toBe("Fees rise. Deposits stay.");
  expect(cited(added)).toEqual([[null, "S2", null, "Fees rise", 1], [null, "S3,S4", null, "Deposits stay", 1]]);
  expect(cited('{abc123} The rule says "within 4 hours"[^S1].\n')).toMatchObject([["abc123", "S1", "within 4 hours", expect.any(String), 1]]);
  expect(cited("{abc123} Rent rises. Rent rises[^S1].\n")).toEqual([["abc123", "S1", null, "Rent rises", 2]]);
});

test("a marker stays text in a line that the file had, in a table's row and after a backslash", () => {
  const base = new Map([["body.md", "{abc123} See [^S1] in the text.\n"]]);
  expect(citesIn(base, base)).toMatchObject({ markers: [], kept: [], texts: new Map() });
  const r = read("| fee[^S1] | 2 |\n{abc123} Rent \\[^S2] rises.\n");
  expect([r.markers, r.texts.size]).toEqual([[], 0]);
  expect(r.kept).toEqual([{ at: { file: "body.md", line: 1 }, why: "not_a_paragraph" }, { at: { file: "body.md", line: 2 }, why: "unread" }]);
});
