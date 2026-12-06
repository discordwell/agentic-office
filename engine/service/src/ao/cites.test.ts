// What a save reads of the citation markers in a body line: the marker grammar's handles, pin quote and cited words
// (the words before the marker in its sentence), the line as the folder's save reads it, and the lines whose markers
// stay as text. Expected values follow the grammar of @agentic-office/tools-citations, not this code.
import { describe, expect, it } from "vitest";
import { citesIn } from "./cites.ts";

const BASE = new Map([
  ["body.md", "{abc123} Rent rises in May.\n{def456} The deposit is two months.\n"],
]);
const read = (body: string) => citesIn(BASE, new Map([["body.md", body]]));

describe("a save's citation markers", () => {
  it("takes a marker out of an edited line and cites the words before it in its sentence", () => {
    const r = read("{abc123} Rent rises in June[^S1].\n{def456} The deposit is two months.\n");
    expect(r.texts.get("body.md")).toBe(
      "{abc123} Rent rises in June.\n{def456} The deposit is two months.\n",
    );
    expect(r.markers).toEqual([
      {
        at: { file: "body.md", line: 1 },
        anchor: "abc123",
        clean: "Rent rises in June.",
        written: "[^S1]",
        handles: ["S1"],
        pinQuote: null,
        words: "Rent rises in June",
        occurrence: 1,
      },
    ]);
  });

  it("reads each sentence's marker of a new line, several handles, and the spaces before a marker", () => {
    const r = read(
      "{abc123} Rent rises in May.\nFees rise [^S2]. Deposits stay[^S3,S4].\n{def456} The deposit is two months.\n",
    );
    expect(r.texts.get("body.md")?.split("\n")[1]).toBe("Fees rise. Deposits stay.");
    expect(r.markers.map((m) => [m.anchor, m.words, m.handles])).toEqual([
      [null, "Fees rise", ["S2"]],
      [null, "Deposits stay", ["S3", "S4"]],
    ]);
  });

  it("keeps a quotation the marker follows as its pin quote", () => {
    const r = read('{abc123} The rule says "within 4 hours"[^S1].\n');
    expect(r.markers.map((m) => [m.pinQuote, m.handles])).toEqual([["within 4 hours", ["S1"]]]);
  });

  it("leaves a line the base already holds as the document's own words", () => {
    const base = new Map([["body.md", "{abc123} See [^S1] in the text.\n"]]);
    const r = citesIn(base, base);
    expect(r).toMatchObject({ markers: [], kept: [] });
    expect(r.texts.size).toBe(0);
  });

  it("keeps markers as text in a table row, and after a backslash", () => {
    const r = read("| fee[^S1] | 2 |\n{abc123} Rent \\[^S2] rises.\n");
    expect(r.markers).toEqual([]);
    expect(r.texts.size).toBe(0);
    expect(r.kept).toEqual([
      { at: { file: "body.md", line: 1 }, why: "not_a_paragraph" },
      { at: { file: "body.md", line: 2 }, why: "unread" },
    ]);
  });

  it("counts which of the line's like words a marker cites", () => {
    const r = read("{abc123} Rent rises. Rent rises[^S1].\n");
    expect(r.markers.map((m) => [m.words, m.occurrence])).toEqual([["Rent rises", 2]]);
  });
});
