// A file that another program changed, read again: its lines have anchors of their own, and are known by their words, so
// what the change left untrue is named as it is after a save of ao's.
import { describe, expect, it } from "vitest";
import { pairedPlaces } from "./paired.ts";
import { pdfPlaces } from "./pdf-places.ts";
import type { Place } from "./places.ts";
import { untrueIn } from "./say.ts";
import { wordPlaces } from "./word-places.ts";

let drawn = 0;
/** Lines as one reading of a file gives them, each with an anchor no other reading has. */
const read = (body: readonly string[], notes = ""): Place[] => {
  const anchored = (line: string): string => `{${(drawn++).toString(36).padStart(6, "0")}} ${line}`;
  return wordPlaces(new Map([["body.md", body.map(anchored).join("\n")], ["notes.md", notes === "" ? "" : anchored(notes)]]));
};
const said = (before: readonly Place[], after: readonly Place[]): string[] =>
  untrueIn({ before, after: pairedPlaces(before, after) }, () => [], "2026-12-22").map((u) => u.line);

const PLAN = [
  "# Peat survey",
  "Samples close on 14 May 2032.",
  "The yard takes no sample after 14 May 2032.",
  "Bring a spade.",
  "Bring a bucket.",
  "Bring a spade.",
];

describe("a file read again after another program changed it", () => {
  it("has the footnote named that still gives the old day, where lines went in, out and elsewhere", () => {
    const before = read(PLAN, "Late ones wait until 14 May 2032 is past.");
    const after = read(
      ["# Peat survey", "Bring a bucket.", "Who comes is told by post.", "Samples close on 28 May 2032.", "The yard takes no sample after 28 May 2032.", "Bring a spade."],
      "Late ones wait until 14 May 2032 is past.",
    );
    expect(untrueIn({ before, after }, () => [], "2026-12-22")).toEqual([]);
    expect(said(before, after)).toEqual([
      '"14 May 2032", changed to "28 May 2032" in 2 places, still stands in notes.md line 1 ("Late ones wait until 14 May 2032 is past."). Write "28 May 2032" there, unless it means another date.',
    ]);
  });

  it("has nothing named where every place was changed, or none", () => {
    const late = (lines: readonly string[]): string[] => lines.map((l) => l.replace("14 May", "28 May"));
    expect(said(read(PLAN), read(late(PLAN)))).toEqual([]);
    expect(said(read(PLAN), read(PLAN))).toEqual([]);
  });

  it("keeps the names of a line told by its words, of two alike in their order, and of one alone between two", () => {
    const [before, after] = [read(PLAN), read(["# Peat survey", "Nobody samples now.", "Bring a spade.", "Bring a bucket.", "Bring a spade.", "Bring a hat."])];
    const names = pairedPlaces(before, after).map((p) => before.findIndex((q) => q.id === p.id));
    expect(names).toEqual([0, -1, 3, 4, 5, -1]);
  });

  it("knows a form's field by its label, whatever it holds", () => {
    const form = (first: string): Place[] => {
      const field = (name: string, value: string) => ({ anchor: `f${drawn++}`, name, value });
      const fields = [field("First day", first), field("Fee starts on", "5 April 2032"), field("Signed on", "5 April 2032")];
      return pdfPlaces({ fields, notes: [], files: { "fields.md": fields.map((f) => `{${f.anchor}}`).join("\n") } });
    };
    expect(said(form("5 April 2032"), form("19 April 2032"))).toEqual([expect.stringContaining('fields.md line 2 ("Fee starts on | 5 April 2032")')]);
  });
});
