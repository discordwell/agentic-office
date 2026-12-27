// ao check on a table left without a marked header row where the same work marked the others', or that it put into a
// deck whose tables have theirs marked.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const TABLES: Readonly<Record<string, string[][]>> = {
  Fares: [["Ticket", "Price"], ["Adult", "4.00"], ["Child", "2.00"]],
  Piers: [["Pier", "Berths"], ["North", "4"], ["South", "9"]],
  Boats: [["Boat", "Seats"], ["Heron", "60"], ["Teal", "24"]],
};
const slide = (name: string): GSlide => {
  const table: GPiece = { kind: "table", name: `${name} table`, box: box(1, 2, 9, 1.2), rows: TABLES[name] ?? [] };
  return { layout: "Title Only", pieces: [titleOf(name), table] };
};
/** The deck of the named tables, those of `marked` alone with a header row marked. */
const deck = (names: readonly string[], marked: readonly string[]): Uint8Array =>
  partsRewritten(smallDeck("Ferry", names.map(slide)), (d) => d.slides.map((s) => s.part), (xml, part) => {
    const mark = marked.some((n) => xml.includes(`${n} table`)) ? ' firstRow="1"' : "";
    const now = xml.replace(/<a:tblPr[^>]*?(\/?)>/u, `<a:tblPr${mark} bandRow="0"$1>`);
    if (now === xml) throw new Error(`${part} holds no table`);
    return now;
  });
const ALL = ["Fares", "Piers", "Boats"];

describe("ao check on the header rows of a deck's tables", () => {
  it("names the tables left unmarked where the work marked another", async () => {
    expect(await checkLines(deck(ALL, ["Fares"]), deck(ALL, []))).toEqual([
      '- slides 2 and 3: the tables "Pier | Berths" and "Boat | Seats" have no header row marked, where another got its in this work: a screen reader reads their figures without their headings. Mark each (python-pptx: table.first_row = True), and look at the slide after, as a table\'s style may draw a marked row otherwise.',
    ]);
  });

  it("names a new table without one in a deck whose tables all have theirs", async () => {
    expect(await checkLines(deck(ALL, ["Fares", "Piers"]), deck(["Fares", "Piers"], ["Fares", "Piers"]))).toEqual([
      expect.stringMatching(/^- slide 3: the table "Boat \| Seats" has no header row marked, where the deck's others have theirs: /u),
    ]);
  });

  it("says nothing of a new table whose first column is marked in the row's stead", async () => {
    const sideways = partsRewritten(deck(ALL, ["Fares", "Piers"]), (d) => d.slides.slice(2).map((s) => s.part), (xml) => xml.replace("<a:tblPr", '<a:tblPr firstCol="1"'));
    expect(await checkLines(sideways, deck(["Fares", "Piers"], ["Fares", "Piers"]))).toEqual([]);
  });

  it("says nothing of a table whose first row is one caption over the names of its columns", async () => {
    const berths = [["", "Berths to let", ""], ["Pier", "Summer", "Winter"], ["North", "4", "2"], ["South", "9", "3"]];
    const captioned = (marked: readonly string[], isMerged = true): Uint8Array => {
      const table: GPiece = { kind: "table", name: "Berths table", box: box(1, 2, 9, 1.6), rows: berths };
      const slides: GSlide[] = [slide("Fares"), { layout: "Title Only", pieces: [titleOf("Berths"), table] }];
      return partsRewritten(smallDeck("Ferry", slides), (d) => d.slides.map((s) => s.part), (xml) => {
        const now = xml.replace(/<a:tblPr[^>]*?(\/?)>/u, `<a:tblPr${marked.some((n) => xml.includes(`${n} table`)) ? ' firstRow="1"' : ""}$1>`);
        if (!isMerged || !xml.includes("Berths table")) return now;
        let k = 0;
        return now.replace(/<a:tc>/gu, (tc) => ["<a:tc>", '<a:tc gridSpan="2">', '<a:tc hMerge="1">'][k++] ?? tc);
      });
    };
    expect(await checkLines(captioned(["Fares"]), captioned([]))).toEqual([]);
    expect(await checkLines(captioned(["Fares"], false), captioned([], false))).toEqual([expect.stringMatching(/^- slide 2: the table "Berths to let" has no header row marked/u)]);
  });

  it("says nothing where the work marked none, or all, or where the old deck was so", async () => {
    expect(await checkLines(deck(ALL, []), deck(ALL, []))).toEqual([]);
    expect(await checkLines(deck(ALL, ALL), deck(ALL, []))).toEqual([]);
    expect(await checkLines(deck(ALL, ["Fares"]), deck(ALL, ["Fares"]))).toEqual([]);
    expect(await checkLines(deck(ALL, ["Fares"]))).toEqual([]);
  });
});
