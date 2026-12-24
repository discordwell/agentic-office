// How ao check words its answer: the file and what it was held against, with no count that presses to mend more than is
// wrong; places that read the same once, with how many they are; what only a preview goes by after what a person sees;
// a way out that cuts nobody's words; and nothing of ao's folder where the file has none.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const lines = async (...args: string[]): Promise<string[]> => (await runAo(["check", ...args], { PATH: "" })).text.split("\n");

const row = (...texts: string[]): string =>
  `<w:tr>${texts.map((t) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`).join("")}</w:tr>`;
const boats = (...rows: readonly (readonly string[])[]): string =>
  wordFile("Boats.docx", `${para("The boats that may lie at the wall this winter.")}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => row(...r)).join("")}</w:tbl>`);

describe("the answer of ao check", () => {
  it("names two rows that read the same once, under a head that counts nothing", async () => {
    const old = boats(["Berth", "Boat"], ["North wall", "Curlew"]);
    const now = boats(["Berth", "Boat"], ["North wall", "Curlew"], ["Slip", "[name]"], ["Slip", "[name]"]);
    expect(await lines(now, "--against", old)).toEqual([
      "Boats.docx against Boats.docx, the worst first:",
      `- a table's row ("Slip | [name]"), 2 alike: "[name]" still stands there for the real words. Write those that the request or the file gives, make none up, leave the rest as they stand, and name them in your reply.`,
      "Some of this may be somebody else's change: leave that as it is.",
    ]);
  });

  it("puts values that only a preview misses after what a person sees", async () => {
    const book = (cell: XCell, look: "seen" | "unseen"): string => {
      const s = new XSheet("Dues");
      s.cols.push({ min: 1, max: 2, width: 16 });
      s.line(1, 1, [{ v: "Boat" }, { v: "Due" }]);
      s.line(2, 1, [{ v: "Curlew" }, { v: 40 }]);
      s.line(3, 1, [{ v: "Total" }, cell]);
      if (look === "unseen") s.line(4, 1, [{ v: "Per boat" }, { f: "B3/B9" }]);
      return bookFile("Dues.xlsx", [s]);
    };
    const said = await lines(book({ f: "SUM(B2:B2)" }, "unseen"), "--against", book({ f: "SUM(B2:B2)", v: 40 }, "seen"));
    expect(said.map((l) => /#DIV\/0!|stored value/u.exec(l)?.[0])).toEqual([undefined, "#DIV/0!", "stored value", undefined]);
  });

  it("gives words past the edge of a slide room or a smaller size, and never asks for fewer", async () => {
    const wide: GPiece = {
      ...{ kind: "shape", name: "Note", textBox: true, box: box(9, 6.2, 4, 0.5) },
      body: { paras: [{ runs: [{ text: "Every boat is off the wall by the first of November, and the ropes are rolled and hung in the loft before the first frost, by whoever used them last.", size: 28 }] }], anchor: "t" },
    };
    const said = (await lines(written("Wall.pptx", smallDeck("Wall", [{ layout: "Title Only", pieces: [titleOf("The wall in winter"), wide] }])))).slice(1);
    expect(said).not.toEqual([]);
    expect(said.join("\n")).not.toMatch(/fewer|shorten|shorter|less high|cut (?:it|its|the|some)/u);
  });

  it("gives words nobody sees a colour, and a word broken in a narrow box a wider one", async () => {
    const words = (name: string, at: readonly [number, number, number], text: string, rgb: string): GPiece => ({
      ...{ kind: "shape", name, textBox: true, box: box(at[0], at[1], at[2], 0.8) },
      body: { paras: [{ runs: [{ text, size: 18, color: { rgb } }] }], anchor: "t" },
    });
    const pieces = [titleOf("The wall in winter"), words("Pale", [1, 3, 6], "The ropes are in the loft", "FDFDFD"), words("Thin", [9, 3, 0.8], "Harbourmaster", "14304A")];
    const said = await lines(written("Wall.pptx", smallDeck("Wall", [{ layout: "Title Only", pieces }])));
    expect(said).toContainEqual(expect.stringMatching(/"The ropes are in the loft".* can hardly .*read.*\. Give (?:its words a colour that shows on what is behind them|them a dark colour)\.$/u));
    expect(said).toContainEqual(expect.stringMatching(/"Harbourmaster": its word "Harbourmaster" is broken over two lines\. (?:Set its width at [\d.]+ in, not 0\.80 in, which keeps the word whole, or its text smaller|Make its box or its column wider)/u));
  });

  it("does not call a file right that is held against its own path", async () => {
    const file = boats(["Berth", "Boat"], ["Slip", "Curlew"]);
    expect(await lines(file, "--against", file)).toEqual([
      `Boats.docx is that very file, not the file as it was: nothing says what the change took from it. Name a copy from before the change, if there is one.`,
      "Boats.docx: nothing to mend found.",
    ]);
  });
});
